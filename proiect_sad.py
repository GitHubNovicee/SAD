"""Pick a CSV/Excel file -> get stats, auto insights, charts, AI analysis, and rich exports.
Base install:   pip install pandas matplotlib openpyxl
Optional tools: pip install statsmodels mlxtend reportlab python-docx python-pptx pillow
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import json
import os
import queue
import re
import sqlite3
import threading
import urllib.error
import urllib.request
import warnings

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("TkAgg")
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

from exporters import (
    ChartItem,
    REPORT_STYLES,
    ReportBundle,
    build_report_prompts,
    check_export_capabilities,
    df_to_table_item,
    export_charts_to_folder,
    export_charts_to_pdf,
    export_dataframe,
    export_docx,
    export_excel_workbook,
    export_html,
    export_json_bundle,
    export_markdown,
    export_pdf,
    export_pptx,
    export_sqlite_bundle,
    fetch_ollama_models,
    figure_to_png_bytes,
    generate_auto_charts,
    now_timestamp,
    sanitize_filename,
    save_figure,
)
from filtered_exports import (
    TREND_CHOICES,
    apply_export_filters,
    evaluate_trendlines,
    export_data_on_map,
    export_filtered_excel_with_chart,
    geocode_locations,
    guess_geo_columns,
    haversine_km,
    open_file_native,
    prepare_map_data,
    render_map_preview_figure,
)
from bi_dashboard import (
    BI_PAGES,
    BI_ROLE_DEFS,
    build_star_schema,
    compute_bi_measures,
    export_bi_dashboard_html,
    export_powerbi_pbit,
    export_powerbi_web_xlsx,
    get_slicer_options,
    render_bi_page_figure,
)

CHARTS = ["Histogram", "Boxplot", "Bar (top values)", "Scatter", "Correlation heatmap"]


FREQ = {"Day": "D", "Week": "W", "Month": "MS", "Quarter": "QS"}
SEASON = {"Day": 7, "Week": 52, "Month": 12, "Quarter": 4}
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
ROLE_DEFS = [("date", "Date"), ("value", "Value (sales, revenue...)"), ("category", "Category"),
             ("price", "Price"), ("quantity", "Quantity"),
             ("txn", "Transaction / basket ID"), ("item", "Item / product")]


def fmt_period(d, freq):
    if freq == "Quarter":
        return f"{d.year}-Q{d.quarter}"
    if freq == "Month":
        return d.strftime("%Y-%m")
    return d.strftime("%Y-%m-%d")


def guess_roles(df):
    cols = [str(c) for c in df.columns]
    low = {c: c.lower() for c in cols}

    def pick(words, pool):
        for w in words:
            for c in pool:
                if w in low[c]:
                    return c
        return None

    num = [str(c) for c in df.select_dtypes("number").columns]
    date = None
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            date = str(c)
            break
    if date is None:
        for c in df.columns:
            if pd.api.types.is_numeric_dtype(df[c]):
                continue
            if any(w in str(c).lower() for w in ("date", "time", "day", "month", "data")):
                samp = df[c].dropna().head(200)
                if len(samp):
                    with warnings.catch_warnings():
                        warnings.simplefilter("ignore")
                        ok = pd.to_datetime(samp, errors="coerce").notna().mean()
                    if ok > 0.8:
                        date = str(c)
                        break
    others = [str(c) for c in df.columns
              if not pd.api.types.is_numeric_dtype(df[c]) and str(c) != date]
    cats = [c for c in others if 2 <= df[c].nunique() <= 50]
    out = {}
    if date:
        out["date"] = date
    val = pick(["sales", "revenue", "amount", "total", "profit", "value", "quantity", "qty"], num)
    if val is None and num:
        val = num[0]
    if val:
        out["value"] = val
    cat = pick(["category", "type", "region", "segment", "genre", "class"], cats) or (cats[0] if cats else None)
    if cat:
        out["category"] = cat
    for key, words in (("price", ["price"]), ("quantity", ["quantity", "qty", "units"])):
        c = pick(words, num)
        if c:
            out[key] = c
    t = pick(["order", "invoice", "transaction", "basket", "receipt"], [c for c in cols if c != date])
    if t:
        out["txn"] = t
    it = pick(["product", "item", "description", "name"], others)
    if it:
        out["item"] = it
    return out


def build_series(df, date_col, value_col, rule, agg):
    d = pd.to_datetime(df[date_col], errors="coerce")
    if agg == "count":
        v = pd.Series(1.0, index=df.index)
    else:
        v = pd.to_numeric(df[value_col], errors="coerce")
    t = pd.DataFrame({"d": d, "v": v}).dropna()
    if t.empty:
        raise ValueError("No valid date/value pairs. Check the Mapping tab.")
    r = t.set_index("d")["v"].sort_index().resample(rule)
    s = {"sum": r.sum, "mean": r.mean, "count": r.count}[agg]()
    if agg == "mean":
        s = s.interpolate()
    return s.astype(float)


def season_label(d, freq):
    if freq == "Day":
        return DAYS[d.dayofweek]
    if freq == "Quarter":
        return f"Q{d.quarter}"
    return MONTHS[d.month - 1]


def seasonality_table(s, freq):
    if freq == "Day":
        key, labels, off = s.index.dayofweek, DAYS, 0
    elif freq == "Quarter":
        key, labels, off = s.index.quarter, ["Q1", "Q2", "Q3", "Q4"], 1
    else:
        key, labels, off = s.index.month, MONTHS, 1
    g = s.groupby(key).mean()
    m = s.mean()
    idx = g / m if m != 0 else g * 0
    return pd.Series(idx.values, index=[labels[k - off] for k in idx.index])


def forecast_series(s, periods, model, rule, season):
    n = len(s)
    if n < 6:
        raise ValueError("Need at least 6 periods of history to forecast.")
    future = pd.date_range(s.index[-1], periods=periods + 1, freq=rule)[1:]
    y = s.values.astype(float)
    if model == "Linear trend":
        x = np.arange(n)
        b, a = np.polyfit(x, y, 1)
        sd = np.std(y - (a + b * x), ddof=2)
        mean = a + b * np.arange(n, n + periods)
        band = np.full(periods, 1.96 * sd)
        note = f"Linear trend: slope {b:,.2f} per period."
    else:
        from statsmodels.tsa.holtwinters import ExponentialSmoothing
        seasonal = "add" if (season > 1 and n >= 2 * season) else None
        fit = ExponentialSmoothing(y, trend="add", damped_trend=True, seasonal=seasonal,
                                   seasonal_periods=season if seasonal else None,
                                   initialization_method="estimated").fit()
        mean = np.asarray(fit.forecast(periods))
        sd = np.std(y - fit.fittedvalues, ddof=1)
        band = 1.96 * sd * np.sqrt(np.arange(1, periods + 1))
        note = ("Holt-Winters (damped trend, " + ("additive seasonality" if seasonal else
                "no seasonality: fewer than 2 full cycles") + ").")
    out = pd.DataFrame({"mean": mean, "lo": mean - band, "hi": mean + band}, index=future)
    return out, note


def make_dim(df, kind, date_col):
    d = pd.to_datetime(df[date_col], errors="coerce")
    if kind == "Year":
        out = d.dt.year.astype("Int64").astype(str)
    elif kind == "Quarter":
        out = d.dt.to_period("Q").astype(str)
    elif kind == "Month":
        out = d.dt.to_period("M").astype(str)
    else:
        out = d.dt.day_name()
    return out.where(d.notna())


def _clean(x):
    return x.astype(object).where(x.notna(), "(missing)").astype(str)


def _top_labels(labels, vals, agg, n):
    g = pd.DataFrame({"l": labels, "v": vals}).groupby("l")["v"].agg(agg).sort_values(ascending=False)
    keep = list(g.index[:n])
    new = labels.where(labels.isin(keep), "Other")
    if (new == "Other").any():
        keep.append("Other")
    return new, keep


def pivot_shares(rowdim, coldim, vals, agg, topn):
    t = pd.DataFrame({"r": _clean(rowdim), "v": vals})
    if coldim is not None:
        t["c"] = _clean(coldim)
    t = t.dropna(subset=["v"])
    if t.empty:
        raise ValueError("No usable rows for this combination.")
    additive = agg in ("sum", "count")
    t["r"], order = _top_labels(t["r"], t["v"], agg, topn)
    if coldim is None:
        g = t.groupby("r")["v"].agg(agg).reindex(order)
        out = pd.DataFrame({agg: g})
        out.index.name = None
        if additive:
            tot = g.sum()
            out["share %"] = g / tot * 100 if tot else np.nan
            return out, tot
        return out, t["v"].mean()
    t["c"], corder = _top_labels(t["c"], t["v"], agg, min(topn, 8))
    p = t.pivot_table(index="r", columns="c", values="v", aggfunc=agg)
    p = p.reindex(index=order, columns=corder)
    p.columns.name = None
    p.index.name = None
    if additive:
        p = p.fillna(0)
        p["Total"] = p.sum(axis=1)
        gt = p["Total"].sum()
        p["share %"] = p["Total"] / gt * 100 if gt else np.nan
        return p, gt
    return p, t["v"].mean()


def build_basket(df, txn_col, item_col, min_support, max_items=300):
    t = df[[txn_col, item_col]].dropna().astype(str).drop_duplicates()
    n_txn = t[txn_col].nunique()
    if n_txn < 2:
        raise ValueError("Need at least 2 transactions.")
    sizes = t.groupby(txn_col)[item_col].nunique()
    stats = {"n_txn": n_txn, "avg_items": float(sizes.mean()), "multi_share": float((sizes > 1).mean()),
             "n_items": int(t[item_col].nunique()), "truncated": False}
    counts = t[item_col].value_counts()
    keep = counts[counts >= min_support * n_txn]
    if keep.empty:
        raise ValueError("No item reaches the minimum support. Lower it.")
    if len(keep) > max_items:
        keep, stats["truncated"] = keep.head(max_items), True
    stats["kept_items"] = len(keep)
    t = t[t[item_col].isin(keep.index)]
    return pd.crosstab(t[txn_col], t[item_col]).gt(0), stats


def find_rules(basket, min_support, min_conf, min_lift, max_len):
    from mlxtend.frequent_patterns import apriori, association_rules
    freq = apriori(basket, min_support=min_support, use_colnames=True, max_len=max_len)
    if freq.empty:
        return pd.DataFrame()
    try:
        rules = association_rules(freq, num_itemsets=len(basket), metric="confidence", min_threshold=min_conf)
    except TypeError:
        rules = association_rules(freq, metric="confidence", min_threshold=min_conf)
    rules = rules[rules["lift"] >= min_lift]
    if rules.empty:
        return pd.DataFrame()
    j = lambda x: ", ".join(sorted(x))
    out = pd.DataFrame({"if": rules["antecedents"].map(j), "then": rules["consequents"].map(j),
                        "support": rules["support"], "confidence": rules["confidence"], "lift": rules["lift"]})
    return out.sort_values(["lift", "confidence"], ascending=False).reset_index(drop=True)


def prepare_obs(df, date_col, price_col, qty_col, freq):
    p = pd.to_numeric(df[price_col], errors="coerce")
    q = pd.to_numeric(df[qty_col], errors="coerce")
    if date_col is None:
        t = pd.DataFrame({"p": p, "q": q}).dropna()
        t = t[(t["p"] > 0) & (t["q"] > 0)].reset_index(drop=True)
        return t, "row level (no date mapped)"
    d = pd.to_datetime(df[date_col], errors="coerce")
    t = pd.DataFrame({"d": d, "p": p, "q": q}).dropna()
    t = t[(t["p"] > 0) & (t["q"] > 0)]
    t["rev"] = t["p"] * t["q"]
    g = t.set_index("d")[["q", "rev"]].resample(FREQ[freq]).sum()
    g = g[g["q"] > 0]
    g["p"] = g["rev"] / g["q"]
    return g[["p", "q"]], f"per {freq.lower()} (quantity-weighted average price)"


def fit_elasticity(obs, freq):
    import statsmodels.api as sm
    if len(obs) < 8:
        raise ValueError("Need at least 8 observations to estimate elasticity.")
    if obs["p"].nunique() < 3 or obs["p"].std() / obs["p"].mean() < 0.01:
        raise ValueError("Price barely changes in the data, so its effect can't be estimated.")
    y = np.log(obs["q"].values)
    X = pd.DataFrame({"ln_p": np.log(obs["p"].values)}, index=obs.index)
    seasonal = isinstance(obs.index, pd.DatetimeIndex) and len(obs) >= 2 * SEASON.get(freq, 12)
    if seasonal:
        key = obs.index.quarter if freq == "Quarter" else obs.index.month
        X = X.join(pd.get_dummies(pd.Series(key, index=obs.index), prefix="s", drop_first=True, dtype=float))
    res = sm.OLS(y, sm.add_constant(X, has_constant="add")).fit()
    lo, hi = res.conf_int().loc["ln_p"]
    return {"e": float(res.params["ln_p"]), "lo": float(lo), "hi": float(hi), "pval": float(res.pvalues["ln_p"]),
            "r2": float(res.rsquared), "n": len(obs), "seasonal": seasonal}


def rev_change(d, e):
    return (1 + d) ** (1 + e) - 1


def read_any(path):
    if not path.lower().endswith((".csv", ".tsv", ".txt")):
        return pd.read_excel(path)
    with open(path, "rb") as fh:
        head = fh.read(4)
    encs = ["utf-8-sig", "utf-16", "cp1252", "latin-1"]
    if head[:2] in (b"\xff\xfe", b"\xfe\xff"):
        encs.insert(0, "utf-16")
    last = None
    for enc in encs:
        try:
            return pd.read_csv(path, sep=None, engine="python", encoding=enc)
        except (UnicodeError, pd.errors.ParserError) as e:
            last = e
    raise last


MONEY = re.compile(r"^\s*[\$\u20ac\u00a3]?\s*-?[\d,]*\.?\d+\s*[\$\u20ac\u00a3%]?\s*$")


def convert_money(df):
    # turn text columns like "79.99$" or "12%" into floats (only when a symbol is really there)
    done = []
    for c in df.columns:
        col = df[c]
        if pd.api.types.is_numeric_dtype(col) or pd.api.types.is_datetime64_any_dtype(col):
            continue
        s = col.dropna().astype(str)
        if len(s) == 0:
            continue
        if s.str.fullmatch(MONEY).mean() < 0.95 or s.str.contains(r"[\$\u20ac\u00a3%]").mean() < 0.5:
            continue
        df = df.copy()
        df[c] = pd.to_numeric(col.astype(str).str.replace(r"[\$\u20ac\u00a3%,\s]", "", regex=True), errors="coerce")
        done.append(str(c))
    return df, done


def call_llm(api, url, model, key, system, user, timeout=180):
    base = url.strip().rstrip("/")
    msgs = [{"role": "system", "content": system}, {"role": "user", "content": user}]
    if api.startswith("Ollama"):
        endpoint = base if base.endswith("/api/chat") else base + "/api/chat"
        body = {"model": model, "messages": msgs, "stream": False,"options": {"num_ctx": 16384}}
    else:
        if base.endswith("/chat/completions"):
            endpoint = base
        elif base.endswith("/v1"):
            endpoint = base + "/chat/completions"
        else:
            endpoint = base + "/v1/chat/completions"
        body = {"model": model, "messages": msgs, "stream": False}
    headers = {"Content-Type": "application/json"}
    if key.strip():
        headers["Authorization"] = "Bearer " + key.strip()
    req = urllib.request.Request(endpoint, data=json.dumps(body).encode("utf-8"), headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"HTTP {e.code} from {endpoint}: {e.read()[:300].decode('utf-8', 'replace')}")
    except urllib.error.URLError as e:
        raise RuntimeError(f"Can't reach {endpoint}: {e.reason}")
    try:
        if api.startswith("Ollama"):
            return data["message"]["content"]
        return data["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError):
        raise RuntimeError("Unexpected response: " + str(data)[:300])


def qid(name):
    return '"' + str(name).replace('"', '""') + '"'


def sql_text(v):
    return "'" + str(v).replace("'", "''") + "'"


def build_sql(group, metric, func, wcol, op, wval, limit, numeric, date_col):
    # builds a SELECT from the combo/list/textbox choices; table is always called data
    gexpr, galias = None, None
    if group != "(none)":
        if group.startswith("[Date] "):
            if date_col is None:
                raise ValueError("Map a Date column in the Mapping tab first.")
            kind = group[7:]
            gexpr = f"strftime('{'%Y' if kind == 'Year' else '%Y-%m'}', {qid(date_col)})"
            galias = kind
        else:
            gexpr, galias = qid(group), None
    if metric == "(rows)":
        mexpr, malias = "COUNT(*)", "rows"
    else:
        mexpr, malias = f"{func}({qid(metric)})", f"{func.lower()}_{metric}"
    sel = []
    if gexpr:
        sel.append(gexpr + (f" AS {qid(galias)}" if galias else ""))
    sel.append(f"{mexpr} AS {qid(malias)}")
    lines = ["SELECT " + ", ".join(sel), "FROM data"]
    if wcol != "(none)" and str(wval).strip() != "":
        v = str(wval).strip()
        if op == "LIKE":
            lit = sql_text(v if "%" in v else f"%{v}%")
        elif wcol in numeric:
            try:
                lit = repr(float(v)) if "." in v else str(int(v))
            except ValueError:
                raise ValueError(f"'{wcol}' is numeric, so the value must be a number.")
        else:
            lit = sql_text(v)
        lines.append(f"WHERE {qid(wcol)} {op} {lit}")
    if gexpr:
        lines.append("GROUP BY " + (qid(galias) if galias else gexpr))
        lines.append(f"ORDER BY {qid(galias)} ASC" if galias else f"ORDER BY {qid(malias)} DESC")
    if int(limit) > 0:
        lines.append(f"LIMIT {int(limit)}")
    return "\n".join(lines)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Data Helper")
        self.geometry("1100x700")
        self.df = None
        self.orig = None
        self.history = []
        self.fname = ""
        self.events = None
        self._guess_pending = False
        self.load_note = ""
        self.ai_busy = False
        self.ai_results = queue.Queue()
        self.report_busy = False
        self.report_results = queue.Queue()
        self._sql_src = None
        self._sql_conn_obj = None
        self._last_ts = None
        self._last_fc = None
        self._last_pivot = None
        self._last_pivot_meta = ""
        self._last_sql = None
        self._last_rules = None
        self._last_whatif = None
        self._last_chart_title = ""
        self._last_filtered_xlsx = ""
        self._bi_star = None
        self._bi_role_overrides = {}
        self.pinned_charts = []

        top = ttk.Frame(self)
        top.pack(fill="x", padx=8, pady=6)
        ttk.Button(top, text="Open file...", command=self.open_file).pack(side="left")
        self.status = ttk.Label(top, text="No file loaded")
        self.status.pack(side="left", padx=10)
        qbtn = ttk.Menubutton(top, text="Quick Export")
        qmenu = tk.Menu(qbtn, tearoff=False)
        qmenu.add_command(label="Export cleaned data (CSV / Excel / JSON / SQLite)...", command=self.export_data)
        qmenu.add_command(label="Export full Excel workbook (.xlsx)...", command=lambda: self.export_full_report("xlsx"))
        qmenu.add_command(label="Export all charts to PDF...", command=self.export_all_charts_pdf)
        qmenu.add_command(label="Export all charts to folder...", command=self.export_all_charts_folder)
        qmenu.add_separator()
        qmenu.add_command(label="Generate AI Report & Export PDF...", command=self.generate_ai_and_export_pdf)
        qmenu.add_command(label="Open Export & Report tab", command=lambda: self.nb.select(self.export_tab))
        qmenu.add_command(label="Open Filtered Exports & Map tab", command=lambda: self.nb.select(self.filtered_tab))
        qmenu.add_separator()
        qmenu.add_command(label="Open BI Dashboard tab", command=lambda: self.nb.select(self.bi_tab))
        qmenu.add_command(label="Export Interactive Web BI Dashboard (.html)...", command=self._bi_export_html)
        qmenu.add_command(label="Export Power BI Web (app.powerbi.com) Star Schema (.xlsx)...", command=self._bi_export_pbi_web_xlsx)
        qmenu.add_command(label="Export Power BI Template (.pbit) + Star Schema...", command=self._bi_export_pbit)
        qbtn["menu"] = qmenu
        qbtn.pack(side="right")

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        # Data tab
        f = ttk.Frame(self.nb)
        self.nb.add(f, text="Data")
        tb = ttk.Frame(f)
        tb.pack(fill="x", pady=4)
        ttk.Button(tb, text="Exclude selected", command=self.exclude_selected).pack(side="left", padx=4)
        ttk.Label(tb, text="Exclude where:").pack(side="left", padx=(12, 2))
        self.query_var = tk.StringVar()
        qe = ttk.Entry(tb, textvariable=self.query_var, width=32)
        qe.pack(side="left")
        qe.bind("<Return>", lambda e: self.exclude_query())
        ttk.Button(tb, text="Apply", command=self.exclude_query).pack(side="left", padx=4)
        ttk.Button(tb, text="Exclude columns...", command=self.column_dialog).pack(side="left", padx=(12, 4))
        ttk.Button(tb, text="Undo", command=self.undo).pack(side="left", padx=4)
        ttk.Button(tb, text="Restore all", command=self.restore_all).pack(side="left")
        ttk.Button(tb, text="Export data...", command=self.export_data).pack(side="right", padx=4)
        self.tree = ttk.Treeview(f, show="headings", selectmode="extended")
        ys = ttk.Scrollbar(f, orient="vertical", command=self.tree.yview)
        xs = ttk.Scrollbar(f, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="right", fill="y")
        xs.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True)

        # Stats + Insights tabs
        self.stats_txt = self._text_tab("Statistics", export_cmd=self.export_stats)
        self.insights_txt = self._text_tab("Insights", export_cmd=self.export_insights)

        # Charts tab
        c = ttk.Frame(self.nb)
        self.nb.add(c, text="Charts")
        bar = ttk.Frame(c)
        bar.pack(fill="x", pady=4)
        self.chart_type = ttk.Combobox(bar, values=CHARTS, state="readonly", width=20)
        self.chart_type.current(0)
        self.col_x = ttk.Combobox(bar, state="readonly", width=22)
        self.col_y = ttk.Combobox(bar, state="readonly", width=22)
        for w, lbl in ((self.chart_type, "Type"), (self.col_x, "X"), (self.col_y, "Y (scatter)")):
            ttk.Label(bar, text=lbl).pack(side="left", padx=(8, 2))
            w.pack(side="left")
        ttk.Button(bar, text="Plot", command=self.plot).pack(side="left", padx=10)
        ttk.Button(bar, text="Export chart...", command=self.open_chart_export_dialog).pack(side="left", padx=2)
        ttk.Button(bar, text="Pin to report",
                   command=lambda: self.pin_chart(self.fig, self._last_chart_title or "Chart", "Charts")
                   ).pack(side="left", padx=2)
        self.fig = Figure(figsize=(6, 4), dpi=100)
        self.canvas = FigureCanvasTkAgg(self.fig, master=c)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)

        self._build_mapping()
        self._build_timeseries()
        self._build_forecast()
        self._build_pivot()
        self._build_sql()
        self._build_rules()
        self._build_whatif()
        self._build_ai()
        self._build_export_report()
        self._build_filtered_exports()
        self._build_bi_dashboard()

    # ---------- mapping ----------
    def _build_mapping(self):
        f = ttk.Frame(self.nb)
        self.nb.add(f, text="Mapping")
        ttk.Label(f, text="Tell the app what each column means. Time Series and Forecast read from these roles.").pack(
            anchor="w", padx=10, pady=8)
        grid = ttk.Frame(f)
        grid.pack(anchor="w", padx=10)
        self.role_vars, self.role_boxes = {}, {}
        for i, (key, label) in enumerate(ROLE_DEFS):
            ttk.Label(grid, text=label).grid(row=i, column=0, sticky="w", pady=3, padx=(0, 12))
            var = tk.StringVar(value="(none)")
            box = ttk.Combobox(grid, textvariable=var, state="readonly", width=34)
            box.grid(row=i, column=1)
            self.role_vars[key], self.role_boxes[key] = var, box
        r = len(ROLE_DEFS)
        ttk.Label(grid, text="Only use category value").grid(row=r, column=0, sticky="w", pady=(14, 3))
        self.filter_var = tk.StringVar(value="(all)")
        self.filter_box = ttk.Combobox(grid, textvariable=self.filter_var, state="readonly", width=34,
                                       postcommand=self._fill_filter_values)
        self.filter_box.grid(row=r, column=1, pady=(14, 3))
        self.role_vars["category"].trace_add("write", lambda *a: self.filter_var.set("(all)"))

    def role(self, key):
        v = self.role_vars[key].get()
        if self.df is None or v == "(none)":
            return None
        for c in self.df.columns:
            if str(c) == v:
                return c
        return None

    def update_mapping(self):
        cols = ["(none)"] + [str(c) for c in self.df.columns]
        for box in self.role_boxes.values():
            box["values"] = cols
        for var in self.role_vars.values():
            if var.get() not in cols:
                var.set("(none)")
        if self._guess_pending:
            self._guess_pending = False
            for k, v in guess_roles(self.df).items():
                self.role_vars[k].set(v)

    def _fill_filter_values(self):
        c = self.role("category")
        vals = ["(all)"]
        if c is not None:
            vals += sorted(self.df[c].dropna().astype(str).unique())[:500]
        self.filter_box["values"] = vals

    def get_series(self, freq, agg):
        if self.df is None:
            raise ValueError("Load a file first.")
        dc, vc = self.role("date"), self.role("value")
        if dc is None or (vc is None and agg != "count"):
            raise ValueError("Set the Date and Value columns in the Mapping tab first.")
        df = self.df
        cc, cv = self.role("category"), self.filter_var.get()
        if cc is not None and cv != "(all)":
            df = df[df[cc].astype(str) == cv]
        return build_series(df, dc, vc, FREQ[freq], agg)

    def filtered_df(self):
        df = self.df
        cc, cv = self.role("category"), self.filter_var.get()
        if cc is not None and cv != "(all)":
            df = df[df[cc].astype(str) == cv]
        return df

    # ---------- time series ----------
    def _build_timeseries(self):
        f = ttk.Frame(self.nb)
        self.nb.add(f, text="Time Series")
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=4)
        self.ts_freq = ttk.Combobox(bar, values=list(FREQ), state="readonly", width=9)
        self.ts_freq.set("Month")
        self.ts_agg = ttk.Combobox(bar, values=["sum", "mean", "count"], state="readonly", width=7)
        self.ts_agg.set("sum")
        for w, lbl in ((self.ts_freq, "Per"), (self.ts_agg, "Aggregate")):
            ttk.Label(bar, text=lbl).pack(side="left", padx=(8, 2))
            w.pack(side="left")
        ttk.Button(bar, text="Analyze", command=self.run_timeseries).pack(side="left", padx=10)
        ttk.Button(bar, text="Load events CSV...", command=self.load_events).pack(side="left")
        ttk.Button(bar, text="Clear events", command=lambda: setattr(self, "events", None)).pack(side="left", padx=4)
        ttk.Button(bar, text="Export series...", command=self.export_timeseries).pack(side="right", padx=2)
        ttk.Button(bar, text="Pin to report",
                   command=lambda: self.pin_chart(self.ts_fig, self._ts_title(), "Time Series")).pack(side="right", padx=2)
        ttk.Button(bar, text="Save chart...",
                   command=lambda: self.save_chart(self.ts_fig, self._ts_title())).pack(side="right", padx=2)
        self.ts_txt = tk.Text(f, height=12, wrap="none", font=("Consolas", 10))
        self.ts_txt.pack(side="bottom", fill="x")
        self.ts_fig = Figure(figsize=(6, 3.6), dpi=100)
        self.ts_canvas = FigureCanvasTkAgg(self.ts_fig, master=f)
        self.ts_canvas.get_tk_widget().pack(fill="both", expand=True)

    def load_events(self):
        path = filedialog.askopenfilename(filetypes=[("CSV", "*.csv"), ("All", "*.*")])
        if not path:
            return
        try:
            e = pd.read_csv(path)
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                d = pd.to_datetime(e.iloc[:, 0], errors="coerce")
            ev = pd.DataFrame({"d": d, "name": e.iloc[:, 1].astype(str)}).dropna(subset=["d"])
        except Exception as ex:
            messagebox.showerror("Events", f"Need a CSV with date, name columns.\n{ex}")
            return
        self.events = ev.sort_values("d")
        messagebox.showinfo("Events", f"Loaded {len(ev)} events. Click Analyze to overlay them.")

    def run_timeseries(self):
        freq, agg = self.ts_freq.get(), self.ts_agg.get()
        try:
            s = self.get_series(freq, agg)
        except Exception as e:
            messagebox.showerror("Time series", str(e))
            return
        season = SEASON[freq]
        fm = lambda d: fmt_period(d, freq)
        k = max(1, min(3, len(s) // 2))
        top, low = s.nlargest(k), s.nsmallest(k)

        fig = self.ts_fig
        fig.clear()
        ax = fig.add_subplot(111)
        ax.plot(s.index, s.values, lw=1.5, label=f"{agg} per {freq.lower()}")
        if len(s) >= 2 * season:
            ax.plot(s.index, s.rolling(season, center=True).mean(), "--", label=f"rolling mean ({season})")
        ax.scatter(top.index, top.values, color="green", zorder=3, label="peaks")
        ax.scatter(low.index, low.values, color="red", zorder=3, label="troughs")
        lines = [f"{len(s)} {freq.lower()} periods, {fm(s.index[0])} to {fm(s.index[-1])}",
                 f"Total: {s.sum():,.2f}   Average per period: {s.mean():,.2f}", "",
                 "Peaks (highest periods):"]
        lines += [f"  {fm(d)}: {v:,.2f}" for d, v in top.items()]
        lines.append("Troughs (lowest periods):")
        lines += [f"  {fm(d)}: {v:,.2f}" for d, v in low.items()]
        if len(s) >= 2 * season:
            idx = seasonality_table(s, freq)
            lines += ["", "Seasonality index (1.00 = average period):",
                      "  " + "  ".join(f"{a}:{b:.2f}" for a, b in idx.items()),
                      f"Strongest: {', '.join(idx.nlargest(2).index)}",
                      f"Weakest: {', '.join(idx.nsmallest(2).index)}  (promo candidates)"]
        else:
            lines += ["", f"Seasonality needs 2+ full cycles ({2 * season} periods); only {len(s)} available."]
        if self.events is not None and len(self.events):
            sidx = seasonality_table(s, freq) if len(s) >= 2 * season else None
            lines += ["", "Events (period value vs overall average" + (" and vs seasonal expectation):" if sidx is not None else "):")]
            if sidx is not None:
                lines.append("  (seasonal expectation = average x the period's seasonality index; ~1.00x means no lift beyond the season)")
            for _, ev in self.events.iterrows():
                if s.index[0] <= ev["d"] <= s.index[-1] + (s.index[-1] - s.index[0]) / max(len(s) - 1, 1):
                    pos = max(0, s.index.searchsorted(ev["d"], side="right") - 1)
                    ratio = s.iloc[pos] / s.mean() if s.mean() else float("nan")
                    ax.axvline(ev["d"], color="gray", ls=":")
                    ax.text(ev["d"], ax.get_ylim()[1], ev["name"], rotation=90, va="top", fontsize=7)
                    extra = ""
                    if sidx is not None:
                        exp = s.mean() * sidx[season_label(s.index[pos], freq)]
                        extra = f", {s.iloc[pos] / exp:.2f}x seasonal expectation" if exp else ""
                    lines.append(f"  {ev['name']} ({ev['d']:%Y-%m-%d}): {s.iloc[pos]:,.2f} = {ratio:.2f}x average{extra}")
        ax.set_title(f"Time Series ({agg} per {freq.lower()})", fontsize=10)
        ax.legend(fontsize=8)
        fig.autofmt_xdate()
        fig.tight_layout()
        self.ts_canvas.draw()
        txt = "\n".join(lines)
        self.ts_txt.delete("1.0", "end")
        self.ts_txt.insert("1.0", txt)
        ts_df = pd.DataFrame({"period": [fm(d) for d in s.index], f"{agg}": s.values})
        self._last_ts = {"freq": freq, "agg": agg, "title": f"Time Series ({agg} per {freq.lower()})",
                         "df": ts_df, "text": txt}
        self._refresh_chart_queue()

    def _ts_title(self):
        return self._last_ts["title"] if self._last_ts else "Time Series"

    def export_timeseries(self):
        if not self._last_ts:
            messagebox.showinfo("Time Series", "Run Analyze first.")
            return
        self._export_df_dialog(self._last_ts["df"], default_name="timeseries", title=self._last_ts["title"])

    # ---------- forecast ----------
    def _build_forecast(self):
        f = ttk.Frame(self.nb)
        self.nb.add(f, text="Forecast")
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=4)
        self.fc_freq = ttk.Combobox(bar, values=list(FREQ), state="readonly", width=9)
        self.fc_freq.set("Month")
        self.fc_agg = ttk.Combobox(bar, values=["sum", "mean", "count"], state="readonly", width=7)
        self.fc_agg.set("sum")
        self.fc_model = ttk.Combobox(bar, values=["Holt-Winters", "Linear trend"], state="readonly", width=14)
        self.fc_model.set("Holt-Winters")
        self.fc_n = ttk.Spinbox(bar, from_=1, to=60, width=5)
        self.fc_n.set(6)
        for w, lbl in ((self.fc_freq, "Per"), (self.fc_agg, "Aggregate"),
                       (self.fc_model, "Model"), (self.fc_n, "Periods ahead")):
            ttk.Label(bar, text=lbl).pack(side="left", padx=(8, 2))
            w.pack(side="left")
        ttk.Button(bar, text="Forecast", command=self.run_forecast).pack(side="left", padx=10)
        ttk.Button(bar, text="Export table...", command=self.export_forecast).pack(side="right", padx=2)
        ttk.Button(bar, text="Pin to report",
                   command=lambda: self.pin_chart(self.fc_fig, self._fc_title(), "Forecast")).pack(side="right", padx=2)
        ttk.Button(bar, text="Save chart...",
                   command=lambda: self.save_chart(self.fc_fig, self._fc_title())).pack(side="right", padx=2)
        self.fc_txt = tk.Text(f, height=12, wrap="none", font=("Consolas", 10))
        self.fc_txt.pack(side="bottom", fill="x")
        self.fc_fig = Figure(figsize=(6, 3.6), dpi=100)
        self.fc_canvas = FigureCanvasTkAgg(self.fc_fig, master=f)
        self.fc_canvas.get_tk_widget().pack(fill="both", expand=True)

    def run_forecast(self):
        freq, agg = self.fc_freq.get(), self.fc_agg.get()
        try:
            periods = max(1, min(60, int(self.fc_n.get())))
            s = self.get_series(freq, agg)
            fc, note = forecast_series(s, periods, self.fc_model.get(), FREQ[freq], SEASON[freq])
        except ImportError:
            messagebox.showerror("Forecast", "Holt-Winters needs statsmodels: pip install statsmodels")
            return
        except Exception as e:
            messagebox.showerror("Forecast", str(e))
            return
        fig = self.fc_fig
        fig.clear()
        ax = fig.add_subplot(111)
        ax.plot(s.index, s.values, label="history")
        ax.plot(fc.index, fc["mean"], "--", color="tab:orange", label="forecast")
        ax.fill_between(fc.index, fc["lo"], fc["hi"], color="tab:orange", alpha=0.2, label="~95% band")
        ax.set_title(f"Forecast ({self.fc_model.get()}, {periods} {freq.lower()}s ahead)", fontsize=10)
        ax.legend(fontsize=8)
        fig.autofmt_xdate()
        fig.tight_layout()
        self.fc_canvas.draw()
        fm = lambda d: fmt_period(d, freq)
        lines = [note, "Band is approximate: it comes from in-sample residuals and assumes the pattern continues.", "",
                 f"{'period':<12}{'forecast':>14}{'low':>14}{'high':>14}"]
        lines += [f"{fm(d):<12}{r['mean']:>14,.2f}{r['lo']:>14,.2f}{r['hi']:>14,.2f}" for d, r in fc.iterrows()]
        tot = fc["mean"].sum()
        lines += ["", f"Forecast total over {periods} periods: {tot:,.2f}"]
        season = SEASON[freq]
        if periods <= season and len(s) >= season:
            prev = s.iloc[len(s) - season: len(s) - season + periods]
            label = f"Same {periods} periods one year earlier"
        else:
            prev, label = s.iloc[-periods:], f"Previous {periods} periods"
        if len(prev) == periods and prev.sum():
            lines.append(f"{label}: {prev.sum():,.2f}  ({tot / prev.sum() - 1:+.1%})")
        txt = "\n".join(lines)
        self.fc_txt.delete("1.0", "end")
        self.fc_txt.insert("1.0", txt)
        fc_df = pd.DataFrame({"period": [fm(d) for d in fc.index], "forecast": fc["mean"].values,
                              "low_95": fc["lo"].values, "high_95": fc["hi"].values})
        self._last_fc = {"title": f"Forecast ({self.fc_model.get()}, {periods} {freq.lower()}s)",
                         "df": fc_df, "note": note, "text": txt}
        self._refresh_chart_queue()

    def _fc_title(self):
        return self._last_fc["title"] if self._last_fc else "Forecast"

    def export_forecast(self):
        if not self._last_fc:
            messagebox.showinfo("Forecast", "Run a forecast first.")
            return
        self._export_df_dialog(self._last_fc["df"], default_name="forecast", title=self._last_fc["title"])

    # ---------- pivot / shares ----------
    def _build_pivot(self):
        f = ttk.Frame(self.nb)
        self.nb.add(f, text="Pivot")
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=4)
        self.pv_rows = ttk.Combobox(bar, state="readonly", width=18, postcommand=lambda: self._fill_dims(self.pv_rows))
        self.pv_cols = ttk.Combobox(bar, state="readonly", width=18, postcommand=lambda: self._fill_dims(self.pv_cols))
        self.pv_val = ttk.Combobox(bar, state="readonly", width=16, postcommand=self._fill_vals)
        self.pv_agg = ttk.Combobox(bar, values=["sum", "mean", "count"], state="readonly", width=7)
        self.pv_agg.set("sum")
        self.pv_pct = ttk.Combobox(bar, values=["amounts", "row %", "column %"], state="readonly", width=9)
        self.pv_pct.set("amounts")
        self.pv_cols.set("(none)")
        self.pv_n = ttk.Spinbox(bar, from_=2, to=50, width=4)
        self.pv_n.set(10)
        for w, lbl in ((self.pv_rows, "Rows"), (self.pv_cols, "Columns"), (self.pv_val, "Value"),
                       (self.pv_agg, "Agg"), (self.pv_pct, "Show"), (self.pv_n, "Top N")):
            ttk.Label(bar, text=lbl).pack(side="left", padx=(8, 2))
            w.pack(side="left")
        ttk.Button(bar, text="Build", command=self.run_pivot).pack(side="left", padx=10)
        ttk.Button(bar, text="Export table...", command=self.export_pivot).pack(side="left", padx=2)
        ttk.Button(bar, text="Save chart...",
                   command=lambda: self.save_chart(self.pv_fig, self._last_pivot_meta or "pivot")).pack(side="left", padx=2)
        ttk.Button(bar, text="Pin to report",
                   command=lambda: self.pin_chart(self.pv_fig, self._last_pivot_meta or "Pivot Chart", "Pivot")
                   ).pack(side="left", padx=2)
        self._last_pivot = None
        self.pv_txt = tk.Text(f, height=12, wrap="none", font=("Consolas", 10))
        self.pv_txt.pack(side="bottom", fill="x")
        self.pv_fig = Figure(figsize=(6, 3.6), dpi=100)
        self.pv_canvas = FigureCanvasTkAgg(self.pv_fig, master=f)
        self.pv_canvas.get_tk_widget().pack(fill="both", expand=True)

    def _dim_choices(self):
        if self.df is None:
            return ["(none)"]
        ch = ["(none)"] + [str(c) for c in self.df.columns]
        if self.role("date") is not None:
            ch += ["[Date] Year", "[Date] Quarter", "[Date] Month", "[Date] Weekday"]
        return ch

    def _fill_dims(self, box):
        box["values"] = self._dim_choices()

    def _fill_vals(self):
        if self.df is not None:
            self.pv_val["values"] = [str(c) for c in self.df.select_dtypes("number").columns]

    def _resolve_dim(self, df, name):
        if not name or name == "(none)":
            return None
        if name.startswith("[Date] "):
            return make_dim(df, name[7:], self.role("date"))
        for c in df.columns:
            if str(c) == name:
                return df[c]
        raise ValueError(f"Unknown column: {name}")

    def run_pivot(self):
        if self.df is None:
            messagebox.showerror("Pivot", "Load a file first.")
            return
        try:
            df = self.filtered_df()
            rname, cname, agg = self.pv_rows.get(), self.pv_cols.get(), self.pv_agg.get()
            rd = self._resolve_dim(df, rname)
            if rd is None:
                raise ValueError("Pick a Rows dimension.")
            cd = self._resolve_dim(df, cname)
            if agg == "count":
                vals, vname = pd.Series(1.0, index=df.index), "rows"
            else:
                vc = None
                for c in df.columns:
                    if str(c) == self.pv_val.get():
                        vc = c
                vc = vc if vc is not None else self.role("value")
                if vc is None:
                    raise ValueError("Pick a Value column (or set one in the Mapping tab).")
                vals, vname = pd.to_numeric(df[vc], errors="coerce"), str(vc)
            topn = max(2, min(50, int(self.pv_n.get())))
            table, grand = pivot_shares(rd, cd, vals, agg, topn)
            mode = self.pv_pct.get()
            if cd is not None and agg in ("sum", "count") and mode != "amounts":
                bodyp = table.drop(columns=[c for c in ("Total", "share %") if c in table.columns])
                table = (bodyp.div(bodyp.sum(axis=1), axis=0) if mode == "row %"
                         else bodyp.div(bodyp.sum(axis=0), axis=1)).fillna(0) * 100
            else:
                mode = "amounts"
        except Exception as e:
            messagebox.showerror("Pivot", str(e))
            return
        self._last_pivot = table

        fig = self.pv_fig
        fig.clear()
        ax = fig.add_subplot(111)
        if cd is None:
            ser = table.iloc[:, 0]
            if agg in ("sum", "count") and len(ser) > 1 and (ser > 0).all():
                ax.pie(ser.values, labels=ser.index, autopct="%1.0f%%", startangle=90, textprops={"fontsize": 8})
                ax.axis("equal")
            else:
                ser.plot.bar(ax=ax, rot=45)
                ax.set_ylabel(f"{agg} of {vname}")
        else:
            body = table.drop(columns=[c for c in ("Total", "share %") if c in table.columns])
            body.plot(kind="bar", stacked=agg in ("sum", "count"), ax=ax, rot=45)
            ax.legend(fontsize=7, title=str(cname))
        head = f"{agg} of {vname} by {rname}" + (f" x {cname}" if cd is not None else "")
        if mode != "amounts":
            head += f"   [{mode}]"
        if self.filter_var.get() != "(all)":
            head += f"   [category = {self.filter_var.get()}]"
        ax.set_title(head, fontsize=10)
        fig.tight_layout()
        self.pv_canvas.draw()
        self._last_pivot_meta = head
        label = "Grand total" if agg in ("sum", "count") else "Overall mean"
        body = table.to_string(float_format=lambda x: f"{x:,.2f}")
        self.pv_txt.delete("1.0", "end")
        tail = f"{label}: {grand:,.2f}"
        if mode != "amounts":
            tail = f"Each {'row' if mode == 'row %' else 'column'} sums to 100%.  " + tail
        self.pv_txt.insert("1.0", f"{head}\n\n{body}\n\n{tail}")
        self._refresh_chart_queue()

    def export_pivot(self):
        if self._last_pivot is None:
            messagebox.showinfo("Pivot", "Build a pivot first.")
            return
        self._export_df_dialog(self._last_pivot, default_name="pivot", include_index=True,
                               title=self._last_pivot_meta or "Pivot Table")

    # ---------- association rules ----------
    def _build_rules(self):
        f = ttk.Frame(self.nb)
        self.nb.add(f, text="Associations")
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=4)
        self.ar_vars = {}
        for key, lbl, default, w in (("sup", "Min support %", "1", 5), ("conf", "Min confidence %", "30", 5),
                                     ("lift", "Min lift", "1.0", 5), ("len", "Max rule size", "2", 3),
                                     ("top", "Show top", "20", 4)):
            ttk.Label(bar, text=lbl).pack(side="left", padx=(8, 2))
            v = tk.StringVar(value=default)
            ttk.Entry(bar, textvariable=v, width=w).pack(side="left")
            self.ar_vars[key] = v
        ttk.Button(bar, text="Find rules", command=self.run_rules).pack(side="left", padx=10)
        ttk.Button(bar, text="Export rules...", command=self.export_rules).pack(side="right", padx=2)
        ttk.Button(bar, text="Pin to report",
                   command=lambda: self.pin_chart(self.ar_fig, "Association Rules (Top Lift)", "Associations")
                   ).pack(side="right", padx=2)
        ttk.Button(bar, text="Save chart...",
                   command=lambda: self.save_chart(self.ar_fig, "association_rules")).pack(side="right", padx=2)
        self.ar_txt = tk.Text(f, height=14, wrap="none", font=("Consolas", 10))
        self.ar_txt.pack(side="bottom", fill="x")
        self.ar_fig = Figure(figsize=(6, 3.4), dpi=100)
        self.ar_canvas = FigureCanvasTkAgg(self.ar_fig, master=f)
        self.ar_canvas.get_tk_widget().pack(fill="both", expand=True)

    def run_rules(self):
        if self.df is None:
            messagebox.showerror("Associations", "Load a file first.")
            return
        tc, ic = self.role("txn"), self.role("item")
        if tc is None or ic is None:
            messagebox.showerror("Associations",
                                 "Set Transaction / basket ID and Item / product in the Mapping tab.\n"
                                 "The data needs one row per item bought, with a basket ID.")
            return
        try:
            sup = float(self.ar_vars["sup"].get()) / 100
            conf = float(self.ar_vars["conf"].get()) / 100
            lift = float(self.ar_vars["lift"].get())
            mlen = max(2, min(4, int(self.ar_vars["len"].get())))
            top = max(1, int(self.ar_vars["top"].get()))
            if not 0 < sup <= 1:
                raise ValueError("Min support must be between 0 and 100 %.")
            basket, st = build_basket(self.filtered_df(), tc, ic, sup)
            rules = find_rules(basket, sup, conf, lift, mlen)
        except ImportError:
            messagebox.showerror("Associations", "Needs mlxtend: pip install mlxtend")
            return
        except Exception as e:
            messagebox.showerror("Associations", str(e))
            return

        lines = [f"{st['n_txn']} baskets, {st['n_items']} distinct items "
                 f"({st['kept_items']} frequent enough to analyze), avg {st['avg_items']:.2f} items per basket."]
        if st["truncated"]:
            lines.append("Note: only the 300 most frequent items were analyzed.")
        if st["multi_share"] < 0.2:
            lines.append(f"Warning: only {st['multi_share']:.0%} of baskets have 2+ items, so few rules are possible. "
                         "Make sure each row is one item and the ID column identifies the basket.")
        fig = self.ar_fig
        fig.clear()
        if rules.empty:
            lines += ["", "No rules found. Try lowering min support, confidence or lift."]
            self.ar_canvas.draw()
            shown = pd.DataFrame()
        else:
            n = len(basket)
            shown = rules.head(top).copy()
            shown["baskets"] = (shown["support"] * n).round().astype(int)
            shown["support"] = shown["support"] * 100
            shown["confidence"] = shown["confidence"] * 100
            shown = shown.rename(columns={"support": "support %", "confidence": "conf %"})
            lines += ["", f"{len(rules)} rules found (showing top {len(shown)}, sorted by lift):",
                      shown.to_string(index=False, float_format=lambda x: f"{x:,.2f}"), "",
                      "In plain words:"]
            for _, r in rules.head(3).iterrows():
                lines.append(f"  {r['confidence']:.0%} of baskets with [{r['if']}] also contain [{r['then']}] "
                             f"(lift {r['lift']:.2f}, {r['support']:.1%} of all baskets).")
            lines.append("Lift > 1 means the items are bought together more often than chance would predict.")
            best = rules.head(10)
            ax = fig.add_subplot(111)
            labels = [(f"{a} -> {b}")[:48] for a, b in zip(best["if"], best["then"])]
            ax.barh(labels[::-1], best["lift"].values[::-1], color="tab:blue")
            ax.axvline(1, color="gray", ls=":")
            ax.set_xlabel("lift")
            ax.set_title("Top Association Rules by Lift", fontsize=10)
            ax.tick_params(axis="y", labelsize=7)
            fig.tight_layout()
            self.ar_canvas.draw()
        txt = "\n".join(lines)
        self.ar_txt.delete("1.0", "end")
        self.ar_txt.insert("1.0", txt)
        self._last_rules = {"df": shown, "text": txt, "title": "Association Rules (Top Lift)"}
        self._refresh_chart_queue()

    def export_rules(self):
        if not self._last_rules or self._last_rules["df"].empty:
            messagebox.showinfo("Associations", "Find rules first.")
            return
        self._export_df_dialog(self._last_rules["df"], default_name="association_rules",
                               title="Association Rules")

    # ---------- what-if (price elasticity) ----------
    def _build_whatif(self):
        f = ttk.Frame(self.nb)
        self.nb.add(f, text="What-if")
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=4)
        self.wi_freq = ttk.Combobox(bar, values=["Week", "Month", "Quarter"], state="readonly", width=9)
        self.wi_freq.set("Month")
        self.wi_chg = tk.StringVar(value="-10")
        self.wi_cost = tk.StringVar(value="")
        ttk.Label(bar, text="Per").pack(side="left", padx=(8, 2))
        self.wi_freq.pack(side="left")
        ttk.Label(bar, text="Price change %").pack(side="left", padx=(8, 2))
        ttk.Entry(bar, textvariable=self.wi_chg, width=6).pack(side="left")
        ttk.Label(bar, text="Unit cost (optional)").pack(side="left", padx=(8, 2))
        ttk.Entry(bar, textvariable=self.wi_cost, width=8).pack(side="left")
        ttk.Button(bar, text="Estimate & simulate", command=self.run_whatif).pack(side="left", padx=10)
        ttk.Button(bar, text="Export table...", command=self.export_whatif).pack(side="right", padx=2)
        ttk.Button(bar, text="Pin to report",
                   command=lambda: self.pin_chart(self.wi_fig, "Price Elasticity & What-if Simulation", "What-if")
                   ).pack(side="right", padx=2)
        ttk.Button(bar, text="Save chart...",
                   command=lambda: self.save_chart(self.wi_fig, "price_elasticity")).pack(side="right", padx=2)
        self.wi_txt = tk.Text(f, height=16, wrap="none", font=("Consolas", 10))
        self.wi_txt.pack(side="bottom", fill="x")
        self.wi_fig = Figure(figsize=(7, 3.4), dpi=100)
        self.wi_canvas = FigureCanvasTkAgg(self.wi_fig, master=f)
        self.wi_canvas.get_tk_widget().pack(fill="both", expand=True)

    def run_whatif(self):
        if self.df is None:
            messagebox.showerror("What-if", "Load a file first.")
            return
        pc, qc, dc = self.role("price"), self.role("quantity"), self.role("date")
        if pc is None or qc is None:
            messagebox.showerror("What-if", "Set Price and Quantity in the Mapping tab first.\n"
                                            "A Date column is optional but makes the estimate more reliable.")
            return
        freq = self.wi_freq.get()
        try:
            chg = float(self.wi_chg.get()) / 100
            if chg <= -1:
                raise ValueError("Price change must be above -100 %.")
            cost = float(self.wi_cost.get()) if self.wi_cost.get().strip() else None
            obs, mode = prepare_obs(self.filtered_df(), dc, pc, qc, freq)
            fit = fit_elasticity(obs, freq)
        except ImportError:
            messagebox.showerror("What-if", "Needs statsmodels: pip install statsmodels")
            return
        except Exception as e:
            messagebox.showerror("What-if", str(e))
            return

        e, lo, hi = fit["e"], fit["lo"], fit["hi"]
        lines = ["ESTIMATED FROM HISTORY. Observational data, so this is a rough guide, not a causal answer.", "",
                 f"Data: {fit['n']} observations, {mode}.",
                 f"Controls: {'seasonal dummies' if fit['seasonal'] else 'none (need 2+ full seasonal cycles and a date column)'}.",
                 f"Price elasticity: {e:.2f}   (95% CI {lo:.2f} to {hi:.2f}, p = {fit['pval']:.3f}, R2 = {fit['r2']:.2f})",
                 "Meaning: a 1% price increase changes quantity by about that many percent."]
        warn = []
        if e >= 0:
            warn.append("Elasticity is zero or positive, which is implausible. Likely confounded by promotions, "
                        "seasonality or stock limits, so the simulation is skipped.")
        if fit["pval"] > 0.10:
            warn.append("Not statistically significant: the data can't distinguish this from no price effect.")
        if fit["n"] < 24:
            warn.append("Few observations, so the estimate is shaky.")
        if not fit["seasonal"] and dc is not None:
            warn.append("Without seasonal controls, seasonality can bias the estimate.")
        if lo < 0 < hi:
            warn.append("The confidence interval includes both negative and positive values.")
        lines += [""] + [f"WARNING: {w}" for w in warn]

        fig = self.wi_fig
        fig.clear()
        ax1 = fig.add_subplot(121)
        ax1.scatter(obs["p"], obs["q"], s=12, alpha=0.6)
        pref, qref = float(np.exp(np.log(obs["p"]).mean())), float(np.exp(np.log(obs["q"]).mean()))
        grid = np.linspace(obs["p"].min() * 0.95, obs["p"].max() * 1.05, 60)
        ax1.plot(grid, qref * (grid / pref) ** e, color="tab:red", label=f"fitted (e={e:.2f})")
        ax1.set_xlabel("price")
        ax1.set_ylabel("quantity")
        ax1.legend(fontsize=8)

        rows = []
        if e < 0:
            base = obs.tail(6) if isinstance(obs.index, pd.DatetimeIndex) else obs
            p0, q0 = float(base["p"].mean()), float(base["q"].mean())
            unit = "per row" if dc is None else f"per {freq.lower()}, avg of last {len(base)} periods"
            p1, q1 = p0 * (1 + chg), q0 * (1 + chg) ** e
            lines += ["", f"Baseline ({unit}): price {p0:,.2f}, quantity {q0:,.2f}, revenue {p0 * q0:,.2f}",
                      f"Scenario {chg:+.0%} price: price {p1:,.2f}, quantity {q1:,.2f} ({q1 / q0 - 1:+.1%}), "
                      f"revenue {p1 * q1:,.2f} ({rev_change(chg, e):+.1%}, "
                      f"range {min(rev_change(chg, lo), rev_change(chg, hi)):+.1%} to "
                      f"{max(rev_change(chg, lo), rev_change(chg, hi)):+.1%})"]
            if cost is not None:
                pr0, pr1 = (p0 - cost) * q0, (p1 - cost) * q1
                lines.append(f"Profit at unit cost {cost:,.2f}: {pr0:,.2f} -> {pr1:,.2f}"
                             + (f" ({(pr1 - pr0) / abs(pr0):+.1%})" if pr0 else ""))
            for dd in (-20, -15, -10, -5, 5, 10, 15, 20):
                d = dd / 100
                a, b = rev_change(d, lo), rev_change(d, hi)
                row = {"price %": f"{dd:+d}", "qty %": f"{((1 + d) ** e - 1) * 100:+.1f}",
                       "revenue %": f"{rev_change(d, e) * 100:+.1f}",
                       "revenue range %": f"{min(a, b) * 100:+.1f} to {max(a, b) * 100:+.1f}"}
                if cost is not None and (p0 - cost) * q0:
                    row["profit %"] = f"{(((p0 * (1 + d) - cost) * q0 * (1 + d) ** e) / ((p0 - cost) * q0) - 1) * 100:+.1f}"
                rows.append(row)
            lines += ["", pd.DataFrame(rows).to_string(index=False), ""]
            lines.append("Demand is elastic (|e| > 1): price cuts tend to raise revenue, rises tend to lower it."
                         if e < -1 else
                         "Demand is inelastic (|e| < 1): price rises tend to raise revenue, cuts tend to lower it.")
            ax2 = fig.add_subplot(122)
            dg = np.linspace(-0.3, 0.3, 61)
            mid = rev_change(dg, e) * 100
            band = np.vstack([rev_change(dg, lo), rev_change(dg, hi)]) * 100
            ax2.plot(dg * 100, mid, color="tab:red", label="estimate")
            ax2.fill_between(dg * 100, band.min(axis=0), band.max(axis=0), color="tab:red", alpha=0.15, label="95% CI of e")
            ax2.axhline(0, color="gray", lw=0.8)
            ax2.axvline(0, color="gray", lw=0.8)
            ax2.set_xlabel("price change %")
            ax2.set_ylabel("revenue change %")
            ax2.legend(fontsize=8)
        fig.suptitle(f"Price Elasticity (e = {e:.2f})", fontsize=10)
        fig.tight_layout()
        self.wi_canvas.draw()
        txt = "\n".join(lines)
        self.wi_txt.delete("1.0", "end")
        self.wi_txt.insert("1.0", txt)
        self._last_whatif = {"fit": fit, "df": pd.DataFrame(rows) if rows else pd.DataFrame(),
                             "text": txt, "title": f"Price Elasticity & What-if (e={e:.2f})"}
        self._refresh_chart_queue()

    def export_whatif(self):
        if not self._last_whatif or self._last_whatif["df"].empty:
            messagebox.showinfo("What-if", "Run a valid elasticity simulation first.")
            return
        self._export_df_dialog(self._last_whatif["df"], default_name="whatif_scenarios",
                               title=self._last_whatif["title"])

    # ---------- ask AI ----------
    def _build_ai(self):
        f = ttk.Frame(self.nb)
        self.nb.add(f, text="Ask AI")
        cfg = ttk.Frame(f)
        cfg.pack(fill="x", pady=(6, 2))
        self.ai_api = ttk.Combobox(cfg, values=["Ollama (/api/chat)", "OpenAI-compatible (/v1/chat/completions)"],
                                   state="readonly", width=32)
        self.ai_api.current(0)
        self.ai_url = tk.StringVar(value="http://localhost:11434")
        self.ai_model = tk.StringVar(value="llama3.1:8b")
        self.ai_key = tk.StringVar(value="")
        ttk.Label(cfg, text="API").pack(side="left", padx=(8, 2))
        self.ai_api.pack(side="left")
        ttk.Label(cfg, text="URL").pack(side="left", padx=(8, 2))
        ttk.Entry(cfg, textvariable=self.ai_url, width=26).pack(side="left")
        ttk.Label(cfg, text="Model").pack(side="left", padx=(8, 2))
        self.ai_model_box = ttk.Combobox(cfg, textvariable=self.ai_model, width=18)
        self.ai_model_box.pack(side="left")
        ttk.Button(cfg, text="Fetch models", command=self.fetch_models).pack(side="left", padx=4)
        ttk.Label(cfg, text="Key").pack(side="left", padx=(8, 2))
        ttk.Entry(cfg, textvariable=self.ai_key, width=12, show="*").pack(side="left")
        row2 = ttk.Frame(f)
        row2.pack(fill="x", pady=2)
        self.ai_sample = tk.BooleanVar(value=False)
        self.ai_sample_n = tk.StringVar(value="300")
        ttk.Checkbutton(row2, text="Also send random sample rows:", variable=self.ai_sample).pack(side="left", padx=8)
        ttk.Spinbox(row2, from_=10, to=1000, increment=50, textvariable=self.ai_sample_n, width=6).pack(side="left")
        ttk.Label(row2, text="(otherwise only a summary leaves this app)").pack(side="left", padx=6)
        ttk.Button(row2, text="Export chat...", command=self.export_ai_chat).pack(side="right", padx=6)
        ttk.Button(row2, text="Send to Report Draft", command=self.send_ai_to_report).pack(side="right", padx=2)
        row3 = ttk.Frame(f)
        row3.pack(fill="x", pady=2)
        self.ai_q = tk.StringVar()
        qe = ttk.Entry(row3, textvariable=self.ai_q)
        qe.pack(side="left", fill="x", expand=True, padx=(8, 4))
        qe.bind("<Return>", lambda e: self.ask_ai(self.ai_q.get()))
        ttk.Button(row3, text="Ask", command=lambda: self.ask_ai(self.ai_q.get())).pack(side="left", padx=2)
        ttk.Button(row3, text="Summarize dataset", command=lambda: self.ask_ai(
            "Summarize this dataset: what it contains, notable patterns, and data quality problems.")
        ).pack(side="left", padx=2)
        ttk.Button(row3, text="Suggest decisions", command=lambda: self.ask_ai(
            "Suggest 3 concrete decisions someone could take from this data, name the evidence for each, "
            "and say which questions this data cannot answer.")).pack(side="left", padx=2)
        self.ai_status = ttk.Label(f, text="")
        self.ai_status.pack(anchor="w", padx=8)
        self.ai_out = tk.Text(f, wrap="word", font=("Consolas", 10))
        self.ai_out.pack(fill="both", expand=True, padx=4, pady=4)

    def build_context(self, limit=47000):
        df = self.df
        parts = [f"File: {self.fname}; {df.shape[0]} rows x {df.shape[1]} columns "
                 f"({len(self.orig) - len(df)} rows excluded by the user)."]
        roles = {k: v.get() for k, v in self.role_vars.items() if v.get() != "(none)"}
        if roles:
            parts.append(f"Column roles: {roles}")
        info = pd.DataFrame({"dtype": df.dtypes.astype(str), "missing %": (df.isna().mean() * 100).round(1),
                             "unique": df.nunique()})
        parts.append("Columns:\n" + info.to_string())
        num = df.select_dtypes("number")
        if not num.empty:
            parts.append("Numeric summary:\n" + num.describe().T.round(2).to_string())
        for c in df.select_dtypes(exclude="number").columns[:5]:
            parts.append(f"Most common values of {c}:\n" + df[c].astype(str).value_counts().head(5).to_string())
        parts.append("Auto insights:\n" + self.insights_txt.get("1.0", "end").strip())
        if self._last_ts is not None:
            parts.append("Time Series analysis:\n" + self._last_ts["text"][:1800])
        if self._last_fc is not None:
            parts.append("Forecast analysis:\n" + self._last_fc["text"][:1800])
        if self._last_pivot is not None:
            parts.append("Pivot table built by the user:\n" + self.pv_txt.get("1.0", "end").strip()[:1800])
        if self._last_sql is not None and not self._last_sql["df"].empty:
            sq_prev = self._last_sql["df"].head(25).to_string(index=False)
            parts.append(f"SQL query ({self._last_sql['sql']}):\n{sq_prev[:1500]}")
        if self._last_rules is not None:
            parts.append("Association rules analysis:\n" + self._last_rules["text"][:1500])
        if self._last_whatif is not None:
            parts.append("Price elasticity & What-if analysis:\n" + self._last_whatif["text"][:1800])
        text = "\n\n".join(parts)
        if self.ai_sample.get():
            try:
                n = max(1, min(1000, int(self.ai_sample_n.get())))
            except ValueError:
                n = 300
            samp = df.sample(min(n, len(df)), random_state=0).to_csv(index=False)
            room = limit - len(text) - 300
            if len(samp) > room:
                samp = samp[:max(room, 0)].rsplit("\n", 1)[0]  # cut on a row boundary
            kept = max(samp.count("\n") - 1, 0)
            text += (f"\n\nSample rows (CSV, a random {kept} of {len(df)} rows; "
                     f"counts taken from the sample are NOT totals):\n" + samp)
        return text[:limit]

    def ask_ai(self, question):
        question = question.strip()
        if self.df is None:
            messagebox.showerror("Ask AI", "Load a file first.")
            return
        if not question or self.ai_busy:
            return
        system = ("You are a data analyst inside a decision-support app. Use only the data summary you are given. "
                  "Be concise and concrete, mention data-quality problems that affect your answer, and say plainly "
                  "when the data cannot support a conclusion. Do not invent numbers. If sample rows are included they are "
                  "only a sample, so never present counts from them as totals; use the summary statistics for totals.")
        user = f"DATA SUMMARY\n{self.build_context()}\n\nQUESTION\n{question}"
        cfg = (self.ai_api.get(), self.ai_url.get(), self.ai_model.get(), self.ai_key.get())
        self.ai_out.insert("end", f"\n> {question}\n")
        self.ai_out.see("end")
        self.ai_busy = True
        self.ai_status.config(text=f"thinking... (about {len(user) // 3} tokens sent; context window is 16384)")
        threading.Thread(target=self._ai_worker, args=(cfg, system, user), daemon=True).start()
        self.after(100, self._ai_poll)

    def _ai_worker(self, cfg, system, user):
        try:
            text = call_llm(*cfg, system, user)
        except Exception as e:
            text = f"[error] {e}"
        self.ai_results.put(text)

    def _ai_poll(self):
        try:
            self._ai_done(self.ai_results.get_nowait())
        except queue.Empty:
            if self.ai_busy:
                self.after(100, self._ai_poll)

    def _ai_done(self, text):
        self.ai_busy = False
        self.ai_status.config(text="")
        self.ai_out.insert("end", text.strip() + "\n")
        self.ai_out.see("end")

    def fetch_models(self):
        url = self.ai_url.get().strip()
        self.ai_status.config(text="Fetching local Ollama models...")

        def worker():
            try:
                models = fetch_ollama_models(url)
                self.after(0, lambda: self._models_loaded(models, None))
            except Exception as e:
                self.after(0, lambda err=str(e): self._models_loaded([], err))

        threading.Thread(target=worker, daemon=True).start()

    def _models_loaded(self, models, err):
        if err:
            self.ai_status.config(text="")
            messagebox.showerror("Ollama models", err)
            return
        if not models:
            self.ai_status.config(text="Connected to Ollama, but no models found.")
            return
        self.ai_model_box["values"] = models
        if self.ai_model.get() not in models:
            self.ai_model.set(models[0])
        self.ai_status.config(text=f"Found {len(models)} Ollama model(s): {', '.join(models[:6])}")

    def send_ai_to_report(self):
        txt = self.ai_out.get("1.0", "end").strip()
        if not txt:
            messagebox.showinfo("Ask AI", "No AI output yet.")
            return
        self.rp_txt.delete("1.0", "end")
        self.rp_txt.insert("1.0", txt)
        self.nb.select(self.export_tab)

    def export_ai_chat(self):
        txt = self.ai_out.get("1.0", "end").strip()
        if not txt:
            messagebox.showinfo("Ask AI", "No AI conversation to export yet.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".md",
            initialfile=f"{sanitize_filename(self.fname or 'data')}_ai_notes.md",
            filetypes=[("Markdown", "*.md"), ("Text", "*.txt"), ("HTML", "*.html"),
                       ("Word document", "*.docx"), ("PDF document", "*.pdf")],
        )
        if not path:
            return
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext in (".md", ".txt"):
                with open(path, "w", encoding="utf-8") as fh:
                    fh.write(txt + "\n")
            else:
                b = ReportBundle(
                    title=f"AI Analysis Notes — {self.fname or 'Dataset'}",
                    subtitle=f"Model: {self.ai_model.get()}",
                    generated_at=now_timestamp(),
                    filename=self.fname or "dataset",
                    ai_narrative=txt,
                )
                if ext == ".html":
                    export_html(b, path)
                elif ext == ".docx":
                    export_docx(b, path)
                elif ext == ".pdf":
                    export_pdf(b, path)
            messagebox.showinfo("Exported", f"Saved AI notes to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export failed", str(e))

    # ---------- SQL (dynamic) ----------
    def _build_sql(self):
        f = ttk.Frame(self.nb)
        self.nb.add(f, text="SQL")
        b1 = ttk.Frame(f)
        b1.pack(fill="x", pady=(6, 2))
        self.sq_group = ttk.Combobox(b1, state="readonly", width=20, postcommand=self._sql_fill_group)
        self.sq_metric = ttk.Combobox(b1, state="readonly", width=16, postcommand=self._sql_fill_metric)
        self.sq_func = ttk.Combobox(b1, values=["SUM", "AVG", "COUNT", "MIN", "MAX"], state="readonly", width=7)
        self.sq_group.set("(none)")
        self.sq_metric.set("(rows)")
        self.sq_func.set("SUM")
        for w, lbl in ((self.sq_group, "Group by"), (self.sq_metric, "Metric"), (self.sq_func, "Function")):
            ttk.Label(b1, text=lbl).pack(side="left", padx=(8, 2))
            w.pack(side="left")
        b2 = ttk.Frame(f)
        b2.pack(fill="x", pady=2)
        self.sq_wcol = ttk.Combobox(b2, state="readonly", width=20, postcommand=self._sql_fill_wcol)
        self.sq_wcol.set("(none)")
        self.sq_op = ttk.Combobox(b2, values=["=", "!=", ">", "<", ">=", "<=", "LIKE"], state="readonly", width=6)
        self.sq_op.set("=")
        self.sq_wval = ttk.Combobox(b2, width=24, postcommand=self._sql_fill_wval)
        self.sq_limit = ttk.Spinbox(b2, from_=0, to=5000, increment=10, width=6)
        self.sq_limit.set(20)
        for w, lbl in ((self.sq_wcol, "Where"), (self.sq_op, ""), (self.sq_wval, ""), (self.sq_limit, "Limit (0 = all)")):
            if lbl:
                ttk.Label(b2, text=lbl).pack(side="left", padx=(8, 2))
            w.pack(side="left", padx=(2, 0))
        ttk.Button(b2, text="Build SQL", command=self.sql_build).pack(side="left", padx=(12, 2))
        ttk.Button(b2, text="Build & run", command=lambda: (self.sql_build(), self.run_sql())).pack(side="left", padx=2)
        ttk.Button(b2, text="Run SQL", command=self.run_sql).pack(side="left", padx=2)
        ttk.Button(b2, text="Export result...", command=self.export_sql).pack(side="right", padx=2)
        ttk.Button(b2, text="Pin to report",
                   command=lambda: self.pin_chart(self.sq_fig, "SQL Query Chart", "SQL")).pack(side="right", padx=2)
        ttk.Button(b2, text="Save chart...",
                   command=lambda: self.save_chart(self.sq_fig, "sql_chart")).pack(side="right", padx=2)
        ttk.Label(f, text="Query (table name: data). You can edit the SQL by hand. Read-only: changes are blocked."
                  ).pack(anchor="w", padx=8)
        self.sq_edit = tk.Text(f, height=6, wrap="word", font=("Consolas", 10))
        self.sq_edit.pack(fill="x", padx=6, pady=2)
        self.sq_edit.insert("1.0", "SELECT * FROM data LIMIT 20")
        self.sq_status = ttk.Label(f, text="")
        self.sq_status.pack(anchor="w", padx=8)
        gf = ttk.Frame(f)
        gf.pack(fill="both", expand=True)
        self.sq_tree = ttk.Treeview(gf, show="headings", height=8)
        ys = ttk.Scrollbar(gf, orient="vertical", command=self.sq_tree.yview)
        xs = ttk.Scrollbar(gf, orient="horizontal", command=self.sq_tree.xview)
        self.sq_tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="right", fill="y")
        xs.pack(side="bottom", fill="x")
        self.sq_tree.pack(fill="both", expand=True)
        self.sq_fig = Figure(figsize=(6, 2.6), dpi=100)
        self.sq_canvas = FigureCanvasTkAgg(self.sq_fig, master=f)
        self.sq_canvas.get_tk_widget().pack(fill="both", expand=True)

    def _sql_fill_group(self):
        if self.df is not None:
            ch = ["(none)"] + [str(c) for c in self.df.columns]
            if self.role("date") is not None:
                ch += ["[Date] Year", "[Date] Month"]
            self.sq_group["values"] = ch

    def _sql_fill_metric(self):
        if self.df is not None:
            self.sq_metric["values"] = ["(rows)"] + [str(c) for c in self.df.select_dtypes("number").columns]

    def _sql_fill_wcol(self):
        if self.df is not None:
            self.sq_wcol["values"] = ["(none)"] + [str(c) for c in self.df.columns]

    def _sql_fill_wval(self):
        c = self.sq_wcol.get()
        if self.df is not None and c != "(none)":
            for col in self.df.columns:
                if str(col) == c:
                    self.sq_wval["values"] = sorted(self.df[col].dropna().astype(str).unique())[:200]

    def sql_build(self):
        if self.df is None:
            messagebox.showerror("SQL", "Load a file first.")
            return
        try:
            numeric = {str(c) for c in self.df.select_dtypes("number").columns}
            date_col = self.role("date")
            sql = build_sql(self.sq_group.get(), self.sq_metric.get(), self.sq_func.get(), self.sq_wcol.get(),
                            self.sq_op.get(), self.sq_wval.get(), int(self.sq_limit.get()), numeric,
                            str(date_col) if date_col is not None else None)
        except Exception as e:
            messagebox.showerror("SQL", str(e))
            return
        self.sq_edit.delete("1.0", "end")
        self.sq_edit.insert("1.0", sql)

    def _sql_conn(self):
        if self._sql_conn_obj is None or self._sql_src is not self.df:
            if self._sql_conn_obj is not None:
                self._sql_conn_obj.close()
            conn = sqlite3.connect(":memory:")
            d = self.df.copy()
            d.columns = [str(c) for c in d.columns]
            for c in d.columns:
                if pd.api.types.is_datetime64_any_dtype(d[c]):
                    d[c] = d[c].dt.strftime("%Y-%m-%d")
            d.to_sql("data", conn, index=False, if_exists="replace")
            conn.execute("PRAGMA query_only = ON")
            self._sql_conn_obj, self._sql_src = conn, self.df
        return self._sql_conn_obj

    def run_sql(self):
        if self.df is None:
            messagebox.showerror("SQL", "Load a file first.")
            return
        sql = self.sq_edit.get("1.0", "end").strip().rstrip(";")
        if not sql:
            return
        try:
            cur = self._sql_conn().execute(sql)
            cols = [d[0] for d in cur.description] if cur.description else []
            rows = cur.fetchmany(5000)
        except Exception as e:
            messagebox.showerror("SQL", str(e))
            return
        self.sq_tree.delete(*self.sq_tree.get_children())
        self.sq_tree["columns"] = cols
        for c in cols:
            self.sq_tree.heading(c, text=c)
            self.sq_tree.column(c, width=130, stretch=False)
        for r in rows:
            self.sq_tree.insert("", "end", values=[f"{v:,.2f}" if isinstance(v, float) else v for v in r])
        self.sq_status.config(text=f"{len(rows)} rows" + (" (capped at 5000)" if len(rows) == 5000 else ""))
        fig = self.sq_fig
        fig.clear()
        try:
            vals = [float(r[-1]) for r in rows]
            ok = len(cols) >= 2 and len(rows) > 1
        except (TypeError, ValueError):
            ok = False
        if ok:
            ax = fig.add_subplot(111)
            labels = [str(r[0]) for r in rows]
            if len(rows) > 40:
                ax.plot(vals)
            else:
                ax.bar(labels, vals)
                ax.tick_params(axis="x", rotation=45, labelsize=7)
            ax.set_ylabel(cols[-1])
            ax.set_title(f"SQL Result: {cols[-1]} by {cols[0]}", fontsize=10)
            fig.tight_layout()
        self.sq_canvas.draw()
        self._last_sql = {"sql": sql, "df": pd.DataFrame(rows, columns=cols)}
        self._refresh_chart_queue()

    def export_sql(self):
        if not self._last_sql or self._last_sql["df"].empty:
            messagebox.showinfo("SQL", "Run a SQL query first.")
            return
        self._export_df_dialog(self._last_sql["df"], default_name="sql_result", title="SQL Query Result")

    def _text_tab(self, name, export_cmd=None):
        f = ttk.Frame(self.nb)
        self.nb.add(f, text=name)
        if export_cmd is not None:
            bar = ttk.Frame(f)
            bar.pack(fill="x", pady=3, padx=4)
            ttk.Button(bar, text=f"Export {name.lower()}...", command=export_cmd).pack(side="right")
        t = tk.Text(f, wrap="none", font=("Consolas", 10))
        t.pack(fill="both", expand=True)
        return t

    # ---------- loading ----------
    def open_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Data files", "*.csv *.xlsx *.xls"), ("All", "*.*")])
        if not path:
            return
        try:
            self.df = read_any(path)
        except Exception as e:
            messagebox.showerror("Load failed", str(e))
            return
        self.df, conv = convert_money(self.df)
        self.load_note = ("converted to numbers: " + ", ".join(conv)) if conv else ""
        self.df = self.df.reset_index(drop=True)
        self.orig = self.df.copy()
        self.history = []
        self._last_ts = None
        self._last_fc = None
        self._last_pivot = None
        self._last_pivot_meta = ""
        self._last_sql = None
        self._last_rules = None
        self._last_whatif = None
        self._last_chart_title = ""
        self._bi_star = None
        self._bi_role_overrides = {}
        self.pinned_charts = []
        for fig, cv in (
            (self.fig, self.canvas), (self.ts_fig, self.ts_canvas), (self.fc_fig, self.fc_canvas),
            (self.pv_fig, self.pv_canvas), (self.sq_fig, self.sq_canvas),
            (self.ar_fig, self.ar_canvas), (self.wi_fig, self.wi_canvas),
        ):
            fig.clear()
            cv.draw()
        for v in self.role_vars.values():
            v.set("(none)")
        self.filter_var.set("(all)")
        self._guess_pending = True
        self.fname = path.replace("\\", "/").split("/")[-1]
        self.rp_title.set(f"Data Analysis Report — {os.path.splitext(self.fname)[0]}")
        self.rp_txt.delete("1.0", "end")
        cols = list(map(str, self.df.columns))
        self.col_x["values"] = cols
        self.col_y["values"] = cols
        self.col_x.current(0)
        self.col_y.current(min(1, len(cols) - 1))
        self.refresh()
        self._refresh_chart_queue()
        self._sync_filtered_export_controls()
        self._sync_bi_dashboard_controls()

    def refresh(self):
        self._bi_star = None
        r, c = self.df.shape
        gone_r = len(self.orig) - r
        gone_c = self.orig.shape[1] - c
        self.status.config(text=f"{self.fname}  |  {r} rows x {c} cols  |  excluded: {gone_r} rows, {gone_c} cols"
                                   + (f"  |  {self.load_note}" if self.load_note else ""))
        cols = list(map(str, self.df.columns))
        for box in (self.col_x, self.col_y):
            keep = box.get()
            box["values"] = cols
            box.set(keep if keep in cols else cols[0])
        self.fill_table()
        self.fill_stats()
        self.fill_insights()
        self.update_mapping()

    # ---------- excluding rows ----------
    def _drop(self, ids):
        ids = list(ids)
        if not ids:
            messagebox.showinfo("Nothing to exclude", "No rows matched.")
            return
        if len(ids) >= len(self.df):
            messagebox.showwarning("Too much", "That would exclude every row.")
            return
        self.history.append(self.df)
        self.df = self.df.drop(index=ids)
        self.refresh()

    def exclude_selected(self):
        if self.df is None:
            return
        self._drop(int(i) for i in self.tree.selection())

    def exclude_query(self):
        if self.df is None:
            return
        expr = self.query_var.get().strip()
        if not expr:
            return
        try:  # e.g.  Attack > 100   |   `Type 1` == "Water"   |   Name.str.contains("Mega")
            ids = self.df.query(expr, engine="python").index
        except Exception as e:
            messagebox.showerror("Bad query", str(e))
            return
        self._drop(ids)

    def column_dialog(self):
        if self.df is None:
            return
        win = tk.Toplevel(self)
        win.title("Exclude columns")
        win.geometry("320x440")
        cols = list(self.df.columns)
        lb = tk.Listbox(win, selectmode="extended", exportselection=False)
        for c in cols:
            lb.insert("end", f"{c}  ({self.df[c].dtype})")
        lb.pack(fill="both", expand=True, padx=6, pady=6)

        def go():
            names = [cols[i] for i in lb.curselection()]
            win.destroy()
            if names:
                self._drop_cols(names)

        ttk.Button(win, text="Exclude selected columns", command=go).pack(pady=(0, 8))

    def _drop_cols(self, names):
        if len(names) >= self.df.shape[1]:
            messagebox.showwarning("Too much", "That would exclude every column.")
            return
        self.history.append(self.df)
        self.df = self.df.drop(columns=names)
        self.refresh()

    def undo(self):
        if self.history:
            self.df = self.history.pop()
            self.refresh()

    def restore_all(self):
        if self.orig is not None:
            self.df = self.orig.copy()
            self.history = []
            self.refresh()

    def fill_table(self):
        self.tree.delete(*self.tree.get_children())
        cols = list(map(str, self.df.columns))
        self.tree["columns"] = cols
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=110, stretch=False)
        head = self.df.head(1000)
        for idx, row in zip(head.index, head.itertuples(index=False)):
            self.tree.insert("", "end", iid=str(idx), values=["" if pd.isna(v) else v for v in row])

    def fill_stats(self):
        df = self.df
        out = [f"Shape: {df.shape}", f"Duplicate rows: {df.duplicated().sum()}", ""]
        info = pd.DataFrame({"dtype": df.dtypes.astype(str),
                             "missing": df.isna().sum(),
                             "missing %": (df.isna().mean() * 100).round(1),
                             "unique": df.nunique()})
        out += [info.to_string(), "", "Describe:", df.describe(include="all").T.to_string()]
        self.stats_txt.delete("1.0", "end")
        self.stats_txt.insert("1.0", "\n".join(out))

    def fill_insights(self):
        df, notes = self.df, []
        n = len(df)
        dup = df.duplicated().sum()
        if dup:
            notes.append(f"! {dup} duplicate rows ({dup / n:.1%}). Consider dropping them.")
        for c in df.columns:
            miss = df[c].isna().mean()
            if miss > 0.4:
                notes.append(f"! '{c}' is {miss:.0%} empty. Probably drop it.")
            elif miss > 0:
                notes.append(f"- '{c}' has {miss:.0%} missing. Impute or drop rows.")
            if df[c].nunique(dropna=True) <= 1:
                notes.append(f"! '{c}' is constant, so it's useless for analysis.")
            elif df[c].dtype == object and df[c].nunique() > 0.9 * n and n > 20:
                notes.append(f"- '{c}' looks like an ID/free text (almost all unique).")

        num = df.select_dtypes("number")
        for c in num.columns:
            q1, q3 = num[c].quantile([.25, .75])
            iqr = q3 - q1
            if iqr > 0:
                k = ((num[c] < q1 - 1.5 * iqr) | (num[c] > q3 + 1.5 * iqr)).sum()
                if k:
                    notes.append(f"- '{c}' has {k} outliers by the IQR rule.")
            if abs(num[c].skew()) > 1:
                notes.append(f"- '{c}' is skewed (skew={num[c].skew():.2f}). Maybe log-transform.")

        if num.shape[1] > 1:
            corr = num.corr()
            seen = set()
            for a in corr.columns:
                for b in corr.columns:
                    if a != b and (b, a) not in seen and abs(corr.loc[a, b]) > 0.8:
                        notes.append(f"* '{a}' and '{b}' are strongly correlated (r={corr.loc[a, b]:.2f}).")
                        seen.add((a, b))

        if not notes:
            notes.append("Nothing alarming found.")
        self.insights_txt.delete("1.0", "end")
        self.insights_txt.insert("1.0", "\n".join(notes))

    # ---------- plotting ----------
    def _draw_chart_on_figure(self, fig, df, kind, x, y, title_override=None):
        """Desenează graficul ales pe orice figură Matplotlib (folosit atât de tabul Charts cât și de fereastra de Export Filtrat)."""
        fig.clear()
        ax = fig.add_subplot(111)
        if kind == "Histogram":
            ax.hist(pd.to_numeric(df[x], errors="coerce").dropna(), bins=30)
            title = f"Histogram of {x}"
        elif kind == "Boxplot":
            ax.boxplot(pd.to_numeric(df[x], errors="coerce").dropna())
            title = f"Boxplot of {x}"
        elif kind == "Bar (top values)":
            df[x].value_counts().head(15).plot.bar(ax=ax)
            title = f"Top Values of {x}"
        elif kind == "Scatter":
            ax.scatter(pd.to_numeric(df[x], errors="coerce"),
                       pd.to_numeric(df[y], errors="coerce"), s=10, alpha=.6)
            ax.set_ylabel(y)
            title = f"Scatter: {x} vs {y}"
        elif kind == "Correlation heatmap":
            corr = df.select_dtypes("number").corr()
            im = ax.imshow(corr, cmap="coolwarm", vmin=-1, vmax=1)
            ax.set_xticks(range(len(corr)), corr.columns, rotation=90)
            ax.set_yticks(range(len(corr)), corr.columns)
            fig.colorbar(im)
            title = "Correlation Heatmap"
        else:
            title = kind
        if kind != "Correlation heatmap":
            ax.set_xlabel(x)
        final_title = title_override.strip() if (title_override and title_override.strip()) else title
        ax.set_title(final_title, fontsize=10)
        fig.tight_layout()
        return final_title

    def plot(self):
        if self.df is None:
            return
        df, kind = self.df, self.chart_type.get()
        x, y = self.col_x.get(), self.col_y.get()
        try:
            self._last_chart_title = self._draw_chart_on_figure(self.fig, df, kind, x, y)
        except Exception as e:
            messagebox.showerror("Plot failed", str(e))
        self.canvas.draw()
        self._refresh_chart_queue()

    def open_chart_export_dialog(self):
        """Deschide fereastra de filtrare + previzualizare + alegere format pentru exportul graficului din tabul Charts."""
        if self.df is None:
            messagebox.showerror("Export chart", "Load a file first.")
            return

        # [BOILERPLATE] Fereastră modală Toplevel pentru filtrare & export grafic
        win = tk.Toplevel(self)
        win.title("Filter & Export Chart")
        win.geometry("940x700")
        win.transient(self)

        cols = [str(c) for c in self.df.columns]
        num_cols = [str(c) for c in self.df.select_dtypes("number").columns]
        opt_cols = ["(none)"] + cols
        opt_num = ["(none)"] + num_cols

        # Stare locală a ferestrei (datele filtrate curente + notele de filtru)
        state = {"df": self.df.copy(), "notes": [], "title": self._last_chart_title or self.chart_type.get()}

        # 1. Bara de filtrare (exact ca în Filtered Exports, aplicată live pe previzualizare)
        flt = ttk.LabelFrame(win, text="1. Filtrează datele înainte de export", padding=6)
        flt.pack(fill="x", padx=8, pady=(8, 4))

        r1 = ttk.Frame(flt)
        r1.pack(fill="x", pady=2)
        d_col = ttk.Combobox(r1, values=opt_cols, state="readonly", width=15)
        d_role = self.role("date")
        d_col.set(str(d_role) if d_role is not None else "(none)")
        d_from = tk.StringVar()
        d_to = tk.StringVar()
        c_col = ttk.Combobox(r1, values=opt_cols, state="readonly", width=15)
        c_role = self.role("category")
        c_col.set(str(c_role) if c_role is not None else "(none)")
        c_val = ttk.Combobox(r1, width=16)
        c_val.set("(all)")

        def _fill_cvals():
            col = c_col.get()
            vals = ["(all)"]
            if col != "(none)" and col in self.df.columns:
                vals += sorted(self.df[col].dropna().astype(str).unique())[:300]
            c_val["values"] = vals

        c_val.configure(postcommand=_fill_cvals)

        for lbl, w in (
            ("Dată:", d_col),
            ("De la:", ttk.Entry(r1, textvariable=d_from, width=11)),
            ("Până la:", ttk.Entry(r1, textvariable=d_to, width=11)),
            ("Coloană:", c_col),
            ("=", c_val),
        ):
            ttk.Label(r1, text=lbl).pack(side="left", padx=(5, 2))
            w.pack(side="left")

        r2 = ttk.Frame(flt)
        r2.pack(fill="x", pady=2)
        n_col = ttk.Combobox(r2, values=opt_num, state="readonly", width=15)
        n_col.set("(none)")
        n_min = tk.StringVar()
        n_max = tk.StringVar()
        q_var = tk.StringVar()
        for lbl, w in (
            ("Numeric:", n_col),
            ("Min:", ttk.Entry(r2, textvariable=n_min, width=9)),
            ("Max:", ttk.Entry(r2, textvariable=n_max, width=9)),
            ("Query:", ttk.Entry(r2, textvariable=q_var, width=22)),
        ):
            ttk.Label(r2, text=lbl).pack(side="left", padx=(5, 2))
            w.pack(side="left")

        status_lbl = ttk.Label(flt, text=f"Rânduri afișate: {len(self.df):,} / {len(self.df):,}")

        # 2. Previzualizare grafic (live)
        prev_box = ttk.LabelFrame(win, text="2. Previzualizare grafic (pe datele filtrate)", padding=4)
        prev_box.pack(fill="both", expand=True, padx=8, pady=4)
        pfig = Figure(figsize=(7.2, 4.0), dpi=100)
        pcanvas = FigureCanvasTkAgg(pfig, master=prev_box)
        pcanvas.get_tk_widget().pack(fill="both", expand=True)

        # 3. Alegere titlu + format de export
        fmt_box = ttk.LabelFrame(win, text="3. Format de export & acțiuni", padding=6)
        fmt_box.pack(fill="x", padx=8, pady=(0, 8))

        fr1 = ttk.Frame(fmt_box)
        fr1.pack(fill="x", pady=2)
        title_var = tk.StringVar(value="")
        ttk.Label(fr1, text="Titlu grafic (opțional):").pack(side="left", padx=(0, 4))
        ttk.Entry(fr1, textvariable=title_var, width=32).pack(side="left", padx=(0, 12))

        EXPORT_FORMATS = [
            ("PNG image (300 DPI)", ".png", "png"),
            ("SVG vector", ".svg", "svg"),
            ("PDF vector (doar grafic)", ".pdf", "pdf_vec"),
            ("JPEG image (300 DPI)", ".jpg", "jpg"),
            ("EPS vector", ".eps", "eps"),
            ("Excel (.xlsx) — Date filtrate + Grafic", ".xlsx", "xlsx"),
            ("HTML (.html) — Grafic + Tabel date filtrate", ".html", "html"),
            ("Word (.docx) — Grafic + Tabel date filtrate", ".docx", "docx"),
            ("PDF Raport (.pdf) — Grafic + Tabel date filtrate", ".pdf", "pdf_rep"),
        ]
        fmt_labels = [x[0] for x in EXPORT_FORMATS]
        fmt_cb = ttk.Combobox(fr1, values=fmt_labels, state="readonly", width=40)
        fmt_cb.current(0)
        ttk.Label(fr1, text="Format export:").pack(side="left", padx=(0, 4))
        fmt_cb.pack(side="left")

        def refresh_preview():
            try:
                fdf, notes = apply_export_filters(
                    self.df,
                    date_col=None if d_col.get() == "(none)" else d_col.get(),
                    date_from=d_from.get(),
                    date_to=d_to.get(),
                    cat_col=None if c_col.get() == "(none)" else c_col.get(),
                    cat_val=c_val.get(),
                    num_col=None if n_col.get() == "(none)" else n_col.get(),
                    num_min=n_min.get(),
                    num_max=n_max.get(),
                    query_expr=q_var.get(),
                )
                if fdf.empty:
                    raise ValueError("Niciun rând nu corespunde filtrelor.")
                t = self._draw_chart_on_figure(
                    pfig, fdf, self.chart_type.get(), self.col_x.get(), self.col_y.get(),
                    title_override=title_var.get(),
                )
                pcanvas.draw()
                state["df"] = fdf
                state["notes"] = notes
                state["title"] = t
                flt_desc = f" | Filtre: {', '.join(notes)}" if notes else ""
                status_lbl.config(text=f"Rânduri afișate: {len(fdf):,} / {len(self.df):,}{flt_desc}")
            except Exception as e:
                messagebox.showerror("Previzualizare filtru", str(e), parent=win)

        def reset_filters():
            d_from.set("")
            d_to.set("")
            c_val.set("(all)")
            n_min.set("")
            n_max.set("")
            q_var.set("")
            title_var.set("")
            refresh_preview()

        ttk.Button(r2, text="Aplică filtru", command=refresh_preview).pack(side="left", padx=(8, 3))
        ttk.Button(r2, text="Resetează", command=reset_filters).pack(side="left")
        status_lbl.pack(anchor="w", pady=(3, 0))

        def do_export():
            refresh_preview()
            idx = fmt_cb.current()
            label, ext, mode = EXPORT_FORMATS[idx]
            stem = sanitize_filename(state["title"] or "chart")
            path = filedialog.asksaveasfilename(
                parent=win,
                defaultextension=ext,
                initialfile=f"{stem}{ext}",
                filetypes=[(label, f"*{ext}")],
            )
            if not path:
                return
            try:
                fdf = state["df"]
                notes = state["notes"]
                chart_title = state["title"]
                if mode in ("png", "svg", "pdf_vec", "jpg", "eps"):
                    save_figure(pfig, path, dpi=300)
                elif mode == "xlsx":
                    # Exportăm Excel cu datele filtrate + grafic (încercăm nativ openpyxl cu grafic + date)
                    kind = self.chart_type.get()
                    x_c = self.col_x.get()
                    y_c = self.col_y.get() if kind == "Scatter" else x_c
                    if kind == "Bar (top values)":
                        vc = fdf[x_c].value_counts().head(20).reset_index()
                        vc.columns = [x_c, "Count"]
                        export_filtered_excel_with_chart(
                            vc, path, x_col=x_c, y_col="Count", chart_kind="Bar",
                            trend_choice="Fără trend", filter_notes=notes, report_title=chart_title,
                        )
                    elif pd.api.types.is_numeric_dtype(fdf[y_c]) and x_c != y_c:
                        export_filtered_excel_with_chart(
                            fdf, path, x_col=x_c, y_col=y_c, chart_kind="Line",
                            trend_choice="Auto (cel mai bun R²)", filter_notes=notes, report_title=chart_title,
                        )
                    else:
                        # Fallback curat: workbook cu datele filtrate + imaginea graficului pe foaia Charts
                        png = figure_to_png_bytes(pfig, dpi=200)
                        b = ReportBundle(
                            title=chart_title,
                            subtitle=f"Filtre: {', '.join(notes) if notes else 'Fără filtre'} ({len(fdf):,} rânduri)",
                            generated_at=now_timestamp(),
                            filename=self.fname or "dataset",
                            charts=[ChartItem("CHART_1", chart_title, "Charts (Filtered)", png)],
                            raw_df=fdf,
                        )
                        export_excel_workbook(b, path)
                else:
                    png = figure_to_png_bytes(pfig, dpi=200)
                    b = ReportBundle(
                        title=chart_title,
                        subtitle=f"Filtre: {', '.join(notes) if notes else 'Fără filtre'} ({len(fdf):,} rânduri)",
                        generated_at=now_timestamp(),
                        filename=self.fname or "dataset",
                        metadata=[
                            ("Sursă", self.fname or "dataset"),
                            ("Rânduri filtrate", f"{len(fdf):,} din {len(self.df):,}"),
                            ("Filtre", ", ".join(notes) if notes else "Fără filtre"),
                        ],
                        charts=[ChartItem("CHART_1", chart_title, "Charts (Filtered)", png)],
                        tables=[df_to_table_item(fdf, "Date_Filtrate", "Date Filtrate (Top 50)", max_rows=50)],
                        raw_df=fdf,
                    )
                    if mode == "html":
                        export_html(b, path)
                    elif mode == "docx":
                        export_docx(b, path)
                    elif mode == "pdf_rep":
                        export_pdf(b, path)
                messagebox.showinfo("Export complet", f"Salvat cu succes:\n{path}", parent=win)
            except Exception as e:
                messagebox.showerror("Export eșuat", str(e), parent=win)

        def pin_filtered():
            refresh_preview()
            self.pin_chart(pfig, state["title"], "Charts (Filtered)")
            messagebox.showinfo("Pinned", f"Graficul '{state['title']}' a fost adăugat în coada de raport.", parent=win)

        fr2 = ttk.Frame(fmt_box)
        fr2.pack(fill="x", pady=(6, 0))
        ttk.Button(fr2, text="Exportă graficul...", command=do_export).pack(side="left", padx=(0, 6))
        ttk.Button(fr2, text="Pin grafic filtrat la Raport", command=pin_filtered).pack(side="left", padx=4)
        ttk.Button(fr2, text="Actualizează previzualizare", command=refresh_preview).pack(side="left", padx=4)
        ttk.Button(fr2, text="Închide", command=win.destroy).pack(side="right")

        refresh_preview()

    # ---------- export helpers (single tables, stats, insights, charts) ----------
    def _export_df_dialog(self, df, default_name="export", include_index=False, title="Exported Table"):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"{sanitize_filename(default_name)}.xlsx",
            filetypes=[
                ("Excel workbook", "*.xlsx"),
                ("CSV", "*.csv"),
                ("JSON", "*.json"),
                ("HTML table", "*.html"),
                ("Markdown table", "*.md"),
                ("TSV (tab-separated)", "*.tsv"),
                ("SQLite database", "*.db"),
            ],
        )
        if not path:
            return
        try:
            export_dataframe(df, path, include_index=include_index, title=title)
            messagebox.showinfo("Exported", f"Saved to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export failed", str(e))

    def export_data(self):
        if self.df is None:
            messagebox.showerror("Export", "Load a file first.")
            return
        stem = os.path.splitext(self.fname)[0] if self.fname else "data"
        self._export_df_dialog(self.df, default_name=f"{stem}_cleaned", title=f"Cleaned Data — {self.fname}")

    def export_stats(self):
        if self.df is None:
            messagebox.showerror("Statistics", "Load a file first.")
            return
        df = self.df
        info = pd.DataFrame({
            "dtype": df.dtypes.astype(str),
            "missing": df.isna().sum(),
            "missing %": (df.isna().mean() * 100).round(1),
            "unique": df.nunique(),
        })
        desc = df.describe(include="all").T
        stem = os.path.splitext(self.fname)[0] if self.fname else "data"
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"{sanitize_filename(stem)}_stats.xlsx",
            filetypes=[
                ("Excel workbook (2 sheets)", "*.xlsx"),
                ("HTML report", "*.html"),
                ("Markdown", "*.md"),
                ("Plain text", "*.txt"),
                ("CSV (column info)", "*.csv"),
            ],
        )
        if not path:
            return
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext == ".txt":
                with open(path, "w", encoding="utf-8") as fh:
                    fh.write(self.stats_txt.get("1.0", "end"))
            elif ext == ".csv":
                info.to_csv(path, index_label="column")
            else:
                b = ReportBundle(
                    title=f"Statistics Summary — {self.fname}",
                    subtitle=f"{df.shape[0]:,} rows x {df.shape[1]} columns | {df.duplicated().sum():,} duplicates",
                    generated_at=now_timestamp(),
                    filename=self.fname,
                    tables=[
                        df_to_table_item(info, "Columns", "Column Overview", include_index=True, max_rows=500),
                        df_to_table_item(desc, "Describe", "Summary Statistics", include_index=True, max_rows=500),
                    ],
                )
                if ext == ".xlsx":
                    export_excel_workbook(b, path)
                elif ext == ".html":
                    export_html(b, path)
                elif ext == ".md":
                    export_markdown(b, path)
            messagebox.showinfo("Exported", f"Saved statistics to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export failed", str(e))

    def export_insights(self):
        if self.df is None:
            messagebox.showerror("Insights", "Load a file first.")
            return
        txt = self.insights_txt.get("1.0", "end").strip()
        stem = os.path.splitext(self.fname)[0] if self.fname else "data"
        path = filedialog.asksaveasfilename(
            defaultextension=".md",
            initialfile=f"{sanitize_filename(stem)}_insights.md",
            filetypes=[("Markdown", "*.md"), ("HTML", "*.html"), ("Plain text", "*.txt")],
        )
        if not path:
            return
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext == ".txt":
                with open(path, "w", encoding="utf-8") as fh:
                    fh.write(txt + "\n")
            else:
                b = ReportBundle(
                    title=f"Automated Insights — {self.fname}",
                    subtitle=f"{self.df.shape[0]:,} rows x {self.df.shape[1]} columns",
                    generated_at=now_timestamp(),
                    filename=self.fname,
                    insights=[ln for ln in txt.splitlines() if ln.strip()],
                )
                if ext == ".html":
                    export_html(b, path)
                else:
                    export_markdown(b, path)
            messagebox.showinfo("Exported", f"Saved insights to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export failed", str(e))

    def save_chart(self, fig, default_name="chart"):
        if not fig.axes:
            messagebox.showinfo("Save chart", "There is no chart plotted on this tab yet.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".png",
            initialfile=f"{sanitize_filename(default_name)}.png",
            filetypes=[
                ("PNG image (300 DPI)", "*.png"),
                ("SVG vector", "*.svg"),
                ("PDF vector", "*.pdf"),
                ("JPEG image (300 DPI)", "*.jpg"),
                ("EPS vector", "*.eps"),
            ],
        )
        if not path:
            return
        try:
            save_figure(fig, path, dpi=300)
            messagebox.showinfo("Chart saved", f"Saved chart to:\n{path}")
        except Exception as e:
            messagebox.showerror("Save chart failed", str(e))

    def pin_chart(self, fig, title, source):
        if not fig.axes:
            messagebox.showinfo("Pin chart", "Plot or run the analysis on this tab first.")
            return
        try:
            png = figure_to_png_bytes(fig, dpi=200)
        except Exception as e:
            messagebox.showerror("Pin chart failed", str(e))
            return
        item = ChartItem(
            chart_id=f"PIN_{len(self.pinned_charts) + 1}",
            title=title,
            source=f"Pinned ({source})",
            png_bytes=png,
            caption=f"Captured from {source} tab.",
        )
        self.pinned_charts.append(item)
        self._refresh_chart_queue()
        self.rp_status.config(text=f"Pinned '{title}' ({len(self.pinned_charts)} pinned chart(s) in report queue).")

    # ---------- Export & Report tab ----------
    def _build_export_report(self):
        f = ttk.Frame(self.nb)
        self.export_tab = f
        self.nb.add(f, text="Export & Report")

        paned = ttk.PanedWindow(f, orient="horizontal")
        paned.pack(fill="both", expand=True, padx=6, pady=6)

        left = ttk.Frame(paned, width=410)
        right = ttk.Frame(paned)
        paned.add(left, weight=0)
        paned.add(right, weight=1)

        # --- Left pane: Report Settings ---
        cfg = ttk.LabelFrame(left, text="Report Settings", padding=8)
        cfg.pack(fill="x", pady=(0, 6))
        ttk.Label(cfg, text="Report title").grid(row=0, column=0, sticky="w", pady=2)
        self.rp_title = tk.StringVar(value="Data Analysis Report")
        ttk.Entry(cfg, textvariable=self.rp_title, width=36).grid(row=0, column=1, sticky="ew", padx=(6, 0), pady=2)

        ttk.Label(cfg, text="AI report style").grid(row=1, column=0, sticky="w", pady=2)
        self.rp_style = ttk.Combobox(cfg, values=list(REPORT_STYLES.keys()), state="readonly", width=33)
        self.rp_style.current(0)
        self.rp_style.grid(row=1, column=1, sticky="ew", padx=(6, 0), pady=2)

        ttk.Label(cfg, text="Extra focus").grid(row=2, column=0, sticky="w", pady=2)
        self.rp_focus = tk.StringVar(value="")
        ttk.Entry(cfg, textvariable=self.rp_focus, width=36).grid(row=2, column=1, sticky="ew", padx=(6, 0), pady=2)
        cfg.columnconfigure(1, weight=1)

        # Include checkboxes
        inc = ttk.LabelFrame(left, text="Include in Full Report", padding=8)
        inc.pack(fill="x", pady=(0, 6))
        self.rp_inc_ai = tk.BooleanVar(value=True)
        self.rp_inc_stats = tk.BooleanVar(value=True)
        self.rp_inc_insights = tk.BooleanVar(value=True)
        self.rp_inc_tabs = tk.BooleanVar(value=True)
        self.rp_inc_auto_charts = tk.BooleanVar(value=True)
        for text, var in (
            ("AI-written narrative (uses Ollama/LLM settings from Ask AI tab)", self.rp_inc_ai),
            ("Dataset summary & statistics tables", self.rp_inc_stats),
            ("Automated data-quality & statistical insights", self.rp_inc_insights),
            ("Active tab analyses & charts (Time Series, Forecast, Pivot, SQL...)", self.rp_inc_tabs),
            ("Auto-generate overview charts (trend, distribution, categories, heatmap)", self.rp_inc_auto_charts),
        ):
            ttk.Checkbutton(inc, text=text, variable=var, command=self._refresh_chart_queue).pack(anchor="w", pady=1)

        # Charts queue
        cq = ttk.LabelFrame(left, text="Charts Queued for Report & Export", padding=8)
        cq.pack(fill="both", expand=True, pady=(0, 6))
        self.rp_charts_lb = tk.Listbox(cq, height=7, exportselection=False)
        self.rp_charts_lb.pack(fill="both", expand=True)
        cqb1 = ttk.Frame(cq)
        cqb1.pack(fill="x", pady=(4, 2))
        ttk.Button(cqb1, text="Refresh", command=self._refresh_chart_queue).pack(side="left", padx=(0, 4))
        ttk.Button(cqb1, text="Remove pinned", command=self._remove_selected_pin).pack(side="left", padx=2)
        ttk.Button(cqb1, text="Clear pinned", command=self._clear_pins).pack(side="left", padx=2)
        cqb2 = ttk.Frame(cq)
        cqb2.pack(fill="x", pady=(2, 0))
        ttk.Button(cqb2, text="Export all charts (Folder)...", command=self.export_all_charts_folder).pack(side="left", padx=(0, 4))
        ttk.Button(cqb2, text="Export all charts (PDF)...", command=self.export_all_charts_pdf).pack(side="left")

        # Quick Data & Bundle exports
        qd = ttk.LabelFrame(left, text="Data & Multi-Table Exports", padding=8)
        qd.pack(fill="x")
        qdr1 = ttk.Frame(qd)
        qdr1.pack(fill="x", pady=2)
        ttk.Button(qdr1, text="Cleaned Data...", command=self.export_data).pack(side="left", padx=(0, 4))
        ttk.Button(qdr1, text="Full Excel (.xlsx)", command=lambda: self.export_full_report("xlsx")).pack(side="left", padx=2)
        qdr2 = ttk.Frame(qd)
        qdr2.pack(fill="x", pady=2)
        ttk.Button(qdr2, text="SQLite DB (.db)", command=lambda: self.export_full_report("db")).pack(side="left", padx=(0, 4))
        ttk.Button(qdr2, text="JSON Bundle (.json)", command=lambda: self.export_full_report("json")).pack(side="left", padx=2)

        # --- Right pane: AI Report Writer & Document Export ---
        top_r = ttk.Frame(right)
        top_r.pack(fill="x", pady=(0, 4))
        ttk.Button(top_r, text="1. Draft Report with AI (Ollama)", command=self.draft_ai_report).pack(side="left", padx=(0, 6))
        ttk.Button(top_r, text="Generate AI Report & Export PDF...", command=self.generate_ai_and_export_pdf).pack(side="left", padx=2)
        ttk.Button(top_r, text="Clear draft", command=lambda: self.rp_txt.delete("1.0", "end")).pack(side="right")

        self.rp_status = ttk.Label(
            right,
            text="Tip: Draft with Ollama first to preview/edit the report, or click 'Generate AI Report & Export PDF...' for one-click.",
        )
        self.rp_status.pack(anchor="w", pady=(0, 4))

        ed_frame = ttk.LabelFrame(right, text="Report Narrative Draft (Markdown — [[CHART_1]], [[CHART_2]] embed graphs inline)", padding=4)
        ed_frame.pack(fill="both", expand=True)
        self.rp_txt = tk.Text(ed_frame, wrap="word", font=("Consolas", 10))
        ry = ttk.Scrollbar(ed_frame, orient="vertical", command=self.rp_txt.yview)
        self.rp_txt.configure(yscrollcommand=ry.set)
        ry.pack(side="right", fill="y")
        self.rp_txt.pack(fill="both", expand=True)

        exp_bar = ttk.LabelFrame(right, text="2. Export Full Report (Narrative + Embedded Graphs + Tables)", padding=6)
        exp_bar.pack(fill="x", pady=(6, 0))
        for label, fmt in (
            ("PDF (.pdf)", "pdf"),
            ("Word (.docx)", "docx"),
            ("HTML (.html)", "html"),
            ("Markdown (.md)", "md"),
            ("Excel (.xlsx)", "xlsx"),
            ("PowerPoint (.pptx)", "pptx"),
        ):
            ttk.Button(exp_bar, text=label, command=lambda m=fmt: self.export_full_report(m)).pack(side="left", padx=3)

        self._refresh_chart_queue()

    def _active_tab_figures(self):
        """Return list of (fig, title, source) for tabs that currently have a plotted chart."""
        candidates = [
            (self.fig, self._last_chart_title or "Custom Chart", "Charts"),
            (self.ts_fig, self._ts_title(), "Time Series"),
            (self.fc_fig, self._fc_title(), "Forecast"),
            (self.pv_fig, self._last_pivot_meta or "Pivot Chart", "Pivot"),
            (self.sq_fig, "SQL Query Chart", "SQL"),
            (self.ar_fig, "Association Rules (Top Lift)", "Associations"),
            (self.wi_fig, self._last_whatif["title"] if self._last_whatif else "Price Elasticity", "What-if"),
        ]
        return [(fig, title, src) for fig, title, src in candidates if fig.axes]

    def _refresh_chart_queue(self):
        if not hasattr(self, "rp_charts_lb"):
            return
        self.rp_charts_lb.delete(0, "end")
        idx = 1
        for ch in self.pinned_charts:
            self.rp_charts_lb.insert("end", f"[CHART_{idx}] [Pinned] {ch.title}")
            idx += 1
        if self.rp_inc_tabs.get():
            for _, title, src in self._active_tab_figures():
                self.rp_charts_lb.insert("end", f"[CHART_{idx}] [{src}] {title}")
                idx += 1
        if self.rp_inc_auto_charts.get() and self.df is not None:
            self.rp_charts_lb.insert("end", "+ Auto-generated overview charts (trend, histogram, categories, heatmap)")
        if self.rp_charts_lb.size() == 0:
            self.rp_charts_lb.insert("end", "(No charts queued — plot a chart or enable auto-overview charts)")

    def _remove_selected_pin(self):
        sel = self.rp_charts_lb.curselection()
        if not sel:
            return
        idx = sel[0]
        if idx < len(self.pinned_charts):
            self.pinned_charts.pop(idx)
            self._refresh_chart_queue()
        else:
            messagebox.showinfo("Charts queue", "Only pinned charts can be removed individually. Uncheck 'Active tab analyses' to omit tab charts.")

    def _clear_pins(self):
        self.pinned_charts.clear()
        self._refresh_chart_queue()

    def _collect_charts(self, include_auto=None) -> list[ChartItem]:
        """Snapshot all queued charts on the main thread (Tkinter-safe) and assign sequential CHART_N IDs."""
        charts: list[ChartItem] = []
        existing_sources: set[str] = set()

        for ch in self.pinned_charts:
            charts.append(ChartItem(chart_id="", title=ch.title, source=ch.source,
                                    png_bytes=ch.png_bytes, caption=ch.caption))

        if self.rp_inc_tabs.get():
            for fig, title, src in self._active_tab_figures():
                try:
                    png = figure_to_png_bytes(fig, dpi=200)
                    charts.append(ChartItem(chart_id="", title=title, source=src,
                                            png_bytes=png, caption=f"Generated from {src} tab."))
                    existing_sources.add(src)
                except Exception:
                    pass

        use_auto = self.rp_inc_auto_charts.get() if include_auto is None else include_auto
        if use_auto and self.df is not None:
            roles = {k: self.role(k) for k in self.role_vars}
            roles = {k: v for k, v in roles.items() if v is not None}
            charts.extend(generate_auto_charts(self.filtered_df(), roles, existing_sources, dpi=180))

        for i, ch in enumerate(charts, 1):
            ch.chart_id = f"CHART_{i}"
        return charts

    def _build_report_bundle(self, narrative_override=None, charts_override=None) -> ReportBundle:
        df = self.df
        roles = {k: v.get() for k, v in self.role_vars.items() if v.get() != "(none)"}
        gone_r = len(self.orig) - len(df) if self.orig is not None else 0
        gone_c = self.orig.shape[1] - df.shape[1] if self.orig is not None else 0
        meta = [
            ("Source File", self.fname or "(untitled)"),
            ("Dataset Shape", f"{df.shape[0]:,} rows x {df.shape[1]} columns"),
            ("Excluded", f"{gone_r:,} rows, {gone_c} columns"),
            ("Duplicates", f"{int(df.duplicated().sum()):,} rows"),
        ]
        if self.filter_var.get() != "(all)":
            meta.append(("Active Category Filter", f"{self.role_vars['category'].get()} = {self.filter_var.get()}"))
        if roles:
            meta.append(("Mapped Roles", ", ".join(f"{k}={v}" for k, v in roles.items())))

        insights = []
        if self.rp_inc_insights.get():
            raw_ins = self.insights_txt.get("1.0", "end").strip()
            insights = [ln.strip() for ln in raw_ins.splitlines() if ln.strip()]

        tables = []
        sections = []
        if self.rp_inc_stats.get():
            info = pd.DataFrame({
                "dtype": df.dtypes.astype(str),
                "missing": df.isna().sum(),
                "missing %": (df.isna().mean() * 100).round(1),
                "unique": df.nunique(),
            })
            tables.append(df_to_table_item(info, "Column_Info", "Column Overview", include_index=True, max_rows=60))
            num = df.select_dtypes("number")
            if not num.empty:
                desc = num.describe().T.round(2)
                tables.append(df_to_table_item(desc, "Numeric_Stats", "Numeric Summary Statistics",
                                               include_index=True, max_rows=60))

        if self.rp_inc_tabs.get():
            if self._last_ts is not None:
                tables.append(df_to_table_item(self._last_ts["df"], "Time_Series", self._last_ts["title"], max_rows=40))
                sections.append(("Time Series Details", self._last_ts["text"]))
            if self._last_fc is not None:
                tables.append(df_to_table_item(self._last_fc["df"], "Forecast", self._last_fc["title"],
                                               max_rows=40, note=self._last_fc["note"]))
            if self._last_pivot is not None:
                tables.append(df_to_table_item(self._last_pivot, "Pivot", self._last_pivot_meta or "Pivot Table",
                                               include_index=True, max_rows=40))
            if self._last_sql is not None and not self._last_sql["df"].empty:
                tables.append(df_to_table_item(self._last_sql["df"], "SQL_Result", "SQL Query Result",
                                               max_rows=40, note=f"SQL: {self._last_sql['sql']}"))
            if self._last_rules is not None and not self._last_rules["df"].empty:
                tables.append(df_to_table_item(self._last_rules["df"], "Associations", "Top Association Rules", max_rows=30))
            if self._last_whatif is not None:
                if not self._last_whatif["df"].empty:
                    tables.append(df_to_table_item(self._last_whatif["df"], "What_If", self._last_whatif["title"], max_rows=20))
                sections.append(("Price Elasticity & What-if Details", self._last_whatif["text"]))

        charts = charts_override if charts_override is not None else self._collect_charts()
        if narrative_override is not None:
            narrative = narrative_override
        elif self.rp_inc_ai.get():
            narrative = self.rp_txt.get("1.0", "end").strip()
        else:
            narrative = ""

        title = self.rp_title.get().strip() or f"Data Analysis Report — {self.fname}"
        subtitle = f"File: {self.fname}  ({df.shape[0]:,} rows x {df.shape[1]} cols)"
        return ReportBundle(
            title=title,
            subtitle=subtitle,
            generated_at=now_timestamp(),
            filename=self.fname or "dataset",
            metadata=meta,
            ai_narrative=narrative,
            insights=insights,
            sections=sections,
            tables=tables,
            charts=charts,
            raw_df=df.copy(),
        )

    def draft_ai_report(self, then_export_fmt=None, then_export_path=None):
        if self.df is None:
            messagebox.showerror("AI Report", "Load a file first.")
            return
        if self.report_busy:
            messagebox.showinfo("AI Report", "A report is already being generated — please wait.")
            return

        # Snapshot charts & context on the main thread (Tkinter-safe)
        charts = self._collect_charts()
        bundle = self._build_report_bundle(narrative_override="", charts_override=charts)
        context_text = self.build_context(limit=44000)
        system, user = build_report_prompts(
            context_text,
            charts,
            style=self.rp_style.get(),
            custom_focus=self.rp_focus.get(),
        )
        cfg = (self.ai_api.get(), self.ai_url.get(), self.ai_model.get(), self.ai_key.get())

        self.report_busy = True
        action_note = f" and exporting {then_export_fmt.upper()}" if then_export_fmt else ""
        self.rp_status.config(
            text=f"Ollama ({cfg[2]}) is writing the report{action_note}... (~{len(user) // 3:,} tokens, {len(charts)} chart(s))"
        )
        threading.Thread(
            target=self._report_worker,
            args=(cfg, system, user, bundle, then_export_fmt, then_export_path),
            daemon=True,
        ).start()
        self.after(120, self._report_poll)

    def _report_worker(self, cfg, system, user, bundle, export_fmt, export_path):
        try:
            text = call_llm(*cfg, system, user, timeout=300)
        except Exception as e:
            self.report_results.put(("error", f"LLM error: {e}", None, None))
            return

        # Strip accidental outer ```markdown ... ``` fence if model added one
        cleaned = text.strip()
        if cleaned.startswith("```"):
            cleaned = re.sub(r"^```(?:markdown|md)?\s*\n?", "", cleaned)
            cleaned = re.sub(r"\n?```\s*$", "", cleaned).strip()

        export_note = None
        if export_fmt and export_path:
            bundle.ai_narrative = cleaned
            try:
                export_note = self._dispatch_export(bundle, export_fmt, export_path)
            except Exception as e:
                self.report_results.put(("export_error", cleaned, f"Report drafted, but export failed: {e}", None))
                return
        self.report_results.put(("ok", cleaned, export_path, export_note))

    def _report_poll(self):
        try:
            status, payload, path_or_err, note = self.report_results.get_nowait()
        except queue.Empty:
            if self.report_busy:
                self.after(120, self._report_poll)
            return

        self.report_busy = False
        if status == "error":
            self.rp_status.config(text="Report generation failed.")
            messagebox.showerror("AI Report", payload)
            return

        self.rp_txt.delete("1.0", "end")
        self.rp_txt.insert("1.0", payload)
        if status == "export_error":
            self.rp_status.config(text="Draft ready, but export failed.")
            messagebox.showerror("Export failed", path_or_err)
            return

        if path_or_err:
            msg = f"AI report exported to:\n{path_or_err}"
            if note:
                msg += f"\n\n{note}"
            self.rp_status.config(text=f"Done! Exported to {os.path.basename(path_or_err)}")
            messagebox.showinfo("Report exported", msg)
        else:
            self.rp_status.config(text="AI draft ready! Review/edit below, then export as PDF, Word, HTML, Excel, Markdown or PPTX.")

    def generate_ai_and_export_pdf(self):
        if self.df is None:
            messagebox.showerror("Report", "Load a file first.")
            return
        stem = sanitize_filename(self.rp_title.get().strip() or os.path.splitext(self.fname)[0] or "report")
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            initialfile=f"{stem}.pdf",
            filetypes=[("PDF report", "*.pdf")],
        )
        if not path:
            return
        self.nb.select(self.export_tab)
        self.draft_ai_report(then_export_fmt="pdf", then_export_path=path)

    def _dispatch_export(self, bundle: ReportBundle, fmt: str, path: str) -> str:
        if fmt == "pdf":
            engine = export_pdf(bundle, path)
            if engine == "matplotlib":
                return "Note: Saved with built-in Matplotlib PDF engine. Install 'reportlab' (pip install reportlab) for richer tables & formatting."
            return ""
        if fmt == "docx":
            export_docx(bundle, path)
        elif fmt == "html":
            export_html(bundle, path)
        elif fmt == "md":
            export_markdown(bundle, path)
        elif fmt == "xlsx":
            export_excel_workbook(bundle, path)
        elif fmt == "pptx":
            export_pptx(bundle, path)
        elif fmt == "json":
            export_json_bundle(bundle, path)
        elif fmt == "db":
            export_sqlite_bundle(bundle, path)
        else:
            raise ValueError(f"Unknown format: {fmt}")
        return ""

    def export_full_report(self, fmt: str):
        if self.df is None:
            messagebox.showerror("Export", "Load a file first.")
            return
        ft_map = {
            "pdf": ("PDF report", "*.pdf"),
            "docx": ("Word document", "*.docx"),
            "html": ("HTML report (self-contained)", "*.html"),
            "md": ("Markdown report", "*.md"),
            "xlsx": ("Excel workbook", "*.xlsx"),
            "pptx": ("PowerPoint presentation", "*.pptx"),
            "json": ("JSON bundle", "*.json"),
            "db": ("SQLite database", "*.db"),
        }
        label, pattern = ft_map[fmt]
        stem = sanitize_filename(self.rp_title.get().strip() or os.path.splitext(self.fname)[0] or "report")

        # If exporting a narrative document format with AI checked but no draft yet, offer one-click AI drafting
        if fmt in ("pdf", "docx", "html", "md", "pptx") and self.rp_inc_ai.get() and not self.rp_txt.get("1.0", "end").strip():
            ans = messagebox.askyesnocancel(
                "AI Narrative Draft",
                "No AI report has been drafted yet.\n\n"
                "Yes = Ask Ollama to write the full report now, then export\n"
                "No = Export immediately without AI narrative (tables, insights & charts only)\n"
                "Cancel = Go back",
            )
            if ans is None:
                return
            if ans:
                path = filedialog.asksaveasfilename(defaultextension=f".{fmt}", initialfile=f"{stem}.{fmt}",
                                                    filetypes=[(label, pattern)])
                if not path:
                    return
                self.nb.select(self.export_tab)
                self.draft_ai_report(then_export_fmt=fmt, then_export_path=path)
                return

        path = filedialog.asksaveasfilename(
            defaultextension=f".{fmt}",
            initialfile=f"{stem}.{fmt}",
            filetypes=[(label, pattern)],
        )
        if not path:
            return

        try:
            bundle = self._build_report_bundle()
            note = self._dispatch_export(bundle, fmt, path)
            msg = f"Exported successfully to:\n{path}"
            if note:
                msg += f"\n\n{note}"
            self.rp_status.config(text=f"Exported {fmt.upper()} to {os.path.basename(path)} ({len(bundle.charts)} chart(s)).")
            messagebox.showinfo("Export complete", msg)
        except Exception as e:
            messagebox.showerror("Export failed", str(e))

    def export_all_charts_folder(self):
        if self.df is None:
            messagebox.showerror("Export charts", "Load a file first.")
            return
        charts = self._collect_charts()
        if not charts:
            messagebox.showinfo("Export charts", "No charts available. Plot a chart or enable auto-overview charts.")
            return
        folder = filedialog.askdirectory(title="Select folder to save all charts (PNG)")
        if not folder:
            return
        try:
            written = export_charts_to_folder(charts, folder, fmt="png")
            messagebox.showinfo("Charts exported", f"Saved {len(written)} chart(s) to:\n{folder}")
        except Exception as e:
            messagebox.showerror("Export charts failed", str(e))

    def export_all_charts_pdf(self):
        if self.df is None:
            messagebox.showerror("Export charts", "Load a file first.")
            return
        charts = self._collect_charts()
        if not charts:
            messagebox.showinfo("Export charts", "No charts available. Plot a chart or enable auto-overview charts.")
            return
        stem = sanitize_filename(os.path.splitext(self.fname)[0] if self.fname else "charts")
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            initialfile=f"{stem}_charts.pdf",
            filetypes=[("PDF document", "*.pdf")],
        )
        if not path:
            return
        try:
            export_charts_to_pdf(charts, path, report_title=self.rp_title.get().strip() or "Charts Export")
            messagebox.showinfo("Charts exported", f"Saved {len(charts)} chart(s) into:\n{path}")
        except Exception as e:
            messagebox.showerror("Export charts failed", str(e))

    # ---------- Exporturi Filtrate: Excel (Date + Grafic + Trend + Formatare) & Date pe Hartă ----------
    def _build_filtered_exports(self):
        # [BOILERPLATE] Construire tab Tkinter pentru exporturi filtrate (Lab 4.1 Excel & Lab 4.3 Hartă)
        f = ttk.Frame(self.nb)
        self.filtered_tab = f
        self.nb.add(f, text="Filtered Exports & Map")

        # 1. Bara de filtre globale aplicate atât pe Excel cât și pe Hartă
        flt = ttk.LabelFrame(f, text="1. Filtre Export (aplicate pe Excel și Hartă)", padding=6)
        flt.pack(fill="x", padx=6, pady=(6, 4))

        r1 = ttk.Frame(flt)
        r1.pack(fill="x", pady=2)
        self.fx_date_col = ttk.Combobox(r1, state="readonly", width=16)
        self.fx_date_col.set("(none)")
        self.fx_date_from = tk.StringVar()
        self.fx_date_to = tk.StringVar()
        self.fx_cat_col = ttk.Combobox(r1, state="readonly", width=16)
        self.fx_cat_col.set("(none)")
        self.fx_cat_val = ttk.Combobox(r1, width=18, postcommand=self._fx_fill_cat_vals)
        self.fx_cat_val.set("(all)")
        for lbl, w in (
            ("Coloană dată:", self.fx_date_col),
            ("De la (YYYY-MM-DD):", ttk.Entry(r1, textvariable=self.fx_date_from, width=12)),
            ("Până la:", ttk.Entry(r1, textvariable=self.fx_date_to, width=12)),
            ("Filtru coloană:", self.fx_cat_col),
            ("=", self.fx_cat_val),
        ):
            ttk.Label(r1, text=lbl).pack(side="left", padx=(6, 2))
            w.pack(side="left")

        r2 = ttk.Frame(flt)
        r2.pack(fill="x", pady=2)
        self.fx_num_col = ttk.Combobox(r2, state="readonly", width=16)
        self.fx_num_col.set("(none)")
        self.fx_num_min = tk.StringVar()
        self.fx_num_max = tk.StringVar()
        self.fx_query = tk.StringVar()
        for lbl, w in (
            ("Coloană numerică:", self.fx_num_col),
            ("Min:", ttk.Entry(r2, textvariable=self.fx_num_min, width=10)),
            ("Max:", ttk.Entry(r2, textvariable=self.fx_num_max, width=10)),
            ("Query opțional:", ttk.Entry(r2, textvariable=self.fx_query, width=26)),
        ):
            ttk.Label(r2, text=lbl).pack(side="left", padx=(6, 2))
            w.pack(side="left")
        ttk.Button(r2, text="Previzualizează filtru", command=self._fx_preview_filter).pack(side="left", padx=(10, 4))
        ttk.Button(r2, text="Resetează", command=self._fx_reset_filters).pack(side="left", padx=2)
        self.fx_flt_status = ttk.Label(r2, text="")
        self.fx_flt_status.pack(side="left", padx=8)

        # 2. Două panouri alăturate: stânga Excel Analitic (Lab 4.1), dreapta Date pe Hartă (Lab 4.3)
        paned = ttk.PanedWindow(f, orient="horizontal")
        paned.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        # --- Panou Stânga: Excel cu Date + Formule + Formatare Condiționată + Grafic + Trend ---
        xl = ttk.LabelFrame(paned, text="2A. Export Excel (Date + Grafic Nativ + Trend R² + Formatare Condiționată)", padding=8)
        paned.add(xl, weight=1)

        xg = ttk.Frame(xl)
        xg.pack(fill="x")
        self.fx_xl_x = ttk.Combobox(xg, state="readonly", width=22)
        self.fx_xl_y = ttk.Combobox(xg, state="readonly", width=22)
        self.fx_xl_agg = ttk.Combobox(
            xg, values=["Fără agregare", "Sumă pe X", "Medie pe X", "Număr (Count) pe X"], state="readonly", width=20
        )
        self.fx_xl_agg.current(0)
        self.fx_xl_chart = ttk.Combobox(xg, values=["Line", "Bar"], state="readonly", width=10)
        self.fx_xl_chart.current(0)
        self.fx_xl_trend = ttk.Combobox(xg, values=TREND_CHOICES, state="readonly", width=22)
        self.fx_xl_trend.current(0)
        self.fx_xl_fwd = ttk.Spinbox(xg, from_=0, to=24, width=6)
        self.fx_xl_fwd.set(3)

        rows_xl = [
            ("Axă X (etichete/timp):", self.fx_xl_x, "Tip grafic:", self.fx_xl_chart),
            ("Valoare Y (principală):", self.fx_xl_y, "Agregare:", self.fx_xl_agg),
            ("Linie de trend:", self.fx_xl_trend, "Forward (perioade):", self.fx_xl_fwd),
        ]
        for r_i, (l1, w1, l2, w2) in enumerate(rows_xl):
            ttk.Label(xg, text=l1).grid(row=r_i, column=0, sticky="w", pady=3, padx=(0, 4))
            w1.grid(row=r_i, column=1, sticky="w", pady=3, padx=(0, 12))
            ttk.Label(xg, text=l2).grid(row=r_i, column=2, sticky="w", pady=3, padx=(0, 4))
            w2.grid(row=r_i, column=3, sticky="w", pady=3)

        # Parametri formatare condiționată (Tema Lab 4.1 Fig. 15A-15B)
        cf = ttk.Frame(xl)
        cf.pack(fill="x", pady=(6, 4))
        self.fx_cf_color = tk.BooleanVar(value=True)
        self.fx_cf_bar = tk.BooleanVar(value=True)
        self.fx_cf_icon = tk.BooleanVar(value=True)
        self.fx_cf_p1 = tk.StringVar(value="33")
        self.fx_cf_p2 = tk.StringVar(value="67")
        ttk.Checkbutton(cf, text="Color Scale", variable=self.fx_cf_color).pack(side="left", padx=(0, 6))
        ttk.Checkbutton(cf, text="Data Bar", variable=self.fx_cf_bar).pack(side="left", padx=4)
        ttk.Checkbutton(cf, text="Icon Set (3 simboluri)", variable=self.fx_cf_icon).pack(side="left", padx=4)
        ttk.Label(cf, text="Prag 1 %:").pack(side="left", padx=(8, 2))
        ttk.Entry(cf, textvariable=self.fx_cf_p1, width=4).pack(side="left")
        ttk.Label(cf, text="Prag 2 %:").pack(side="left", padx=(6, 2))
        ttk.Entry(cf, textvariable=self.fx_cf_p2, width=4).pack(side="left")

        xb = ttk.Frame(xl)
        xb.pack(fill="x", pady=4)
        ttk.Button(xb, text="Sugerează cel mai bun R²", command=self._fx_suggest_best_r2).pack(side="left", padx=(0, 6))
        ttk.Button(xb, text="Exportă Excel (Date + Grafic)...", command=self._fx_export_excel).pack(side="left", padx=4)
        ttk.Button(xb, text="Deschide ultimul .xlsx", command=self._fx_open_last_excel).pack(side="left", padx=4)

        self.fx_xl_out = tk.Text(xl, height=11, wrap="word", font=("Consolas", 10))
        self.fx_xl_out.pack(fill="both", expand=True, pady=(4, 0))

        # --- Panou Dreapta: Date pe Hartă / Cartodiagrame (Hartă + Grafic + Tabel Date) ---
        mp = ttk.LabelFrame(paned, text="2B. Date pe Hartă / Cartodiagrame (Hartă Plotly + Grafic + Date)", padding=8)
        paned.add(mp, weight=1)

        mg = ttk.Frame(mp)
        mg.pack(fill="x")
        self.fx_mp_city = ttk.Combobox(mg, state="readonly", width=20)
        self.fx_mp_county = ttk.Combobox(mg, state="readonly", width=20)
        self.fx_mp_label = ttk.Combobox(mg, state="readonly", width=20)
        self.fx_mp_val = ttk.Combobox(mg, state="readonly", width=20)
        self.fx_mp_agg = ttk.Combobox(
            mg,
            values=["Fără agregare (puncte)", "Medie pe regiune (Average)", "Sumă pe regiune", "Număr înregistrări (Count)"],
            state="readonly",
            width=24,
        )
        self.fx_mp_agg.current(0)
        self.fx_mp_country = tk.StringVar(value="Romania")

        rows_mp = [
            ("Oraș / Localitate:", self.fx_mp_city, "Județ / Regiune:", self.fx_mp_county),
            ("Etichetă (Firmă):", self.fx_mp_label, "Indicator (Size/Color):", self.fx_mp_val),
            ("Agregare hartă:", self.fx_mp_agg, "Țară implicită:", ttk.Entry(mg, textvariable=self.fx_mp_country, width=16)),
        ]
        for r_i, (l1, w1, l2, w2) in enumerate(rows_mp):
            ttk.Label(mg, text=l1).grid(row=r_i, column=0, sticky="w", pady=3, padx=(0, 4))
            w1.grid(row=r_i, column=1, sticky="w", pady=3, padx=(0, 10))
            ttk.Label(mg, text=l2).grid(row=r_i, column=2, sticky="w", pady=3, padx=(0, 4))
            w2.grid(row=r_i, column=3, sticky="w", pady=3)

        # Rută și distanță între 2 localități (Lab 4.3 Ex. 3)
        rt = ttk.Frame(mp)
        rt.pack(fill="x", pady=(6, 4))
        self.fx_mp_start = ttk.Combobox(rt, width=16, postcommand=self._fx_fill_route_places)
        self.fx_mp_stop = ttk.Combobox(rt, width=16, postcommand=self._fx_fill_route_places)
        self.fx_mp_start.set("(none)")
        self.fx_mp_stop.set("(none)")
        ttk.Label(rt, text="Rută (opțional) Start:").pack(side="left", padx=(0, 3))
        self.fx_mp_start.pack(side="left")
        ttk.Label(rt, text="Stop:").pack(side="left", padx=(6, 3))
        self.fx_mp_stop.pack(side="left")
        ttk.Button(rt, text="Calculează km", command=self._fx_calc_distance).pack(side="left", padx=6)

        mb = ttk.Frame(mp)
        mb.pack(fill="x", pady=4)
        self.fx_mp_open = tk.BooleanVar(value=True)
        ttk.Checkbutton(mb, text="Deschide în browser (server local)", variable=self.fx_mp_open).pack(side="left", padx=(0, 8))
        ttk.Button(mb, text="Previzualizează Hartă & Date...", command=self._fx_preview_map).pack(side="left", padx=(0, 6))
        ttk.Button(mb, text="Exportă Hartă (.html)...", command=self._fx_export_map).pack(side="left")

        self.fx_mp_out = tk.Text(mp, height=11, wrap="word", font=("Consolas", 10))
        self.fx_mp_out.pack(fill="both", expand=True, pady=(4, 0))

    def _sync_filtered_export_controls(self):
        """Populează automat dropdown-urile tabului Filtered Exports & Map când se încarcă un fișier."""
        if self.df is None or not hasattr(self, "fx_date_col"):
            return
        cols = [str(c) for c in self.df.columns]
        num_cols = [str(c) for c in self.df.select_dtypes("number").columns]
        opt_cols = ["(none)"] + cols
        opt_num = ["(none)"] + num_cols

        for box in (self.fx_date_col, self.fx_cat_col, self.fx_mp_city, self.fx_mp_county, self.fx_mp_label):
            box["values"] = opt_cols
        self.fx_num_col["values"] = opt_num
        self.fx_xl_x["values"] = cols
        self.fx_xl_y["values"] = num_cols or cols
        self.fx_mp_val["values"] = num_cols or cols

        # Auto-selectăm coloanele pe baza rolurilor și a heuristicii geografice
        d_role = self.role("date")
        v_role = self.role("value")
        c_role = self.role("category")
        self.fx_date_col.set(str(d_role) if d_role is not None else "(none)")
        self.fx_cat_col.set(str(c_role) if c_role is not None else "(none)")
        self.fx_cat_val.set("(all)")
        self.fx_num_col.set("(none)")
        self.fx_xl_x.set(str(d_role) if d_role is not None else (cols[0] if cols else ""))
        self.fx_xl_y.set(str(v_role) if v_role is not None else (num_cols[0] if num_cols else (cols[0] if cols else "")))

        geo = guess_geo_columns(self.df)
        self.fx_mp_city.set(geo.get("city", "(none)"))
        self.fx_mp_county.set(geo.get("county", "(none)"))
        self.fx_mp_label.set(geo.get("label", "(none)"))
        self.fx_mp_val.set(str(v_role) if v_role is not None else (num_cols[0] if num_cols else (cols[0] if cols else "")))
        self.fx_mp_start.set("(none)")
        self.fx_mp_stop.set("(none)")
        self.fx_flt_status.config(text=f"{len(self.df):,} / {len(self.df):,} rânduri")

    def _fx_fill_cat_vals(self):
        c = self.fx_cat_col.get()
        vals = ["(all)"]
        if self.df is not None and c != "(none)" and c in self.df.columns:
            vals += sorted(self.df[c].dropna().astype(str).unique())[:300]
        self.fx_cat_val["values"] = vals

    def _fx_fill_route_places(self):
        vals = ["(none)"]
        if self.df is not None:
            col = self.fx_mp_city.get() if self.fx_mp_city.get() != "(none)" else self.fx_mp_county.get()
            if col != "(none)" and col in self.df.columns:
                vals += sorted(self.df[col].dropna().astype(str).unique())[:300]
        self.fx_mp_start["values"] = vals
        self.fx_mp_stop["values"] = vals

    def _fx_reset_filters(self):
        self.fx_date_from.set("")
        self.fx_date_to.set("")
        self.fx_cat_val.set("(all)")
        self.fx_num_min.set("")
        self.fx_num_max.set("")
        self.fx_query.set("")
        self._fx_preview_filter()

    def _fx_get_filtered(self):
        if self.df is None:
            raise ValueError("Încarcă mai întâi un fișier de date.")
        return apply_export_filters(
            self.df,
            date_col=None if self.fx_date_col.get() == "(none)" else self.fx_date_col.get(),
            date_from=self.fx_date_from.get(),
            date_to=self.fx_date_to.get(),
            cat_col=None if self.fx_cat_col.get() == "(none)" else self.fx_cat_col.get(),
            cat_val=self.fx_cat_val.get(),
            num_col=None if self.fx_num_col.get() == "(none)" else self.fx_num_col.get(),
            num_min=self.fx_num_min.get(),
            num_max=self.fx_num_max.get(),
            query_expr=self.fx_query.get(),
        )

    def _fx_preview_filter(self):
        if self.df is None:
            return
        try:
            fdf, notes = self._fx_get_filtered()
        except Exception as e:
            messagebox.showerror("Filtru invalid", str(e))
            return
        note_str = f"  ({'; '.join(notes)})" if notes else ""
        self.fx_flt_status.config(text=f"{len(fdf):,} / {len(self.df):,} rânduri selectate{note_str}")

    def _fx_suggest_best_r2(self):
        """Calculează R² pentru toate cele 5 funcții de trend Excel și sugerează cel mai bun model (Lab 4.1)."""
        try:
            fdf, notes = self._fx_get_filtered()
            x_col, y_col = self.fx_xl_x.get(), self.fx_xl_y.get()
            agg = self.fx_xl_agg.get()
            fwd = int(self.fx_xl_fwd.get() or 0)
            work = pd.DataFrame({x_col: fdf[x_col], y_col: pd.to_numeric(fdf[y_col], errors="coerce")}).dropna()
            if agg != "Fără agregare":
                fn = {"Sumă pe X": "sum", "Medie pe X": "mean", "Număr (Count) pe X": "count"}.get(agg, "sum")
                work = work.groupby(x_col, as_index=False, sort=False)[y_col].agg(fn)
            res = evaluate_trendlines(work[y_col].values, forward=fwd)
        except Exception as e:
            messagebox.showerror("Sugestie Trend R²", str(e))
            return

        best = res[0]
        lines = [
            f"Cel mai bun trend recomandat: {best['label']}  (R² = {best['r2']:.4f})",
            f"Ecuație: {best['equation']}",
            f"Date analizate: {len(work)} puncte" + (f" | Filtre: {', '.join(notes)}" if notes else ""),
            "",
            f"{'Model Trend':<22}{'R²':>10}   Ecuație",
            "-" * 68,
        ]
        for tr in res:
            lines.append(f"{tr['label']:<22}{tr['r2']:>10.4f}   {tr['equation']}")
        if best["forecast"]:
            lines += ["", f"Predicții ({best['label']}) pentru următoarele {len(best['forecast'])} perioade:"]
            lines += [f"  +{i}: {v:,.2f}" for i, v in enumerate(best["forecast"], 1)]
        self.fx_xl_out.delete("1.0", "end")
        self.fx_xl_out.insert("1.0", "\n".join(lines))

    def _fx_export_excel(self):
        """Exportă datele filtrate într-un Excel cu grafic nativ, formule, trendline și formatare condiționată."""
        try:
            fdf, notes = self._fx_get_filtered()
            p1 = float(self.fx_cf_p1.get() or 33)
            p2 = float(self.fx_cf_p2.get() or 67)
            fwd = int(self.fx_xl_fwd.get() or 0)
        except Exception as e:
            messagebox.showerror("Export Excel", str(e))
            return

        stem = sanitize_filename(os.path.splitext(self.fname)[0] if self.fname else "raport")
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"{stem}_analitic_grafic.xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            # Exportăm pe grafic doar coloana Y selectată (evităm serii cu scale incomparabile;
            # toate celelalte coloane rămân intacte pe foaia Date_Filtrate_Brute)
            y_main = self.fx_xl_y.get()
            info = export_filtered_excel_with_chart(
                fdf,
                path,
                x_col=self.fx_xl_x.get(),
                y_col=y_main,
                extra_y_cols=[],
                agg=self.fx_xl_agg.get(),
                chart_kind=self.fx_xl_chart.get(),
                trend_choice=self.fx_xl_trend.get(),
                forward_periods=fwd,
                cf_color_scale=self.fx_cf_color.get(),
                cf_data_bar=self.fx_cf_bar.get(),
                cf_icon_set=self.fx_cf_icon.get(),
                icon_p1=p1,
                icon_p2=p2,
                filter_notes=notes,
                report_title=f"Raport Excel Analitic — {self.fname or 'Date'}",
            )
            self._last_filtered_xlsx = path
            msg_lines = [
                f"Salvat cu succes: {path}",
                f"Rânduri exportate în grafic: {info['rows_exported']}",
            ]
            if info["chosen_trend"]:
                tr = info["chosen_trend"]
                msg_lines.append(f"Trend aplicat pe grafic: {tr['label']} (R² = {tr['r2']:.4f})")
                msg_lines.append(f"Ecuație: {tr['equation']}")
            self.fx_xl_out.delete("1.0", "end")
            self.fx_xl_out.insert("1.0", "\n".join(msg_lines))
            messagebox.showinfo("Export Excel", "\n".join(msg_lines))
        except Exception as e:
            messagebox.showerror("Export Excel eșuat", str(e))

    def _fx_open_last_excel(self):
        if not self._last_filtered_xlsx or not os.path.exists(self._last_filtered_xlsx):
            messagebox.showinfo("Deschide Excel", "Exportă mai întâi un fișier .xlsx din panoul din stânga.")
            return
        try:
            open_file_native(self._last_filtered_xlsx)
        except Exception as e:
            messagebox.showerror("Deschide Excel", str(e))

    def _fx_calc_distance(self):
        """Calculează distanța (km) între 2 localități selectate (analog Lab 4.3 Ex. 3)."""
        try:
            fdf, _ = self._fx_get_filtered()
            start, stop = self.fx_mp_start.get(), self.fx_mp_stop.get()
            if start in ("", "(none)") or stop in ("", "(none)"):
                raise ValueError("Alege localitățile Start și Stop.")
            city_c = None if self.fx_mp_city.get() == "(none)" else self.fx_mp_city.get()
            county_c = None if self.fx_mp_county.get() == "(none)" else self.fx_mp_county.get()
            place_col = city_c or county_c
            sub = fdf[fdf[place_col].astype(str).isin([start, stop])]
            geo, miss = geocode_locations(sub, city_c, county_c, country=self.fx_mp_country.get())
            r1 = geo[geo[place_col].astype(str) == start]
            r2 = geo[geo[place_col].astype(str) == stop]
            if r1.empty or r2.empty:
                raise ValueError(f"Nu s-au putut geocoda ambele localități ({start}, {stop}).")
            km = haversine_km(float(r1["lat"].iloc[0]), float(r1["lon"].iloc[0]),
                              float(r2["lat"].iloc[0]), float(r2["lon"].iloc[0]))
            txt = (
                f"Distanță geodezică {start} → {stop}: {km:,.2f} km\n"
                f"  {start}: ({r1['lat'].iloc[0]:.4f}, {r1['lon'].iloc[0]:.4f})\n"
                f"  {stop}: ({r2['lat'].iloc[0]:.4f}, {r2['lon'].iloc[0]:.4f})"
            )
            self.fx_mp_out.delete("1.0", "end")
            self.fx_mp_out.insert("1.0", txt)
        except Exception as e:
            messagebox.showerror("Calcul distanță", str(e))

    def _fx_preview_map(self):
        """Deschide fereastra de previzualizare Hartă + Tabel Date înainte de aplicare/export (analog Excel Preview)."""
        try:
            fdf, notes = self._fx_get_filtered()
        except Exception as e:
            messagebox.showerror("Previzualizare Hartă", str(e))
            return

        city_c = None if self.fx_mp_city.get() == "(none)" else self.fx_mp_city.get()
        county_c = None if self.fx_mp_county.get() == "(none)" else self.fx_mp_county.get()
        label_c = None if self.fx_mp_label.get() == "(none)" else self.fx_mp_label.get()
        val_c = self.fx_mp_val.get()
        num_cols = [str(c) for c in fdf.select_dtypes("number").columns]
        extras = [c for c in num_cols if c != val_c][:3]

        # [BOILERPLATE] Fereastră modală Toplevel pentru previzualizare Hartă + Tabel Date înainte de export
        win = tk.Toplevel(self)
        win.title("Previzualizare Hartă & Date — Verifică și Aplică Export")
        win.geometry("1040x730")
        win.transient(self)

        # Bara superioară cu ajustări rapide (agregare, rută) + buton Reîncarcă
        top = ttk.Frame(win)
        top.pack(fill="x", padx=8, pady=(8, 4))
        agg_cb = ttk.Combobox(
            top,
            values=["Fără agregare (puncte)", "Medie pe regiune (Average)", "Sumă pe regiune", "Număr înregistrări (Count)"],
            state="readonly",
            width=24,
        )
        agg_cb.set(self.fx_mp_agg.get())
        places = ["(none)"]
        pcol = city_c or county_c
        if pcol and pcol in fdf.columns:
            places += sorted(fdf[pcol].dropna().astype(str).unique())[:300]
        st_cb = ttk.Combobox(top, values=places, width=15)
        sp_cb = ttk.Combobox(top, values=places, width=15)
        st_cb.set(self.fx_mp_start.get())
        sp_cb.set(self.fx_mp_stop.get())

        ttk.Label(top, text="Agregare:").pack(side="left", padx=(0, 3))
        agg_cb.pack(side="left", padx=(0, 10))
        ttk.Label(top, text="Rută Start:").pack(side="left", padx=(0, 3))
        st_cb.pack(side="left", padx=(0, 6))
        ttk.Label(top, text="Stop:").pack(side="left", padx=(0, 3))
        sp_cb.pack(side="left", padx=(0, 8))

        info_lbl = ttk.Label(win, text="Se pregătește previzualizarea hărții...")
        info_lbl.pack(anchor="w", padx=10, pady=(0, 4))

        # Paned vertical: sus harta (Matplotlib), jos tabelul exact de date geocodate (Treeview)
        vp = ttk.PanedWindow(win, orient="vertical")
        vp.pack(fill="both", expand=True, padx=8, pady=2)

        map_frame = ttk.LabelFrame(vp, text="Previzualizare Hartă (bule proporționale + HeatMap Viridis)", padding=4)
        tbl_frame = ttk.LabelFrame(vp, text="Datele geocodate care vor fi exportate", padding=4)
        vp.add(map_frame, weight=3)
        vp.add(tbl_frame, weight=2)

        mfig = Figure(figsize=(8.2, 4.2), dpi=100)
        mcanvas = FigureCanvasTkAgg(mfig, master=map_frame)
        mcanvas.get_tk_widget().pack(fill="both", expand=True)

        tree = ttk.Treeview(tbl_frame, show="headings", height=7)
        ys = ttk.Scrollbar(tbl_frame, orient="vertical", command=tree.yview)
        xs = ttk.Scrollbar(tbl_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="right", fill="y")
        xs.pack(side="bottom", fill="x")
        tree.pack(fill="both", expand=True)

        state = {"map_data": None, "title": f"Hartă & Date — {val_c} ({self.fname or 'Dataset'})"}

        def load_preview():
            r_start = "" if st_cb.get() == "(none)" else st_cb.get()
            r_stop = "" if sp_cb.get() == "(none)" else sp_cb.get()
            info_lbl.config(text="Se geocodifică localitățile și se generează previzualizarea...")
            win.update_idletasks()
            try:
                md = prepare_map_data(
                    fdf, city_c, county_c, val_c,
                    label_col=label_c, extra_cols=extras, agg_mode=agg_cb.get(),
                    country=self.fx_mp_country.get(), route_start=r_start, route_stop=r_stop,
                )
            except Exception as e:
                info_lbl.config(text=f"Eroare: {e}")
                messagebox.showerror("Previzualizare Hartă", str(e), parent=win)
                return

            state["map_data"] = md
            state["title"] = f"Hartă & Date — {md['metric_col']} ({self.fname or 'Dataset'})"
            render_map_preview_figure(mfig, md, title=state["title"])
            mcanvas.draw()

            # Populăm tabelul Treeview cu exact rândurile care vor fi exportate
            pdf_tbl = md["plot_df"]
            tcols = list(map(str, pdf_tbl.columns))
            tree.delete(*tree.get_children())
            tree["columns"] = tcols
            for c in tcols:
                tree.heading(c, text=c)
                tree.column(c, width=125, stretch=False)
            for row in pdf_tbl.itertuples(index=False, name=None):
                vals = [f"{v:,.2f}" if isinstance(v, float) else ("" if pd.isna(v) else v) for v in row]
                tree.insert("", "end", values=vals)

            parts = [f"Puncte geocodate: {len(pdf_tbl)}", f"Mod: {md['agg_mode']}"]
            if notes:
                parts.append(f"Filtre: {', '.join(notes)}")
            if md["route_info"]:
                ri = md["route_info"]
                parts.append(f"Rută {ri['start']} → {ri['stop']}: {ri['km']:,.1f} km")
            if md["missing"]:
                parts.append(f"Negăsite ({len(md['missing'])}): {', '.join(md['missing'][:5])}")
            info_lbl.config(text="  |  ".join(parts))

            # Sincronizăm opțiunile înapoi pe tabul principal
            self.fx_mp_agg.set(agg_cb.get())
            self.fx_mp_start.set(st_cb.get())
            self.fx_mp_stop.set(sp_cb.get())

        ttk.Button(top, text="Reîncarcă preview", command=load_preview).pack(side="left")

        # Bara inferioară: Aplică & Exportă (HTML / Excel / Imagine / Pin)
        bot = ttk.Frame(win)
        bot.pack(fill="x", padx=8, pady=(4, 8))

        def apply_export_html():
            if state["map_data"] is None:
                return
            stem = sanitize_filename(os.path.splitext(self.fname)[0] if self.fname else "harta")
            path = filedialog.asksaveasfilename(
                parent=win,
                defaultextension=".html",
                initialfile=f"{stem}_harta_date.html",
                filetypes=[("HTML interactiv (Hartă + Grafic + Date)", "*.html")],
            )
            if not path:
                return
            try:
                res = export_data_on_map(
                    fdf, path, city_col=city_c, county_col=county_c, value_col=val_c,
                    label_col=label_c, extra_cols=extras, agg_mode=agg_cb.get(),
                    country=self.fx_mp_country.get(), filter_notes=notes,
                    title=state["title"], open_in_browser=self.fx_mp_open.get(),
                    prepared=state["map_data"],
                )
                msg = f"Hartă interactivă salvată:\n{path}\nPuncte: {res['points']}"
                if res["url"]:
                    msg += f"\nDeschisă în browser: {res['url']}"
                self.fx_mp_out.delete("1.0", "end")
                self.fx_mp_out.insert("1.0", msg)
                messagebox.showinfo("Export Hartă", msg, parent=win)
            except Exception as e:
                messagebox.showerror("Export Hartă eșuat", str(e), parent=win)

        def apply_export_excel():
            if state["map_data"] is None:
                return
            md = state["map_data"]
            stem = sanitize_filename(os.path.splitext(self.fname)[0] if self.fname else "harta")
            path = filedialog.asksaveasfilename(
                parent=win,
                defaultextension=".xlsx",
                initialfile=f"{stem}_date_harta.xlsx",
                filetypes=[("Excel workbook (Date + Grafic)", "*.xlsx")],
            )
            if not path:
                return
            try:
                export_filtered_excel_with_chart(
                    md["plot_df"], path,
                    x_col=md["hover_name_col"], y_col=md["metric_col"],
                    extra_y_cols=[],
                    chart_kind="Bar", trend_choice="Fără trend",
                    filter_notes=notes, report_title=state["title"],
                )
                messagebox.showinfo("Export Excel", f"Datele hărții + grafic salvate:\n{path}", parent=win)
            except Exception as e:
                messagebox.showerror("Export Excel eșuat", str(e), parent=win)

        def save_preview_img():
            self.save_chart(mfig, state["title"])

        def pin_preview():
            self.pin_chart(mfig, state["title"], "Map Preview")
            messagebox.showinfo("Pinned", f"Harta '{state['title']}' a fost adăugată la raport.", parent=win)

        ttk.Button(bot, text="Aplică & Exportă Hartă Interactivă (.html)...", command=apply_export_html).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text="Exportă Date Hartă în Excel (.xlsx)...", command=apply_export_excel).pack(side="left", padx=3)
        ttk.Button(bot, text="Salvează Preview (.png/.pdf)...", command=save_preview_img).pack(side="left", padx=3)
        ttk.Button(bot, text="Pin la Raport", command=pin_preview).pack(side="left", padx=3)
        ttk.Button(bot, text="Închide", command=win.destroy).pack(side="right")

        load_preview()

    def _fx_export_map(self):
        """Exportă harta interactivă Plotly + grafic comparativ + tabel date într-un HTML (Lab 4.3)."""
        try:
            fdf, notes = self._fx_get_filtered()
        except Exception as e:
            messagebox.showerror("Export Hartă", str(e))
            return

        stem = sanitize_filename(os.path.splitext(self.fname)[0] if self.fname else "harta")
        path = filedialog.asksaveasfilename(
            defaultextension=".html",
            initialfile=f"{stem}_harta_date.html",
            filetypes=[("HTML interactiv (Hartă + Date)", "*.html")],
        )
        if not path:
            return

        city_c = None if self.fx_mp_city.get() == "(none)" else self.fx_mp_city.get()
        county_c = None if self.fx_mp_county.get() == "(none)" else self.fx_mp_county.get()
        label_c = None if self.fx_mp_label.get() == "(none)" else self.fx_mp_label.get()
        val_c = self.fx_mp_val.get()
        num_cols = [str(c) for c in fdf.select_dtypes("number").columns]
        extras = [c for c in num_cols if c != val_c][:3]
        r_start = "" if self.fx_mp_start.get() == "(none)" else self.fx_mp_start.get()
        r_stop = "" if self.fx_mp_stop.get() == "(none)" else self.fx_mp_stop.get()

        self.fx_mp_out.delete("1.0", "end")
        self.fx_mp_out.insert("1.0", "Se geocodifică localitățile și se generează harta interactivă...\n")
        self.update_idletasks()

        try:
            res = export_data_on_map(
                fdf,
                path,
                city_col=city_c,
                county_col=county_c,
                value_col=val_c,
                label_col=label_c,
                extra_cols=extras,
                agg_mode=self.fx_mp_agg.get(),
                country=self.fx_mp_country.get(),
                route_start=r_start,
                route_stop=r_stop,
                filter_notes=notes,
                title=f"Hartă & Date — {val_c} ({self.fname or 'Dataset'})",
                open_in_browser=self.fx_mp_open.get(),
            )
            lines = [
                f"Hartă salvată: {path}",
                f"Puncte reprezentate: {res['points']}",
            ]
            if res["route_km"] is not None:
                lines.append(f"Rută trasată ({r_start} → {r_stop}): {res['route_km']:,.2f} km")
            if res["url"]:
                lines.append(f"Deschis în browser: {res['url']}")
            if res["missing"]:
                lines.append(f"Localități negăsite ({len(res['missing'])}): {', '.join(res['missing'][:10])}")
            self.fx_mp_out.delete("1.0", "end")
            self.fx_mp_out.insert("1.0", "\n".join(lines))
            messagebox.showinfo("Export Hartă", "\n".join(lines))
        except Exception as e:
            messagebox.showerror("Export Hartă eșuat", str(e))

    # ---------- Ultimul Capitol: Interactive BI Dashboard (Star Schema + 40 DAX + HTML & .pbit) ----------
    def _build_bi_dashboard(self):
        """Construiește tabul BI Dashboard inspirat din Global Electronics Retailer Dashboard (.pbit):
        slicere globale, 6 carduri KPI live, 7 pagini BI interactive, export Web BI (.html) și Power BI (.pbit).
        """
        f = ttk.Frame(self.nb)
        self.bi_tab = f
        self.nb.add(f, text="BI Dashboard")
        self.bi_page_var = tk.StringVar(value="overview")

        # 1. Bara de Slicere Globale & Parametri What-If
        sl_frame = ttk.LabelFrame(f, text="1. Global BI Slicers, Currency & What-If Target (Star Schema + 40 DAX Measures)", padding=6)
        sl_frame.pack(fill="x", padx=6, pady=(6, 4))

        row1 = ttk.Frame(sl_frame)
        row1.pack(fill="x", pady=2)
        self.bi_sl_year = ttk.Combobox(row1, values=["(all)"], state="readonly", width=9)
        self.bi_sl_year.set("(all)")
        self.bi_sl_quarter = ttk.Combobox(row1, values=["(all)", "Q1", "Q2", "Q3", "Q4"], state="readonly", width=7)
        self.bi_sl_quarter.set("(all)")
        self.bi_sl_cat = ttk.Combobox(row1, values=["(all)"], state="readonly", width=16)
        self.bi_sl_cat.set("(all)")
        self.bi_sl_state = ttk.Combobox(row1, values=["(all)"], state="readonly", width=16)
        self.bi_sl_state.set("(all)")
        self.bi_sl_seg = ttk.Combobox(row1, values=["(all)"], state="readonly", width=14)
        self.bi_sl_seg.set("(all)")
        self.bi_sl_chan = ttk.Combobox(row1, values=["(all)", "Online", "In-store"], state="readonly", width=10)
        self.bi_sl_chan.set("(all)")
        self.bi_sl_cur = ttk.Combobox(row1, values=["RON", "EUR", "USD", "GBP", "CAD"], state="readonly", width=7)
        self.bi_sl_cur.set("RON")
        self.bi_sl_agg = ttk.Combobox(row1, values=["SUM", "AVERAGE"], state="readonly", width=9)
        self.bi_sl_agg.set("SUM")

        for lbl, box in (
            ("An:", self.bi_sl_year),
            ("Trim:", self.bi_sl_quarter),
            ("Categorie:", self.bi_sl_cat),
            ("Regiune/Stat:", self.bi_sl_state),
            ("Segment:", self.bi_sl_seg),
            ("Canal:", self.bi_sl_chan),
            ("Monedă:", self.bi_sl_cur),
            ("KPI Agg:", self.bi_sl_agg),
        ):
            ttk.Label(row1, text=lbl).pack(side="left", padx=(4, 2))
            box.pack(side="left")
            box.bind("<<ComboboxSelected>>", lambda _e: self._bi_refresh())

        row2 = ttk.Frame(sl_frame)
        row2.pack(fill="x", pady=(4, 1))
        self.bi_growth_var = tk.StringVar(value="10")
        self.bi_price_var = tk.StringVar(value="0")
        self.bi_open_html_var = tk.BooleanVar(value=True)

        ttk.Label(row2, text="Growth Target %:").pack(side="left", padx=(5, 2))
        sp_g = ttk.Spinbox(row2, from_=0, to=50, increment=1, textvariable=self.bi_growth_var, width=5, command=self._bi_refresh)
        sp_g.pack(side="left")
        sp_g.bind("<Return>", lambda _e: self._bi_refresh())

        ttk.Label(row2, text="Simulare Preț Δ %:").pack(side="left", padx=(10, 2))
        sp_p = ttk.Spinbox(row2, from_=-25, to=30, increment=1, textvariable=self.bi_price_var, width=5, command=self._bi_refresh)
        sp_p.pack(side="left")
        sp_p.bind("<Return>", lambda _e: self._bi_refresh())

        ttk.Button(row2, text="Aplică / Refresh", command=self._bi_refresh).pack(side="left", padx=(10, 3))
        ttk.Button(row2, text="Reset Slicers", command=self._bi_reset_slicers).pack(side="left", padx=3)
        ttk.Button(row2, text="Mapare Roluri BI...", command=self._bi_open_role_dialog).pack(side="left", padx=3)

        # Butoanele principale de export Power BI Web (.xlsx), Power BI (.pbit) & Web BI (.html)
        ttk.Button(row2, text="Export Power BI (.pbit)...", command=self._bi_export_pbit).pack(side="right", padx=2)
        ttk.Button(row2, text="Power BI Web (.xlsx)...", command=self._bi_export_pbi_web_xlsx).pack(side="right", padx=2)
        ttk.Button(row2, text="Export Web BI (.html)...", command=self._bi_export_html).pack(side="right", padx=2)
        ttk.Checkbutton(row2, text="Deschide .html", variable=self.bi_open_html_var).pack(side="right", padx=4)

        # 2. Banda de 6 Carduri Executive KPI
        kpi_bar = ttk.Frame(f)
        kpi_bar.pack(fill="x", padx=6, pady=3)
        self.bi_kpi_labels = []
        kpi_titles = [
            "TOTAL REVENUE",
            "TOTAL PROFIT & MARGIN",
            "ORDERS & AVG ORDER",
            "ACTIVE & VIP CUSTOMERS",
            "ONLINE & ON-TIME %",
            "REVENUE TARGET KPI",
        ]
        for idx, kt in enumerate(kpi_titles):
            card = tk.Frame(kpi_bar, bg="#FFFFFF", highlightbackground="#CBD5E1", highlightthickness=1, padx=8, pady=5)
            card.grid(row=0, column=idx, sticky="nsew", padx=3)
            kpi_bar.columnconfigure(idx, weight=1)
            tk.Label(card, text=kt, bg="#FFFFFF", fg="#627D98", font=("Segoe UI", 8, "bold")).pack(anchor="w")
            v_lbl = tk.Label(card, text="—", bg="#FFFFFF", fg="#0F2942", font=("Segoe UI", 12, "bold"))
            v_lbl.pack(anchor="w", pady=(1, 0))
            s_lbl = tk.Label(card, text="", bg="#FFFFFF", fg="#486581", font=("Segoe UI", 8))
            s_lbl.pack(anchor="w")
            self.bi_kpi_labels.append((v_lbl, s_lbl))

        # 3. Bara de navigare între cele 7 pagini ale raportului BI + Pin/Save
        nav_bar = ttk.Frame(f)
        nav_bar.pack(fill="x", padx=6, pady=(2, 4))
        ttk.Label(nav_bar, text="Pagină BI:").pack(side="left", padx=(2, 6))
        for p_key, p_title in BI_PAGES:
            ttk.Radiobutton(
                nav_bar, text=p_title, value=p_key, variable=self.bi_page_var, command=self._bi_refresh
            ).pack(side="left", padx=3)
        ttk.Button(nav_bar, text="Pin pagina la Raport", command=self._bi_pin_current_page).pack(side="right", padx=3)
        ttk.Button(nav_bar, text="Salvează grafic (.png/.pdf)...", command=self._bi_save_current_page).pack(side="right", padx=3)

        # 4. Panou central: Grafice Multi-Panel BI (stânga) + Inspector Star Schema & 40 DAX Measures (dreapta)
        paned = ttk.PanedWindow(f, orient="horizontal")
        paned.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        chart_wrap = ttk.Frame(paned)
        paned.add(chart_wrap, weight=4)
        self.bi_fig = Figure(figsize=(8.6, 5.2), dpi=100)
        self.bi_canvas = FigureCanvasTkAgg(self.bi_fig, master=chart_wrap)
        self.bi_canvas.get_tk_widget().pack(fill="both", expand=True)

        side_wrap = ttk.LabelFrame(paned, text="Star Schema & DAX Measures", padding=4)
        paned.add(side_wrap, weight=1)
        self.bi_info_txt = tk.Text(side_wrap, width=34, wrap="word", font=("Consolas", 9))
        bi_scroll = ttk.Scrollbar(side_wrap, orient="vertical", command=self.bi_info_txt.yview)
        self.bi_info_txt.configure(yscrollcommand=bi_scroll.set)
        bi_scroll.pack(side="right", fill="y")
        self.bi_info_txt.pack(fill="both", expand=True)

        self.nb.bind("<<NotebookTabChanged>>", self._on_bi_tab_selected, add="+")

    def _on_bi_tab_selected(self, _event=None):
        if self.df is not None and self.nb.select() == str(self.bi_tab) and self._bi_star is None:
            self._sync_bi_dashboard_controls()

    def _bi_get_star(self, force_rebuild: bool = False) -> dict:
        if self.df is None or self.df.empty:
            raise ValueError("Încarcă mai întâi un set de date (Open file...).")
        if self._bi_star is None or force_rebuild:
            ds_name = os.path.splitext(self.fname)[0] if self.fname else "Proiect SAD"
            self._bi_star = build_star_schema(self.df, dataset_name=ds_name, role_overrides=self._bi_role_overrides)
        return self._bi_star

    def _sync_bi_dashboard_controls(self):
        if self.df is None or self.df.empty or not hasattr(self, "bi_sl_year"):
            return
        try:
            star = self._bi_get_star(force_rebuild=True)
        except Exception as e:
            self.bi_info_txt.delete("1.0", "end")
            self.bi_info_txt.insert("1.0", f"Nu s-a putut genera Star Schema:\n{e}")
            return
        opts = get_slicer_options(star)
        for box, key in (
            (self.bi_sl_year, "years"),
            (self.bi_sl_quarter, "quarters"),
            (self.bi_sl_cat, "categories"),
            (self.bi_sl_state, "states"),
            (self.bi_sl_seg, "segments"),
            (self.bi_sl_chan, "channels"),
        ):
            box["values"] = opts[key]
            box.set("(all)")
        self.bi_sl_cur["values"] = opts["currencies"]
        self.bi_sl_cur.set(star["base_currency"])
        self._bi_refresh()

    def _bi_get_slicers(self) -> dict:
        try:
            g_pct = float(self.bi_growth_var.get() or 10.0) / 100.0
        except ValueError:
            g_pct = 0.10
        try:
            p_pct = float(self.bi_price_var.get() or 0.0) / 100.0
        except ValueError:
            p_pct = 0.0
        return {
            "year": self.bi_sl_year.get(),
            "quarter": self.bi_sl_quarter.get(),
            "category": self.bi_sl_cat.get(),
            "state": self.bi_sl_state.get(),
            "segment": self.bi_sl_seg.get(),
            "channel": self.bi_sl_chan.get(),
            "currency": self.bi_sl_cur.get(),
            "agg_mode": self.bi_sl_agg.get(),
            "growth_target": g_pct,
            "price_delta": p_pct,
        }

    def _bi_reset_slicers(self):
        if self.df is None:
            return
        for box in (self.bi_sl_year, self.bi_sl_quarter, self.bi_sl_cat, self.bi_sl_state, self.bi_sl_seg, self.bi_sl_chan):
            box.set("(all)")
        if self._bi_star:
            self.bi_sl_cur.set(self._bi_star["base_currency"])
        self.bi_sl_agg.set("SUM")
        self.bi_growth_var.set("10")
        self.bi_price_var.set("0")
        self._bi_refresh()

    def _bi_refresh(self):
        if self.df is None or self.df.empty:
            return
        try:
            star = self._bi_get_star()
            slicers = self._bi_get_slicers()
            res = compute_bi_measures(star, slicers)
        except Exception as e:
            messagebox.showerror("BI Dashboard", str(e))
            return

        cur = res["currency"]
        k = res["kpis"]
        is_avg = k.get("agg_mode") == "AVERAGE"
        if is_avg:
            t_sub = f"[AVG/linie] | SUM: {k['total_revenue']:,.0f}"
        elif k["revenue_yoy_pct"] is not None:
            t_sub = f"YoY: {k['revenue_yoy_pct']*100:+.1f}% | YTD: {k['revenue_ytd']:,.0f}"
        elif k["revenue_mom_pct"] is not None:
            t_sub = f"MoM: {k['revenue_mom_pct']*100:+.1f}% | YTD: {k['revenue_ytd']:,.0f}"
        else:
            t_sub = f"YTD: {k['revenue_ytd']:,.0f} {cur}"

        rev_fmt = f"{k['display_revenue']:,.2f} {cur}" if is_avg else f"{k['display_revenue']:,.0f} {cur}"
        prf_fmt = f"{k['display_profit']:,.2f} {cur}" if is_avg else f"{k['display_profit']:,.0f} {cur}"
        trg_fmt = f"{k['display_target']:,.2f} {cur}" if is_avg else f"{k['display_target']:,.0f} {cur}"
        gap_fmt = f"{k['display_target_gap']:+,.2f}" if is_avg else f"{k['display_target_gap']:+,.0f}"

        cards_data = [
            (rev_fmt, t_sub, "#0F2942"),
            (prf_fmt, f"Marjă: {k['profit_margin_pct']*100:.1f}% | Cost: {k['display_cost']:,.0f}", "#008080"),
            (f"{k['orders']:,} comenzi", f"AOV: {k['aov']:,.1f} {cur} | {k['units']:,} u.", "#0F4C81"),
            (f"{k['active_customers']:,} clienți", f"VIP: {k['vip_customers']:,} | Avg: {k['avg_rev_per_customer']:,.0f}", "#0F2942"),
            (f"{k['online_share_pct']*100:.1f}% Online", f"On-time: {k['ontime_delivery_pct']*100:.1f}% ({k['avg_delivery_days']:.1f}z)", "#008080"),
            (trg_fmt, f"{k['kpi_status']} ({gap_fmt})", k["kpi_color"]),
        ]
        for (v_lbl, s_lbl), (v_txt, s_txt, col) in zip(self.bi_kpi_labels, cards_data):
            v_lbl.config(text=v_txt, fg=col)
            s_lbl.config(text=s_txt)

        render_bi_page_figure(self.bi_fig, star, res, page_key=self.bi_page_var.get())
        self.bi_canvas.draw()

        # Actualizăm panoul lateral cu rezumatul Star Schema & măsurile DAX
        lines = [
            f"=== STAR SCHEMA ({star['dataset_name']}) ===",
            f"• Fact_Sales:    {len(star['fact_sales']):,} linii",
            f"• Dim_Products:  {len(star['dim_products']):,} produse",
            f"• Dim_Customers: {len(star['dim_customers']):,} clienți",
            f"• Dim_Stores:    {len(star['dim_stores']):,} locații",
            f"• Dim_Date:      {len(star['dim_date']):,} zile",
            f"• Exchange_Rates:{len(star['exchange_rates']):,} cotații",
            "",
            f"=== MĂSURI DAX ({cur}) ===",
            f"Total Revenue:    {k['total_revenue']:,.2f}",
            f"Total Cost:       {k['total_cost']:,.2f}",
            f"Total Profit:     {k['total_profit']:,.2f}",
            f"Profit Margin %:  {k['profit_margin_pct']*100:.2f}%",
            f"Orders / Lines:   {k['orders']:,} / {k['order_lines']:,}",
            f"Avg Order Value:  {k['aov']:,.2f}",
            f"Avg Units/Order:  {k['avg_units_per_order']:.2f}",
            f"Revenue YTD:      {k['revenue_ytd']:,.2f}",
            f"Rolling 3M Sum:   {k['revenue_rolling_3m']:,.2f}",
            f"Online Revenue:   {k['online_revenue']:,.2f}",
            f"In-store Revenue: {k['instore_revenue']:,.2f}",
            f"Revenue per m²:   {k['revenue_per_m2']:,.2f}",
            f"Active Stores:    {k['active_stores']}",
            f"Avg / Max Deliv:  {k['avg_delivery_days']:.1f} / {k['max_delivery_days']} zile",
            f"Target (+{k['growth_target_pct']*100:.0f}%):   {k['revenue_target']:,.2f}",
            f"KPI Status:       {k['kpi_status']}",
            "",
            "=== TOP 5 PRODUSE [ABC] ===",
        ]
        for p in res["top_products"][:5]:
            lines.append(f"[{p['abc']}] {p['name'][:22]}: {p['revenue']:,.0f} {cur}")
        self.bi_info_txt.delete("1.0", "end")
        self.bi_info_txt.insert("1.0", "\n".join(lines))

    def _bi_open_role_dialog(self):
        if self.df is None:
            messagebox.showinfo("BI Mapping", "Încarcă mai întâi un fișier CSV/Excel.")
            return
        star = self._bi_get_star()
        win = tk.Toplevel(self)
        win.title("Mapare Coloane -> Star Schema BI")
        win.geometry("500x540")
        ttk.Label(
            win,
            text="Configurează coloanele mapate în Fact_Sales și Dimensiuni:",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", padx=12, pady=(10, 6))
        frm = ttk.Frame(win, padding=10)
        frm.pack(fill="both", expand=True)
        opts = ["(none)"] + [str(c) for c in self.df.columns]
        combos = {}
        for r_i, (r_key, r_lbl) in enumerate(BI_ROLE_DEFS):
            ttk.Label(frm, text=r_lbl).grid(row=r_i, column=0, sticky="w", pady=2, padx=(0, 8))
            cb = ttk.Combobox(frm, values=opts, state="readonly", width=26)
            cb.set(star["roles"].get(r_key, "(none)"))
            cb.grid(row=r_i, column=1, sticky="w", pady=2)
            combos[r_key] = cb

        def apply_roles():
            self._bi_role_overrides = {k: cb.get() for k, cb in combos.items()}
            self._sync_bi_dashboard_controls()
            win.destroy()

        btn_bar = ttk.Frame(win, padding=10)
        btn_bar.pack(fill="x")
        ttk.Button(btn_bar, text="Aplică & Reconstruiește Star Schema", command=apply_roles).pack(side="left")
        ttk.Button(
            btn_bar,
            text="Auto-detect",
            command=lambda: (setattr(self, "_bi_role_overrides", {}), self._sync_bi_dashboard_controls(), win.destroy()),
        ).pack(side="left", padx=6)
        ttk.Button(btn_bar, text="Anulează", command=win.destroy).pack(side="right")

    def _bi_pin_current_page(self):
        if self.df is None:
            return
        p_title = dict(BI_PAGES).get(self.bi_page_var.get(), "BI Dashboard")
        self.pin_chart(self.bi_fig, f"BI Dashboard — {p_title}", "BI Dashboard")
        messagebox.showinfo("Pin la Raport", f"Pagina '{p_title}' a fost adăugată în coada de export raport.")

    def _bi_save_current_page(self):
        if self.df is None:
            return
        p_title = dict(BI_PAGES).get(self.bi_page_var.get(), "bi_page")
        self.save_chart(self.bi_fig, f"BI_{p_title}")

    def _bi_export_html(self):
        try:
            star = self._bi_get_star()
        except Exception as e:
            messagebox.showerror("Export Web BI", str(e))
            return
        stem = sanitize_filename(os.path.splitext(self.fname)[0] if self.fname else "proiect_sad")
        path = filedialog.asksaveasfilename(
            defaultextension=".html",
            initialfile=f"{stem}_BI_Dashboard.html",
            filetypes=[("Interactive Web BI Dashboard (.html)", "*.html")],
        )
        if not path:
            return
        try:
            info = export_bi_dashboard_html(
                star,
                path,
                title=f"{star['dataset_name']} — Executive BI Dashboard",
                initial_slicers=self._bi_get_slicers(),
                open_in_browser=self.bi_open_html_var.get(),
            )
            msg = (
                f"Dashboard Web BI (7 pagini interactive) salvat:\n{info['html_path']}\n\n"
                f"• Fact_Sales: {info['rows']:,} linii\n"
                f"• Dim_Products: {info['products']:,} produse\n"
                f"• Dim_Customers: {info['customers']:,} clienți"
            )
            if info["url"]:
                msg += f"\n• Deschis în browser: {info['url']}"
            messagebox.showinfo("Export Web BI (.html)", msg)
        except Exception as e:
            messagebox.showerror("Export Web BI eșuat", str(e))

    def _bi_export_pbi_web_xlsx(self):
        try:
            star = self._bi_get_star()
        except Exception as e:
            messagebox.showerror("Export Power BI Web (.xlsx)", str(e))
            return
        stem = sanitize_filename(os.path.splitext(self.fname)[0] if self.fname else "proiect_sad")
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"{stem}_PowerBI_Web_StarSchema.xlsx",
            filetypes=[("Power BI Web / PowerPivot Star Schema (.xlsx)", "*.xlsx")],
        )
        if not path:
            return
        try:
            info = export_powerbi_web_xlsx(
                star,
                path,
                title=f"{star['dataset_name']} — Power BI Web Star Schema",
            )
            messagebox.showinfo(
                "Export Power BI Web (.xlsx) complet",
                f"Registrul Star Schema pentru app.powerbi.com (Browser) a fost generat!\n\n"
                f"• Fișier: {info['xlsx_path']}\n"
                f"• Tabele Excel OpenXML: {', '.join(info['tables'])}\n"
                f"• Fact_Sales: {info['rows']:,} linii\n\n"
                f"Deschide https://app.powerbi.com în browser -> + New item -> Semantic model -> Excel -> încarcă acest fișier!",
            )
        except Exception as e:
            messagebox.showerror("Export Power BI Web (.xlsx) eșuat", str(e))

    def _bi_export_pbit(self):
        try:
            star = self._bi_get_star()
        except Exception as e:
            messagebox.showerror("Export Power BI (.pbit)", str(e))
            return
        stem = sanitize_filename(os.path.splitext(self.fname)[0] if self.fname else "proiect_sad")
        path = filedialog.asksaveasfilename(
            defaultextension=".pbit",
            initialfile=f"{stem}_BI_Dashboard.pbit",
            filetypes=[("Power BI Template (.pbit)", "*.pbit")],
        )
        if not path:
            return
        try:
            info = export_powerbi_pbit(
                star,
                path,
                title=f"{star['dataset_name']} — BI Dashboard",
                export_star_csvs=True,
            )
            messagebox.showinfo(
                "Export Power BI (.pbit) complet",
                f"Șablonul Power BI Desktop (.pbit) a fost generat cu succes!\n\n"
                f"• Fișier .pbit: {info['pbit_path']}\n"
                f"• CSV-uri Star Schema + Ghid DAX:\n  {info['star_folder']}\n\n"
                f"La deschiderea în Power BI Desktop, datele Star Schema încorporate se încarcă automat "
                f"(fără dialog de parametri și fără erori de cale!). Puteți folosi File -> Save As (.pbix) pentru snapshot local.",
            )
        except Exception as e:
            messagebox.showerror("Export Power BI (.pbit) eșuat", str(e))


if __name__ == "__main__":
    App().mainloop()
