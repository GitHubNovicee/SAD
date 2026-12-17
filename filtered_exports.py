

from __future__ import annotations

from functools import partial
import html as _html
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
import math
import os
import platform
import subprocess
import threading
import webbrowser


# ---------------------------------------------------------------------------
# Cache local cu coordonate pentru localitățile/regiunile frecvente din România
# (evită apelurile lente la Nominatim pentru seturile de laborator precum L.csv
#  și funcționează chiar și fără internet; pentru orice altă localitate se
#  apelează automat Nominatim via geopy).
# ---------------------------------------------------------------------------
RO_GEO_CACHE: dict[str, tuple[float, float]] = {
    "bucharest": (44.4268, 26.1025),
    "bucuresti": (44.4268, 26.1025),
    "medias": (46.1667, 24.3500),
    "sibiu": (45.7983, 24.1256),
    "suceava": (47.6635, 26.2732),
    "piatra neamt": (46.9275, 26.3708),
    "neamt": (46.9275, 26.3708),
    "adjud": (46.1000, 27.1800),
    "vrancea": (45.7000, 27.1800),
    "iasi": (47.1585, 27.6014),
    "solca": (47.7022, 25.8322),
    "slobozia": (44.5639, 27.3661),
    "ialomita": (44.5639, 27.3661),
    "timisoara": (45.7489, 21.2087),
    "timis": (45.7489, 21.2087),
    "constanta": (44.1598, 28.6348),
    "brasov": (45.6427, 25.5887),
    "cluj-napoca": (46.7712, 23.6236),
    "cluj": (46.7712, 23.6236),
    "oradea": (47.0722, 21.9211),
    "arad": (46.1866, 21.3123),
    "craiova": (44.3302, 23.7949),
    "galati": (45.4353, 28.0080),
    "ploiesti": (44.9462, 26.0254),
    "bacau": (46.5670, 26.9146),
    "pitesti": (44.8565, 24.8692),
    "targu mures": (46.5386, 24.5514),
    "baia mare": (47.6567, 23.5850),
    "buzau": (45.1500, 26.8333),
    "botosani": (47.7486, 26.6694),
    "satu mare": (47.7926, 22.8857),
    "focsani": (45.6967, 27.1833),
    "suceava, suceava": (47.6635, 26.2732),
    # Regiuni istorice (util pentru seturi precum vanzari_vinuri_tema2.csv)
    "transilvania": (46.5500, 24.1000),
    "moldova": (47.1585, 27.6014),
    "muntenia": (44.9000, 26.0000),
    "dobrogea": (44.5500, 28.5000),
    "oltenia": (44.3302, 23.7949),
    "banat": (45.7489, 21.2087),
    "crisana": (47.0722, 21.9211),
    "maramures": (47.6567, 23.5850),
    "bucovina": (47.6635, 26.2732),
}

# Cache-ul în memorie păstrat între apeluri în aceeași sesiune (ca în scriptul de laborator)
_SESSION_GEO_CACHE: dict[str, tuple[float | None, float | None]] = {}

# Păstrăm referințele la serverele HTTP locale pornite ca să nu fie distruse de GC
_ACTIVE_HTTP_SERVERS: list[ThreadingHTTPServer] = []


# ---------------------------------------------------------------------------
# 1. Utilitare comune ([STACKOVERFLOW] / [BOILERPLATE])
# ---------------------------------------------------------------------------

def _normalize_geo_key(text: str) -> str:
    """Normalizează un nume de localitate (fără diacritice românești, lowercase) pentru căutare în cache."""
    # [STACKOVERFLOW] Înlocuire simplă a diacriticelor românești fără biblioteci externe (unidecode)
    rep = str.maketrans("ăâîșşțţĂÂÎȘŞȚŢ", "aaissttAAISSTT")
    return " ".join(str(text).strip().translate(rep).lower().split())


def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Calculează distanța în linie dreaptă (km) între două perechi (lat, lon) pe sferă."""
    # [STACKOVERFLOW] Formula clasică Haversine pentru distanța geodezică în kilometri
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2.0) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2.0) ** 2
    return 2.0 * r * math.asin(math.sqrt(min(1.0, a)))


def open_file_native(path: str) -> None:
    """Deschide un fișier (.xlsx, .html, .pdf) cu aplicația implicită a sistemului (Ex. 2 Lab 4.1)."""
    # [STACKOVERFLOW] Deschidere fișier cross-platform Windows / macOS / Linux
    abs_path = os.path.abspath(path)
    sys_name = platform.system()
    if sys_name == "Windows":
        os.startfile(abs_path)  # type: ignore[attr-defined]
    elif sys_name == "Darwin":
        subprocess.Popen(["open", abs_path])
    else:
        subprocess.Popen(["xdg-open", abs_path])


def serve_and_open_html(html_path: str, port: int = 8000) -> str:
    """Pornește un server HTTP local pe folderul fișierului HTML și îl deschide în browser.
    Necesită server local (nu file://) ca tile-urile Esri din harta Plotly să se încarce corect.
    """
    # [BOILERPLATE] Server HTTP local pe fir de execuție daemon + fallback automat pe port liber
    # (preluat din exemplul harta_venituri_vanzari_SizePie-HeatMap(update).py)
    folder, filename = os.path.split(os.path.abspath(html_path))
    handler = partial(SimpleHTTPRequestHandler, directory=folder)
    try:
        server = ThreadingHTTPServer(("127.0.0.1", port), handler)
    except OSError:
        # [STACKOVERFLOW] Portul 8000 e ocupat -> port=0 lasă sistemul de operare să aleagă un port liber
        server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
    _ACTIVE_HTTP_SERVERS.append(server)
    actual_port = server.server_address[1]
    url = f"http://127.0.0.1:{actual_port}/{filename}"
    threading.Thread(target=server.serve_forever, daemon=True).start()
    webbrowser.open(url)
    return url


# ---------------------------------------------------------------------------
# 2. Filtrarea datelor înainte de export (Filtered Exports)
# ---------------------------------------------------------------------------

def apply_export_filters(
    df,
    date_col: str | None = None,
    date_from: str = "",
    date_to: str = "",
    cat_col: str | None = None,
    cat_val: str = "",
    num_col: str | None = None,
    num_min: str = "",
    num_max: str = "",
    query_expr: str = "",
):
    """Aplică filtre combinate (interval date, categorie, interval numeric, query) pe DataFrame.

    Returnează (df_filtrat, lista_descrieri_filtre).
    """
    import pandas as pd

    out = df.copy()
    notes: list[str] = []

    # 1. Filtru interval de date (analog DTP1 / DTP2 din Lab 4.1 Fig. 11-12)
    if date_col and date_col in out.columns and (date_from.strip() or date_to.strip()):
        d = pd.to_datetime(out[date_col], errors="coerce")
        mask = d.notna()
        if date_from.strip():
            d1 = pd.to_datetime(date_from.strip(), errors="raise")
            mask &= d >= d1
            notes.append(f"{date_col} >= {d1.strftime('%Y-%m-%d')}")
        if date_to.strip():
            d2 = pd.to_datetime(date_to.strip(), errors="raise")
            mask &= d <= d2
            notes.append(f"{date_col} <= {d2.strftime('%Y-%m-%d')}")
        out = out[mask]

    # 2. Filtru pe coloană categorială / județ / regiune (Lab 4.5B)
    if cat_col and cat_col in out.columns and cat_val.strip() and cat_val.strip() != "(all)":
        target = cat_val.strip()
        out = out[out[cat_col].astype(str) == target]
        notes.append(f"{cat_col} == '{target}'")

    # 3. Filtru interval numeric (ex: Venituri >= 20000)
    if num_col and num_col in out.columns and (num_min.strip() or num_max.strip()):
        v = pd.to_numeric(out[num_col], errors="coerce")
        mask = v.notna()
        if num_min.strip():
            lo = float(num_min.strip())
            mask &= v >= lo
            notes.append(f"{num_col} >= {lo:g}")
        if num_max.strip():
            hi = float(num_max.strip())
            mask &= v <= hi
            notes.append(f"{num_col} <= {hi:g}")
        out = out[mask]

    # 4. Filtru avansat prin expresie pandas.query (opțional)
    if query_expr.strip():
        out = out.query(query_expr.strip(), engine="python")
        notes.append(f"query: {query_expr.strip()}")

    return out.reset_index(drop=True), notes


# ---------------------------------------------------------------------------
# 3.
#    (Tema Lab 4.1, 
# ---------------------------------------------------------------------------

TREND_CHOICES = [
    "Auto (cel mai bun R²)",
    "Linear",
    "Logarithmic",
    "Polynomial (grad 2)",
    "Polynomial (grad 3)",
    "Polynomial (grad 4)",
    "Power",
    "Exponential",
    "Fără trend",
]


def _r2_score(y_true, y_pred) -> float:
    """Calculează coeficientul de determinare R^2 (1.0 = potrivire perfectă)."""
    # [STACKOVERFLOW] Formula standard R^2 = 1 - SS_res / SS_tot
    import numpy as np

    ss_res = float(np.sum((y_true - y_pred) ** 2))
    ss_tot = float(np.sum((y_true - np.mean(y_true)) ** 2))
    if ss_tot == 0:
        return 0.0
    return max(0.0, min(1.0, 1.0 - ss_res / ss_tot))


def evaluate_trendlines(y_values, forward: int = 3) -> list[dict]:
    """Testează cele 5 familii de funcții de trend din Excel și returnează rezultatele sortate după R².

    Fiecare element din lista returnată conține:
      - label: denumirea lizibilă (ex. 'Polynomial (grad 2)')
      - xl_type: tipul nativ openpyxl ('linear', 'log', 'poly', 'power', 'exp')
      - order: gradul polinomului (doar pentru 'poly', altfel None)
      - r2: valoarea R² (0..1)
      - equation: ecuația formatată (text)
      - forecast: lista de valori prezise pentru `forward` perioade în viitor
    """
    import numpy as np

    y = np.asarray(y_values, dtype=float)
    mask = np.isfinite(y)
    y = y[mask]
    n = len(y)
    if n < 3:
        raise ValueError("Sunt necesare cel puțin 3 puncte numerice pentru a estima linii de trend.")

    # Excel folosește x = 1, 2, ..., n pentru seriile de tip categorie/timp ////numpy
    x = np.arange(1, n + 1, dtype=float)
    xf = np.arange(n + 1, n + 1 + max(0, int(forward)), dtype=float)
    results: list[dict] = []

    # 1. Linear: y = a*x + b
    a, b = np.polyfit(x, y, 1)
    pred = a * x + b
    results.append({
        "label": "Linear",
        "xl_type": "linear",
        "order": None,
        "r2": _r2_score(y, pred),
        "equation": f"y = {a:.4g}x + {b:.4g}",
        "forecast": (a * xf + b).tolist() if len(xf) else [],
    })

    # 2. Logarithmic: y = a*ln(x) + b (x > 0 mereu deoarece începe de la 1)
    a, b = np.polyfit(np.log(x), y, 1)
    pred = a * np.log(x) + b
    results.append({
        "label": "Logarithmic",
        "xl_type": "log",
        "order": None,
        "r2": _r2_score(y, pred),
        "equation": f"y = {a:.4g}*ln(x) + {b:.4g}",
        "forecast": (a * np.log(xf) + b).tolist() if len(xf) else [],
    })

    # 3. Polynomial (grade 2, 3, 4 - doar dacă avem suficiente puncte)
    for deg in (2, 3, 4):
        if n > deg + 1:
            coeffs = np.polyfit(x, y, deg)
            poly_fn = np.poly1d(coeffs)
            pred = poly_fn(x)
            terms = []
            for p_i, c in enumerate(coeffs):
                power = deg - p_i
                if power == 0:
                    terms.append(f"{c:+.4g}")
                elif power == 1:
                    terms.append(f"{c:+.4g}x")
                else:
                    terms.append(f"{c:+.4g}x^{power}")
            eq = "y = " + " ".join(terms).lstrip("+")
            results.append({
                "label": f"Polynomial (grad {deg})",
                "xl_type": "poly",
                "order": deg,
                "r2": _r2_score(y, pred),
                "equation": eq,
                "forecast": poly_fn(xf).tolist() if len(xf) else [],
            })

    # 4 & 5. Power & Exponential (doar pentru valori strict pozitive y > 0, la fel ca în Excel!)
    if np.all(y > 0):
        # Power: y = a * x^b  <=>  ln(y) = b*ln(x) + ln(a)
        b_p, ln_a = np.polyfit(np.log(x), np.log(y), 1)
        a_p = float(np.exp(ln_a))
        pred = a_p * (x ** b_p)
        results.append({
            "label": "Power",
            "xl_type": "power",
            "order": None,
            "r2": _r2_score(y, pred),
            "equation": f"y = {a_p:.4g} * x^({b_p:.4g})",
            "forecast": (a_p * (xf ** b_p)).tolist() if len(xf) else [],
        })

        # Exponential: y = a * e^(b*x)  <=>  ln(y) = b*x + ln(a)
        b_e, ln_a_e = np.polyfit(x, np.log(y), 1)
        a_e = float(np.exp(ln_a_e))
        pred = a_e * np.exp(b_e * x)
        results.append({
            "label": "Exponential",
            "xl_type": "exp",
            "order": None,
            "r2": _r2_score(y, pred),
            "equation": f"y = {a_e:.4g} * e^({b_e:.4g}x)",
            "forecast": (a_e * np.exp(b_e * xf)).tolist() if len(xf) else [],
        })

    results.sort(key=lambda r: r["r2"], reverse=True)
    return results


# ---------------------------------------------------------------------------
# 4. Export Excel Filtrabil: Date + Formule + Formatare Condiționată +
#    Grafic Nativ Excel + Trendline + Tabel R² (Lab 4.1)
# ---------------------------------------------------------------------------

def _autofit_openpyxl_columns(ws, max_width: int = 42) -> None:
    """Ajustează automat lățimea coloanelor pe baza conținutului celulelor."""
    # [STACKOVERFLOW] Pattern clasic openpyxl pentru Columns.AutoFit() (inexistent nativ în openpyxl)
    from openpyxl.utils import get_column_letter

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = cell.value
            if val is None or str(val).startswith("="):
                continue
            max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 11), max_width)


def export_filtered_excel_with_chart(
    df,
    path: str,
    x_col: str,
    y_col: str,
    extra_y_cols: list[str] | None = None,
    agg: str = "Fără agregare",
    chart_kind: str = "Line",
    trend_choice: str = "Auto (cel mai bun R²)",
    forward_periods: int = 3,
    cf_color_scale: bool = True,
    cf_data_bar: bool = True,
    cf_icon_set: bool = True,
    icon_p1: float = 33.0,
    icon_p2: float = 67.0,
    filter_notes: list[str] | None = None,
    report_title: str = "Raport Excel — Date, Grafic & Trend",
) -> dict:
    """Generează un fișier Excel (.xlsx) complet care conține PE ACEEAȘI FOAIE:
      1. Datele filtrate (opțional agregate pe X)
      2. Formule Excel dinamice (SUM, AVERAGE, MIN, MAX)
      3. Formatare condiționată (Color Scale, Data Bar, Icon Set cu praguri configurabile %)
      4. Grafic nativ Excel (LineChart / BarChart) legat la celulele reale de date
      5. Linie de trend nativă Excel + tabel comparativ R² & predicții viitoare
      6. A doua foaie cu toate rândurile brute filtrate
    """
    import pandas as pd

    try:
        from openpyxl import Workbook
        from openpyxl.chart import BarChart, LineChart, Reference
        from openpyxl.chart.trendline import Trendline
        from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, IconSetRule
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise ImportError("Exportul Excel necesită openpyxl: pip install openpyxl")

    if df.empty:
        raise ValueError("Nu există rânduri după aplicarea filtrelor.")
    if x_col not in df.columns or y_col not in df.columns:
        raise ValueError("Alege coloane valide pentru X și Y.")

    # Pregătim coloanele numerice Y (principală + opționale)
    y_cols = [y_col] + [c for c in (extra_y_cols or []) if c in df.columns and c != y_col]
    work = pd.DataFrame({x_col: df[x_col]})
    for c in y_cols:
        work[c] = pd.to_numeric(df[c], errors="coerce")
    work = work.dropna(subset=[y_col])
    if work.empty:
        raise ValueError(f"Coloana '{y_col}' nu conține valori numerice valide.")

    # Agregare opțională pe coloana X (ex. pe lună / județ / produs)
    if agg != "Fără agregare":
        agg_map = {"Sumă pe X": "sum", "Medie pe X": "mean", "Număr (Count) pe X": "count"}
        fn_name = agg_map.get(agg, "sum")
        work = work.groupby(x_col, as_index=False, sort=False)[y_cols].agg(fn_name)

    # Limităm tabelul graficului la 500 rânduri ca Excel să rămână rapid
    chart_df = work.head(500).reset_index(drop=True)
    n_rows = len(chart_df)
    n_cols = 1 + len(y_cols)

    # Evaluăm cele 5 modele de trend (R²) pe seria principală Y
    trend_results: list[dict] = []
    chosen_trend: dict | None = None
    if trend_choice != "Fără trend" and n_rows >= 3:
        try:
            trend_results = evaluate_trendlines(chart_df[y_col].values, forward=forward_periods)
            if trend_choice == "Auto (cel mai bun R²)":
                chosen_trend = trend_results[0]
            else:
                for tr in trend_results:
                    if tr["label"] == trend_choice:
                        chosen_trend = tr
                        break
                if chosen_trend is None and trend_results:
                    chosen_trend = trend_results[0]
        except Exception:
            trend_results = []
            chosen_trend = None

    # [BOILERPLATE] Creare workbook și stiluri standard openpyxl
    wb = Workbook()
    ws = wb.active
    ws.title = "Raport_Analitic"

    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    sub_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
    total_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Rândul 1: Titlu unit pe lățimea tabelului (ca în Ex. 4, Fig. 8-9 din Lab 4.1)
    end_col_letter = get_column_letter(max(n_cols, 4))
    ws.merge_cells(f"A1:{end_col_letter}1")
    ws["A1"] = report_title
    ws["A1"].font = Font(bold=True, size=13, color="FFFFFF")
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    # Rândul 2: Rezumat filtre aplicate
    ws.merge_cells(f"A2:{end_col_letter}2")
    flt_txt = "Filtre active: " + (", ".join(filter_notes) if filter_notes else "Fără filtre (toate datele)")
    ws["A2"] = f"{flt_txt}  |  {n_rows} rânduri"
    ws["A2"].font = Font(italic=True, size=9.5, color="1B365D")
    ws["A2"].fill = sub_fill

    # Rândul 4: Antetul tabelului de date
    header_row = 4
    headers = [str(x_col)] + [str(c) for c in y_cols]
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=c_idx, value=h)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    # Rândurile 5 .. 4+n_rows: Datele efective
    data_start = header_row + 1
    for r_i, row_vals in enumerate(chart_df.itertuples(index=False, name=None), start=data_start):
        for c_idx, val in enumerate(row_vals, start=1):
            # Convertim timestamp/numpy în tipuri native Python pentru openpyxl
            if hasattr(val, "to_pydatetime"):
                val = val.to_pydatetime().replace(tzinfo=None)
            elif hasattr(val, "item") and callable(val.item):
                val = val.item()
            cell = ws.cell(row=r_i, column=c_idx, value=val)
            cell.border = border
            if c_idx > 1 and isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
    data_end = data_start + n_rows - 1

    # Formule Excel dinamice sub tabel: TOTAL, MEDIE, MIN, MAX (ca în Ex. 4 & _gen.sau exp.rap.Excel)
    summary_specs = [("TOTAL", "SUM"), ("MEDIE", "AVERAGE"), ("MIN", "MIN"), ("MAX", "MAX")]
    for offset, (lbl, xl_fn) in enumerate(summary_specs, start=1):
        r_sum = data_end + offset
        c0 = ws.cell(row=r_sum, column=1, value=lbl)
        c0.font = Font(bold=True, color="1B365D")
        c0.fill = total_fill
        c0.border = border
        for c_idx in range(2, n_cols + 1):
            col_l = get_column_letter(c_idx)
            cf = ws.cell(row=r_sum, column=c_idx, value=f"={xl_fn}({col_l}{data_start}:{col_l}{data_end})")
            cf.font = Font(bold=True)
            cf.fill = total_fill
            cf.border = border
            cf.number_format = "#,##0.00"

    # Formatare condiționată pe coloana numerică principală Y (Tema Lab 4.1, Fig. 15A-15B)
    y_range = f"B{data_start}:B{data_end}"
    # [BOILERPLATE] Reguli de formatare condiționată openpyxl (ColorScale, DataBar, IconSet cu praguri %)
    if cf_color_scale:
        ws.conditional_formatting.add(
            y_range,
            ColorScaleRule(
                start_type="min", start_color="FFF2CC",
                mid_type="percentile", mid_value=50, mid_color="A9D08E",
                end_type="max", end_color="38761D",
            ),
        )
    if cf_data_bar:
        ws.conditional_formatting.add(
            y_range,
            DataBarRule(start_type="min", end_type="max", color="5B9BD5", showValue=True),
        )
    if cf_icon_set:
        p1 = max(1.0, min(98.0, float(icon_p1)))
        p2 = max(p1 + 1.0, min(99.0, float(icon_p2)))
        ws.conditional_formatting.add(
            y_range,
            IconSetRule(
                icon_style="3Symbols2",
                type="percent",
                values=[0, p1, p2],
                showValue=True,
                reverse=False,
            ),
        )

    # Grafic NATIV Excel plasat lângă date (Fig. 12 din Lab 4.1 & exemplul openpyxl.chart)
    chart_col_idx = n_cols + 2
    chart_anchor = f"{get_column_letter(chart_col_idx)}4"
    chart = LineChart() if chart_kind == "Line" else BarChart()
    chart.title = f"{y_col} — Evoluție / Comparație ({x_col})"
    chart.style = 10
    chart.y_axis.title = str(y_col)
    chart.x_axis.title = str(x_col)
    chart.width = 18
    chart.height = 11

    data_ref = Reference(ws, min_col=2, min_row=header_row, max_col=n_cols, max_row=data_end)
    cats_ref = Reference(ws, min_col=1, min_row=data_start, max_row=data_end)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    # Atașăm linia de trend nativă Excel pe prima serie (exact ca Trendlines.Add din Lab 4.1!)
    if chosen_trend is not None and chart.series:
        tl_kwargs = {
            "trendlineType": chosen_trend["xl_type"],
            "dispRSqr": True,
            "dispEq": True,
        }
        if chosen_trend["xl_type"] == "poly" and chosen_trend["order"]:
            tl_kwargs["order"] = int(chosen_trend["order"])
        if forward_periods and int(forward_periods) > 0:
            tl_kwargs["forward"] = float(forward_periods)
        chart.series[0].trendline = Trendline(**tl_kwargs)

    ws.add_chart(chart, chart_anchor)

    # Sub grafic: tabel comparativ R² pentru toate funcțiile testate + predicția pentru perioadele viitoare
    if trend_results:
        tr_row = 27
        c_title = ws.cell(row=tr_row, column=chart_col_idx, value="Analiză Comparativă Trendlines (R² — Sugestie Automată)")
        c_title.font = Font(bold=True, size=11, color="1B365D")
        tr_headers = ["Model Trend", "R²", "Ecuație estimată", "Recomandare"]
        for i, h in enumerate(tr_headers):
            hc = ws.cell(row=tr_row + 1, column=chart_col_idx + i, value=h)
            hc.font = Font(bold=True, color="FFFFFF", size=9.5)
            hc.fill = navy_fill
            hc.border = border
        for idx, tr in enumerate(trend_results, start=tr_row + 2):
            is_best = idx == tr_row + 2
            vals = [tr["label"], round(tr["r2"], 4), tr["equation"], "★ CEL MAI BUN R²" if is_best else ""]
            for i, v in enumerate(vals):
                cc = ws.cell(row=idx, column=chart_col_idx + i, value=v)
                cc.border = border
                if is_best:
                    cc.font = Font(bold=True, color="1B5E20")
                    cc.fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")

        # Tabel predicții viitoare pentru modelul ales
        if chosen_trend and chosen_trend["forecast"]:
            fc_start = tr_row + len(trend_results) + 4
            ws.cell(
                row=fc_start, column=chart_col_idx,
                value=f"Predicții ({chosen_trend['label']}, R²={chosen_trend['r2']:.4f})",
            ).font = Font(bold=True, size=10.5, color="1B365D")
            for i, h in enumerate(("Perioadă viitoare", "Valoare prezisă")):
                hc = ws.cell(row=fc_start + 1, column=chart_col_idx + i, value=h)
                hc.font = Font(bold=True, color="FFFFFF", size=9.5)
                hc.fill = navy_fill
                hc.border = border
            for k, fv in enumerate(chosen_trend["forecast"], start=1):
                r_fc = fc_start + 1 + k
                c_p = ws.cell(row=r_fc, column=chart_col_idx, value=f"+{k} (t={n_rows + k})")
                c_v = ws.cell(row=r_fc, column=chart_col_idx + 1, value=round(float(fv), 2))
                c_p.border = border
                c_v.border = border
                c_v.number_format = "#,##0.00"

    ws.freeze_panes = f"A{data_start}"
    _autofit_openpyxl_columns(ws)

    # Foaia 2: Datele brute filtrate complet (toate coloanele originale)
    ws_raw = wb.create_sheet("Date_Filtrate_Brute")
    raw_headers = [str(c) for c in df.columns]
    ws_raw.append(raw_headers)
    for c_idx in range(1, len(raw_headers) + 1):
        hc = ws_raw.cell(row=1, column=c_idx)
        hc.font = Font(bold=True, color="FFFFFF", size=10)
        hc.fill = navy_fill
    for row_vals in df.itertuples(index=False, name=None):
        clean_row = []
        for v in row_vals:
            if pd.isna(v):
                v = None
            elif hasattr(v, "to_pydatetime"):
                v = v.to_pydatetime().replace(tzinfo=None)
            elif hasattr(v, "item") and callable(v.item):
                v = v.item()
            clean_row.append(v)
        ws_raw.append(clean_row)
    ws_raw.freeze_panes = "A2"
    ws_raw.auto_filter.ref = f"A1:{get_column_letter(max(1, len(raw_headers)))}{len(df) + 1}"
    _autofit_openpyxl_columns(ws_raw)

    # Protecție la eroare dacă fișierul .xlsx este deja deschis în Excel (Ex. 3 din Lab 4.1!)
    try:
        wb.save(path)
    except PermissionError:
        raise PermissionError(
            f"Nu s-a putut salva fișierul '{os.path.basename(path)}'. "
            "Este probabil deja deschis în Excel — închide-l și încearcă din nou!"
        )

    return {
        "rows_exported": n_rows,
        "best_trend": trend_results[0] if trend_results else None,
        "chosen_trend": chosen_trend,
        "all_trends": trend_results,
    }


# ---------------------------------------------------------------------------
# 5. Export "Date pe Hartă" (Cartodiagrame + Grafic + Tabel Date în HTML)
#    (Lab 4.3 & exemplul harta_venituri_vanzari_SizePie-HeatMap(update).py)
# ---------------------------------------------------------------------------

def guess_geo_columns(df) -> dict[str, str]:
    """Detectează automat coloanele geografice (city, county, lat, lon, label) dintr-un DataFrame."""
    cols = [str(c) for c in df.columns]
    low = {c: c.lower() for c in cols}

    def pick(words):
        for w in words:
            for c in cols:
                if w in low[c]:
                    return c
        return ""

    out = {}
    for key, words in (
        ("lat", ["latitude", "lat"]),
        ("lon", ["longitude", "lon", "lng"]),
        ("city", ["city", "oras", "localitate", "municipiu", "town"]),
        ("county", ["county", "judet", "region", "regiune", "state", "province"]),
        ("label", ["firma", "company", "name", "nume", "store", "product", "customer"]),
    ):
        found = pick(words)
        if found:
            out[key] = found
    return out


def geocode_locations(df, city_col: str | None, county_col: str | None,
                      country: str = "Romania", lat_col: str | None = None,
                      lon_col: str | None = None):
    """Atașează coloanele `lat` și `lon` pe DataFrame folosind:
      1) Coloanele lat/lon existente (dacă sunt mapate)
      2) Cache-ul local RO_GEO_CACHE (instant, funcționează și offline pentru L.csv)
      3) Geocodare Nominatim prin geopy + RateLimiter (exact ca în exemplul de laborator)
    """
    import pandas as pd

    out = df.copy()
    if lat_col and lon_col and lat_col in out.columns and lon_col in out.columns:
        out["lat"] = pd.to_numeric(out[lat_col], errors="coerce")
        out["lon"] = pd.to_numeric(out[lon_col], errors="coerce")
        return out.dropna(subset=["lat", "lon"]).reset_index(drop=True), []

    if not city_col and not county_col:
        raise ValueError("Selectează cel puțin o coloană de Oraș sau Județ/Regiune (sau lat/lon).")

    geocoder = None
    missing_places: list[str] = []

    def _get_nominatim():
        nonlocal geocoder
        if geocoder is None:
            try:
                # [BOILERPLATE] Configurare Nominatim + RateLimiter (1 req/sec) conform politicii OpenStreetMap
                from geopy.geocoders import Nominatim
                from geopy.extra.rate_limiter import RateLimiter
            except ImportError:
                return None
            geolocator = Nominatim(user_agent="data_helper_sad_georef", timeout=10)
            geocoder = RateLimiter(geolocator.geocode, min_delay_seconds=1.0, swallow_exceptions=True)
        return geocoder

    def lookup(city_val, county_val):
        c_str = "" if pd.isna(city_val) else str(city_val).strip()
        j_str = "" if pd.isna(county_val) else str(county_val).strip()
        parts = [p for p in (c_str, j_str, country.strip()) if p]
        query = ", ".join(parts)
        if not query:
            return (None, None)

        # 1. Verificăm cache-ul de sesiune
        if query in _SESSION_GEO_CACHE:
            return _SESSION_GEO_CACHE[query]

        # 2. Verificăm cache-ul local rapid (orașe & regiuni din România)
        for cand in (c_str, f"{c_str}, {j_str}", j_str):
            norm = _normalize_geo_key(cand)
            if norm in RO_GEO_CACHE:
                _SESSION_GEO_CACHE[query] = RO_GEO_CACHE[norm]
                return RO_GEO_CACHE[norm]

        # 3. Apelăm Nominatim prin geopy (exact ca în exemplul profesorului)
        fn = _get_nominatim()
        if fn is not None:
            loc = fn(query)
            if loc is None and c_str:
                loc = fn(f"{c_str}, {country.strip()}" if country.strip() else c_str)
            if loc is not None:
                coords = (float(loc.latitude), float(loc.longitude))
                _SESSION_GEO_CACHE[query] = coords
                return coords

        _SESSION_GEO_CACHE[query] = (None, None)
        missing_places.append(query)
        return (None, None)

    lats, lons = [], []
    for _, row in out.iterrows():
        cv = row[city_col] if (city_col and city_col in out.columns) else None
        jv = row[county_col] if (county_col and county_col in out.columns) else None
        la, lo = lookup(cv, jv)
        lats.append(la)
        lons.append(lo)

    out["lat"] = lats
    out["lon"] = lons
    valid = out.dropna(subset=["lat", "lon"]).reset_index(drop=True)
    return valid, sorted(set(missing_places))


# Contur simplificat al graniței României (lat, lon) pentru previzualizarea rapidă pe hartă în Tkinter
# (fără dependențe GIS grele precum geopandas/shapefile)
RO_BORDER: list[tuple[float, float]] = [
    (47.95, 22.88), (48.20, 23.70), (47.95, 25.00), (48.25, 26.70), (47.80, 27.25),
    (47.20, 27.80), (46.55, 28.20), (45.80, 28.10), (45.45, 28.25), (45.25, 29.65),
    (44.85, 29.60), (44.40, 28.80), (43.75, 28.58), (44.05, 27.25), (43.80, 25.95),
    (43.70, 24.45), (43.95, 22.90), (44.65, 22.45), (44.75, 21.40), (45.30, 20.80),
    (46.15, 20.26), (46.75, 21.15), (47.30, 21.75), (47.95, 22.88),
]


def prepare_map_data(
    df,
    city_col: str | None,
    county_col: str | None,
    value_col: str,
    label_col: str | None = None,
    extra_cols: list[str] | None = None,
    agg_mode: str = "Fără agregare (puncte)",
    country: str = "Romania",
    lat_col: str | None = None,
    lon_col: str | None = None,
    route_start: str = "",
    route_stop: str = "",
) -> dict:
    """Pregătește datele geocodate și agregate pentru hartă — folosit identic de Preview și de Export."""
    import pandas as pd

    if df.empty:
        raise ValueError("Nu există date după filtrare.")

    # Geocodare localități (cache local + Nominatim)
    geo_df, missing = geocode_locations(
        df, city_col, county_col, country=country, lat_col=lat_col, lon_col=lon_col
    )
    if geo_df.empty:
        raise ValueError(
            "Nu s-au găsit coordonate valide pentru nicio localitate. "
            "Verifică coloanele de Oraș/Județ sau instalează geopy (pip install geopy)."
        )

    # Coloane numerice de inclus în hover, tabel și graficul comparativ
    num_cols = [c for c in ([value_col] + (extra_cols or [])) if c and c in geo_df.columns]
    for c in num_cols:
        geo_df[c] = pd.to_numeric(geo_df[c], errors="coerce")

    # Agregare opțională pe Județ/Regiune (exact ca Lab 4.3: Average / Sum / Count pe județ!)
    group_col = county_col if (county_col and county_col in geo_df.columns) else city_col
    plot_df = geo_df.copy()
    metric_col = value_col

    if agg_mode != "Fără agregare (puncte)" and group_col:
        if agg_mode == "Număr înregistrări (Count)":
            metric_col = "Numar_inregistrari"
            plot_df = (
                geo_df.groupby(group_col, as_index=False)
                .agg(lat=("lat", "mean"), lon=("lon", "mean"), Numar_inregistrari=(group_col, "count"))
            )
            num_cols = [metric_col]
        else:
            fn = "mean" if "Medie" in agg_mode else "sum"
            agg_dict = {"lat": "mean", "lon": "mean"}
            for c in num_cols:
                agg_dict[c] = fn
            plot_df = geo_df.groupby(group_col, as_index=False).agg(agg_dict)
        hover_name_col = group_col
    else:
        hover_name_col = label_col if (label_col and label_col in plot_df.columns) else (city_col or group_col)

    plot_df = plot_df.dropna(subset=[metric_col]).reset_index(drop=True)
    if plot_df.empty:
        raise ValueError(f"Coloana '{metric_col}' nu are valori numerice valide.")

    # Calcul opțional rută și distanță în km între două localități (Lab 4.3 Ex. 3)
    route_info = None
    place_col = city_col if (city_col and city_col in geo_df.columns) else group_col
    if route_start and route_stop and route_start != route_stop and place_col:
        r1 = geo_df[geo_df[place_col].astype(str) == route_start]
        r2 = geo_df[geo_df[place_col].astype(str) == route_stop]
        if not r1.empty and not r2.empty:
            la1, lo1 = float(r1["lat"].iloc[0]), float(r1["lon"].iloc[0])
            la2, lo2 = float(r2["lat"].iloc[0]), float(r2["lon"].iloc[0])
            route_info = {
                "start": route_start,
                "stop": route_stop,
                "lat1": la1,
                "lon1": lo1,
                "lat2": la2,
                "lon2": lo2,
                "km": haversine_km(la1, lo1, la2, lo2),
            }

    return {
        "plot_df": plot_df,
        "geo_df": geo_df,
        "metric_col": metric_col,
        "num_cols": num_cols,
        "hover_name_col": hover_name_col,
        "missing": missing,
        "route_info": route_info,
        "agg_mode": agg_mode,
    }


def render_map_preview_figure(fig, map_data: dict, title: str = "Previzualizare Hartă") -> None:
    """Desenează previzualizarea hărții (bule Viridis + contur România + etichete + rută) pe o figură Matplotlib."""
    import numpy as np

    plot_df = map_data["plot_df"]
    metric_col = map_data["metric_col"]
    lbl_col = map_data["hover_name_col"]
    route_info = map_data["route_info"]

    fig.clear()
    ax = fig.add_subplot(111)
    ax.set_facecolor("#EEF4FA")

    lats = plot_df["lat"].astype(float).values
    lons = plot_df["lon"].astype(float).values
    vals = plot_df[metric_col].astype(float).values

    # Dacă punctele cad în zona României, desenăm conturul simplificat al țării ca reper vizual
    in_romania = (lats.min() >= 43.0 and lats.max() <= 49.0 and lons.min() >= 19.5 and lons.max() <= 30.5)
    if in_romania:
        b_lat = [p[0] for p in RO_BORDER]
        b_lon = [p[1] for p in RO_BORDER]
        ax.fill(b_lon, b_lat, facecolor="#FAF8F0", edgecolor="#7B8D9E", linewidth=1.2, zorder=1)

    # Normalizăm dimensiunea bulelor între 80 și 900 pt² (vizibil, fără suprapunere excesivă)
    vmin, vmax = float(np.min(vals)), float(np.max(vals))
    if vmax > vmin:
        sizes = 90.0 + ((vals - vmin) / (vmax - vmin)) * 820.0
    else:
        sizes = np.full(len(vals), 320.0)

    sc = ax.scatter(
        lons, lats,
        s=sizes, c=vals, cmap="viridis",
        alpha=0.82, edgecolors="#1B365D", linewidths=0.8, zorder=3,
    )
    cbar = fig.colorbar(sc, ax=ax, pad=0.02, fraction=0.04)
    cbar.set_label(str(metric_col), fontsize=8.5)

    # Etichete lângă cele mai importante 18 puncte (evităm aglomerarea la seturi foarte mari)
    top_idx = np.argsort(vals)[::-1][:18]
    for i in top_idx:
        name = str(plot_df[lbl_col].iloc[i])[:22] if lbl_col in plot_df.columns else ""
        if name:
            ax.annotate(
                name, (lons[i], lats[i]),
                xytext=(5, 4), textcoords="offset points",
                fontsize=7.5, color="#1F2933", weight="semibold", zorder=5,
            )

    # Trasăm linia rutei + distanța în km dacă a fost selectată
    if route_info:
        ax.plot(
            [route_info["lon1"], route_info["lon2"]],
            [route_info["lat1"], route_info["lat2"]],
            color="#D9534F", linestyle="--", linewidth=2.2, zorder=4,
            label=f"Rută: {route_info['start']} → {route_info['stop']} ({route_info['km']:.1f} km)",
        )
        mid_lon = (route_info["lon1"] + route_info["lon2"]) / 2.0
        mid_lat = (route_info["lat1"] + route_info["lat2"]) / 2.0
        ax.text(
            mid_lon, mid_lat, f"{route_info['km']:.1f} km",
            fontsize=8, fontweight="bold", color="#B71C1C",
            bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#D9534F", alpha=0.9),
            ha="center", va="center", zorder=6,
        )
        ax.legend(loc="lower left", fontsize=8)

    # [STACKOVERFLOW] Corecție aspect ratio lat/lon (1 / cos(lat_mediu)) ca harta să nu apară turtită
    mean_lat = float(np.mean(lats))
    ax.set_aspect(1.0 / max(0.2, math.cos(math.radians(mean_lat))))
    ax.set_xlabel("Longitudine (°E)", fontsize=8.5)
    ax.set_ylabel("Latitudine (°N)", fontsize=8.5)
    ax.set_title(title, fontsize=10.5, fontweight="bold", color="#1B365D")
    ax.grid(True, linestyle=":", alpha=0.45, zorder=0)
    fig.tight_layout()


# Paleta Viridis (10 opriri standard) pentru colorarea bulelor pe harta interactivă Leaflet (fără WebGL)
_VIRIDIS_STOPS: list[tuple[int, int, int]] = [
    (68, 1, 84), (72, 40, 120), (62, 73, 137), (49, 104, 142), (38, 130, 142),
    (31, 158, 137), (53, 183, 121), (110, 206, 88), (181, 222, 43), (253, 231, 37),
]


def _viridis_hex(t: float) -> str:
    """Interpolează liniar o valoare t în [0, 1] pe paleta de culori Viridis și returnează cod HEX."""
    # [STACKOVERFLOW] Interpolare RGB pe o listă de opriri de culoare (colormap manual fără matplotlib)
    t = max(0.0, min(1.0, float(t)))
    pos = t * (len(_VIRIDIS_STOPS) - 1)
    i0 = int(pos)
    i1 = min(i0 + 1, len(_VIRIDIS_STOPS) - 1)
    frac = pos - i0
    c0, c1 = _VIRIDIS_STOPS[i0], _VIRIDIS_STOPS[i1]
    r = int(round(c0[0] + (c1[0] - c0[0]) * frac))
    g = int(round(c0[1] + (c1[1] - c0[1]) * frac))
    b = int(round(c0[2] + (c1[2] - c0[2]) * frac))
    return f"#{r:02x}{g:02x}{b:02x}"


def export_data_on_map(
    df,
    html_path: str,
    city_col: str | None,
    county_col: str | None,
    value_col: str,
    label_col: str | None = None,
    extra_cols: list[str] | None = None,
    agg_mode: str = "Fără agregare (puncte)",
    country: str = "Romania",
    lat_col: str | None = None,
    lon_col: str | None = None,
    route_start: str = "",
    route_stop: str = "",
    filter_notes: list[str] | None = None,
    title: str = "Hartă Interactivă — Date Geografice",
    open_in_browser: bool = True,
    prepared: dict | None = None,
) -> dict:
    """Generează un fișier HTML interactiv care conține ATÂT harta + grafic comparativ CÂT ȘI tabelul de date:
      - Hartă interactivă Leaflet cu fundal Esri World Street Map + OpenStreetMap (NU necesită WebGL!)
      - Bule proporționale colorate Viridis + o singură bară de legendă (colorbar) + tooltip/popup complet
      - Linie opțională de rută + distanță (km) între 2 localități (Lab 4.3 Ex. 3)
      - Grafic comparativ (bare grupate pe indicatori) generat în Plotly SVG (nu necesită WebGL)
      - Tabelul complet cu datele filtrate + coordonate (lat, lon) sub hartă
    """
    import json
    import pandas as pd

    map_data = prepared or prepare_map_data(
        df, city_col, county_col, value_col,
        label_col=label_col, extra_cols=extra_cols, agg_mode=agg_mode,
        country=country, lat_col=lat_col, lon_col=lon_col,
        route_start=route_start, route_stop=route_stop,
    )
    plot_df = map_data["plot_df"].copy()
    metric_col = map_data["metric_col"]
    num_cols = map_data["num_cols"]
    hover_name_col = map_data["hover_name_col"]
    missing = map_data["missing"]
    route_info = map_data["route_info"]

    vmin = float(plot_df[metric_col].min())
    vmax = float(plot_df[metric_col].max())

    # Pregătim punctele JSON pentru harta interactivă Leaflet (funcționează 100% fără WebGL!)
    map_points = []
    for _, row in plot_df.iterrows():
        val = float(row[metric_col])
        t = (val - vmin) / (vmax - vmin) if vmax > vmin else 0.7
        radius = round(10.0 + t * 24.0, 1)
        color = _viridis_hex(t)
        name = str(row[hover_name_col]) if hover_name_col in plot_df.columns else ""
        details = []
        for c in num_cols:
            v = row[c]
            v_str = f"{float(v):,.2f}" if pd.notna(v) else "-"
            details.append(f"<b>{_html.escape(str(c))}:</b> {v_str}")
        popup_html = (
            f"<div style='font-size:13px; line-height:1.45;'>"
            f"<div style='font-size:14px; font-weight:700; color:#1b365d; margin-bottom:4px;'>"
            f"{_html.escape(name)}</div>"
            + "<br>".join(details)
            + f"<br><span style='color:#627d98; font-size:11px;'>"
              f"lat={float(row['lat']):.4f}, lon={float(row['lon']):.4f}</span></div>"
        )
        map_points.append({
            "lat": float(row["lat"]),
            "lon": float(row["lon"]),
            "radius": radius,
            "color": color,
            "name": name,
            "val_str": f"{val:,.2f}",
            "popup": popup_html,
        })

    route_km = route_info["km"] if route_info else None
    route_json = json.dumps(route_info, ensure_ascii=False) if route_info else "null"
    points_json = json.dumps(map_points, ensure_ascii=False)

    # Grafic comparativ DOAR pe indicatorul ales (evită amestecarea coloanelor cu unități/scale incomparabile,
    # ex. Sales vs Price vs Quantity; celelalte coloane rămân vizibile în popup-ul hărții și în tabelul de jos)
    bar_df = plot_df.sort_values(metric_col, ascending=False).head(20)
    x_lbl = hover_name_col if hover_name_col in bar_df.columns else bar_df.columns[0]
    bar_div = ""
    try:
        import plotly.express as px

        fig_bar = px.bar(
            bar_df,
            x=x_lbl,
            y=metric_col,
            color=metric_col,
            color_continuous_scale="Viridis",
            text_auto=".2s",
            title=f"{metric_col} pe {x_lbl} (Top {len(bar_df)})",
        )
        fig_bar.update_layout(
            height=380,
            coloraxis_showscale=False,
            margin=dict(l=40, r=20, t=48, b=60),
        )
        fig_bar.update_traces(textposition="outside", cliponaxis=False)
        bar_div = fig_bar.to_html(full_html=False, include_plotlyjs=True)
    except ImportError:
        bar_div = "<p class='meta'>Instalează <code>plotly</code> pentru graficul comparativ interactiv.</p>"

    # Imagine statică de rezervă (doar dacă Leaflet nu se poate încărca offline — ascunsă automat când Leaflet pornește)
    offline_fallback_b64 = ""
    try:
        import base64
        import io
        from matplotlib.backends.backend_agg import FigureCanvasAgg
        from matplotlib.figure import Figure

        fb_fig = Figure(figsize=(9.5, 5.2), dpi=130, facecolor="white")
        FigureCanvasAgg(fb_fig)
        render_map_preview_figure(fb_fig, map_data, title=title)
        buf = io.BytesIO()
        fb_fig.savefig(buf, format="png", dpi=130, bbox_inches="tight", facecolor="white")
        offline_fallback_b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    except Exception:
        pass

    # Tabel HTML complet cu datele filtrate + coordonate (lat, lon)
    display_cols = list(plot_df.columns)
    ths = "".join(f"<th>{_html.escape(str(c))}</th>" for c in display_cols)
    trs = []
    for row in plot_df[display_cols].itertuples(index=False, name=None):
        tds = []
        for val in row:
            if isinstance(val, float):
                s = f"{val:,.2f}"
            else:
                s = "" if pd.isna(val) else str(val)
            tds.append(f"<td>{_html.escape(s)}</td>")
        trs.append(f"<tr>{''.join(tds)}</tr>")

    flt_banner = ", ".join(filter_notes) if filter_notes else "Fără filtre (toate datele)"
    route_html = (
        f"<div class='badge'>Distanță directă <b>{_html.escape(route_info['start'])} → {_html.escape(route_info['stop'])}</b>: "
        f"<b>{route_km:,.1f} km</b></div>"
        if route_info is not None else ""
    )
    miss_html = (
        f"<div class='warn'>Localități fără coordonate ({len(missing)}): {_html.escape(', '.join(missing[:10]))}</div>"
        if missing else ""
    )

    vmid = (vmin + vmax) / 2.0
    offline_img_tag = (
        f"<img src='data:image/png;base64,{offline_fallback_b64}' "
        "style='max-width:100%; border:1px solid #d9e2ec; border-radius:6px;'>"
        if offline_fallback_b64 else ""
    )

    # [BOILERPLATE] Template HTML + Leaflet (Esri World Street Map + OpenStreetMap, zero WebGL) + Grafic + Tabel Date
    full_html = f"""<!DOCTYPE html>
<html lang="ro">
<head>
<meta charset="utf-8">
<title>{_html.escape(title)}</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
         background: #f4f6f9; color: #1f2933; margin: 0; padding: 20px; }}
  .wrap {{ max-width: 1280px; margin: 0 auto; background: #fff; padding: 24px 28px;
           border-radius: 10px; box-shadow: 0 2px 12px rgba(0,0,0,0.08); }}
  h1 {{ margin: 0 0 6px 0; color: #1b365d; font-size: 1.55rem; }}
  h2 {{ color: #2b5b84; margin-top: 28px; border-bottom: 2px solid #e4ebf2; padding-bottom: 4px; }}
  .meta {{ color: #5a6772; font-size: 0.9rem; margin-bottom: 14px; }}
  .badge {{ display: inline-block; background: #e8f5e9; border: 1px solid #a5d6a7; color: #1b5e20;
            padding: 6px 12px; border-radius: 6px; margin-bottom: 12px; font-size: 0.92rem; }}
  .warn {{ background: #fff8eb; border-left: 4px solid #d97706; padding: 8px 12px; margin-bottom: 12px; font-size: 0.88rem; }}
  .map-layout {{ display: flex; gap: 14px; align-items: stretch; margin-bottom: 10px; }}
  #leaflet-map {{ flex: 1; height: 560px; border: 1px solid #d9e2ec; border-radius: 8px; background: #eef4fa; }}
  .colorbar-box {{ width: 92px; display: flex; flex-direction: column; align-items: center;
                   padding: 10px 6px; background: #f8fafc; border: 1px solid #d9e2ec; border-radius: 8px; }}
  .cb-title {{ font-size: 0.8rem; font-weight: 700; color: #1b365d; text-align: center;
               margin-bottom: 8px; word-break: break-word; }}
  .cb-body {{ flex: 1; display: flex; align-items: stretch; gap: 6px; }}
  .cb-grad {{ width: 18px; border-radius: 4px; border: 1px solid #cbd5e1;
              background: linear-gradient(to top, #440154, #482878, #3e4989, #31688e, #26828e, #1f9e89, #35b779, #6ece58, #b5de2b, #fde725); }}
  .cb-ticks {{ display: flex; flex-direction: column; justify-content: space-between;
               font-size: 0.74rem; color: #334e68; font-weight: 600; }}
  .tbl-wrap {{ overflow-x: auto; margin-top: 10px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 0.88rem; }}
  th {{ background: #1b365d; color: #fff; text-align: left; padding: 8px 10px; }}
  td {{ border-bottom: 1px solid #d9e2ec; padding: 7px 10px; }}
  tr:nth-child(even) td {{ background: #f8fafc; }}
</style>
</head>
<body>
<div class="wrap">
  <h1>{_html.escape(title)}</h1>
  <div class="meta">Filtre: {_html.escape(flt_banner)} &nbsp;|&nbsp; Mod: {_html.escape(agg_mode)} &nbsp;|&nbsp; Puncte pe hartă: {len(plot_df)}</div>
  {route_html}
  {miss_html}

  <div id="map-wrapper" class="map-layout">
    <div id="leaflet-map"></div>
    <div class="colorbar-box">
      <div class="cb-title">{_html.escape(str(metric_col))}</div>
      <div class="cb-body">
        <div class="cb-grad"></div>
        <div class="cb-ticks">
          <span>{vmax:,.0f}</span>
          <span>{vmid:,.0f}</span>
          <span>{vmin:,.0f}</span>
        </div>
      </div>
    </div>
  </div>

  <div id="offline-fallback" style="display:none; text-align:center; margin:10px 0;">
    <div class="warn">Nu s-a putut încărca harta interactivă online (mod offline). Se afișează harta statică:</div>
    {offline_img_tag}
  </div>

  <h2>Grafic Comparativ</h2>
  {bar_div}
  <h2>Datele Exportate ({len(plot_df)} rânduri)</h2>
  <div class="tbl-wrap">
    <table><thead><tr>{ths}</tr></thead><tbody>{''.join(trs)}</tbody></table>
  </div>
</div>

<script>
// [BOILERPLATE] Inițializare hartă interactivă Leaflet cu fundal Esri World Street Map (fără WebGL și fără API key)
(function() {{
  if (typeof L === "undefined") {{
    document.getElementById("map-wrapper").style.display = "none";
    document.getElementById("offline-fallback").style.display = "block";
    return;
  }}
  var points = {points_json};
  var route = {route_json};

  var esri = L.tileLayer(
    "https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{{z}}/{{y}}/{{x}}",
    {{ attribution: "Tiles &copy; Esri", maxZoom: 18 }}
  );
  var osm = L.tileLayer(
    "https://{{s}}.tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png",
    {{ attribution: "&copy; OpenStreetMap contributors", maxZoom: 18 }}
  );

  var map = L.map("leaflet-map", {{ layers: [esri], zoomControl: true }});
  L.control.layers({{ "Esri World Street Map": esri, "OpenStreetMap": osm }}).addTo(map);

  var bounds = [];
  points.forEach(function(p) {{
    bounds.push([p.lat, p.lon]);
    var marker = L.circleMarker([p.lat, p.lon], {{
      radius: p.radius,
      fillColor: p.color,
      color: "#1b365d",
      weight: 1.5,
      opacity: 0.9,
      fillOpacity: 0.80
    }}).addTo(map);
    marker.bindTooltip("<b>" + p.name + "</b>: " + p.val_str, {{ direction: "top" }});
    marker.bindPopup(p.popup);
  }});

  if (route) {{
    var line = L.polyline([[route.lat1, route.lon1], [route.lat2, route.lon2]], {{
      color: "#d9534f", weight: 3.5, dashArray: "8, 6"
    }}).addTo(map);
    line.bindTooltip(route.start + " → " + route.stop + ": " + route.km.toFixed(1) + " km", {{ permanent: true, direction: "center" }});
    bounds.push([route.lat1, route.lon1], [route.lat2, route.lon2]);
  }}

  if (bounds.length === 1) {{
    map.setView(bounds[0], 8);
  }} else if (bounds.length > 1) {{
    map.fitBounds(bounds, {{ padding: [55, 55], maxZoom: 9 }});
  }} else {{
    map.setView([45.9, 25.0], 6);
  }}
}})();
</script>
</body>
</html>"""

    with open(html_path, "w", encoding="utf-8") as fh:
        fh.write(full_html)

    url = serve_and_open_html(html_path) if open_in_browser else ""
    return {
        "points": len(plot_df),
        "missing": missing,
        "route_km": route_km,
        "url": url,
    }
