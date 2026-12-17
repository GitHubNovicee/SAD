"""Export engines and AI report builder for Data Helper.

Core exports (HTML, Markdown, CSV, TSV, JSON, SQLite, Matplotlib multi-page PDF)
work with zero extra dependencies beyond pandas & matplotlib.
Optional rich document formats (lazy-imported):
  - Excel (.xlsx):      pip install openpyxl pillow
  - Rich PDF (.pdf):    pip install reportlab   (falls back to matplotlib PdfPages if missing)
  - Word (.docx):       pip install python-docx
  - PowerPoint (.pptx): pip install python-pptx
"""

from __future__ import annotations

import base64
from dataclasses import dataclass, field
import datetime as _dt
import html as _html
import io
import json
import os
import re
import sqlite3
import struct
import textwrap
import urllib.error
import urllib.request


# ---------------------------------------------------------------------------
# Data structures
# ---------------------------------------------------------------------------

@dataclass
class ChartItem:
    chart_id: str          # e.g. "CHART_1"
    title: str             # Human-readable title
    source: str            # e.g. "Pinned", "Time Series", "Auto-overview"
    png_bytes: bytes       # Rendered high-DPI PNG bytes
    caption: str = ""      # Optional explanatory caption


@dataclass
class TableItem:
    name: str              # Short identifier / Excel sheet name
    title: str             # Full section title
    headers: list[str]
    rows: list[list[str]]
    df: object = None      # Original pandas DataFrame (optional)
    note: str = ""


@dataclass
class ReportBundle:
    title: str
    subtitle: str
    generated_at: str
    filename: str
    metadata: list[tuple[str, str]] = field(default_factory=list)
    ai_narrative: str = ""
    insights: list[str] = field(default_factory=list)
    sections: list[tuple[str, str]] = field(default_factory=list)
    tables: list[TableItem] = field(default_factory=list)
    charts: list[ChartItem] = field(default_factory=list)
    raw_df: object = None


# ---------------------------------------------------------------------------
# Helpers: formatting, DataFrame conversion, Ollama model discovery
# ---------------------------------------------------------------------------

def sanitize_filename(name: str, fallback: str = "chart") -> str:
    clean = re.sub(r"[^\w\-. ]+", "_", str(name)).strip().replace(" ", "_")
    clean = re.sub(r"_+", "_", clean).strip("._")
    return clean[:80] or fallback


def sanitize_sheet_name(name: str, used: set[str]) -> str:
    clean = re.sub(r"[\[\]:*?/\\]", "_", str(name)).strip() or "Sheet"
    clean = clean[:31]
    base = clean
    idx = 2
    while clean.lower() in used:
        suffix = f"_{idx}"
        clean = base[: 31 - len(suffix)] + suffix
        idx += 1
    used.add(clean.lower())
    return clean


def format_cell(val) -> str:
    if val is None:
        return ""
    try:
        import pandas as pd
        if pd.isna(val):
            return ""
    except Exception:
        pass
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, (int,)):
        return f"{val:,}"
    if isinstance(val, float):
        if abs(val) >= 1000:
            return f"{val:,.2f}"
        if abs(val) >= 1 or val == 0:
            return f"{val:.2f}"
        return f"{val:.4g}"
    s = str(val)
    return s if len(s) <= 80 else s[:77] + "..."


def df_to_table_item(df, name: str, title: str, include_index: bool = False,
                     max_rows: int = 50, note: str = "") -> TableItem:
    """Convert a pandas DataFrame into a display-ready TableItem."""
    orig_len = len(df)
    sub = df.head(max_rows)
    if include_index:
        idx_name = str(sub.index.name) if sub.index.name is not None else "Group"
        headers = [idx_name] + [str(c) for c in sub.columns]
        rows = [
            [format_cell(idx)] + [format_cell(v) for v in row]
            for idx, row in zip(sub.index, sub.itertuples(index=False, name=None))
        ]
    else:
        headers = [str(c) for c in sub.columns]
        rows = [
            [format_cell(v) for v in row]
            for row in sub.itertuples(index=False, name=None)
        ]
    full_note = note
    if orig_len > max_rows:
        trunc = f"Showing first {max_rows:,} of {orig_len:,} rows."
        full_note = f"{full_note}  {trunc}".strip() if full_note else trunc
    return TableItem(name=name, title=title, headers=headers, rows=rows, df=df, note=full_note)


def fetch_ollama_models(url: str, timeout: float = 5.0) -> list[str]:
    """Query local Ollama /api/tags endpoint and return sorted installed model names."""
    base = url.strip().rstrip("/")
    if base.endswith("/api/chat"):
        base = base[: -len("/api/chat")]
    elif base.endswith("/v1"):
        base = base[: -len("/v1")]
    endpoint = base + "/api/tags"
    req = urllib.request.Request(endpoint, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"HTTP {e.code} from {endpoint}")
    except urllib.error.URLError as e:
        raise RuntimeError(f"Can't reach Ollama at {endpoint}: {e.reason}")
    models = [m.get("name", "") for m in data.get("models", []) if m.get("name")]
    return sorted(set(models))


def check_export_capabilities() -> dict[str, bool]:
    """Return availability map of optional export libraries."""
    caps = {}
    for key, mod in (
        ("openpyxl", "openpyxl"),
        ("reportlab", "reportlab"),
        ("docx", "docx"),
        ("pptx", "pptx"),
        ("pillow", "PIL"),
    ):
        try:
            __import__(mod)
            caps[key] = True
        except ImportError:
            caps[key] = False
    return caps


# ---------------------------------------------------------------------------
# Chart rendering & Auto-overview chart generation
# ---------------------------------------------------------------------------

def _png_size(png_bytes: bytes) -> tuple[int, int]:
    """Read (width, height) directly from a PNG header without external libraries."""
    if len(png_bytes) >= 24 and png_bytes[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", png_bytes[16:24])
        if w > 0 and h > 0:
            return w, h
    return 1200, 800


def _prep_df_for_sqlite(df):
    d = df.copy()
    d.columns = [str(c) for c in d.columns]
    try:
        import pandas as pd
        for c in d.columns:
            if pd.api.types.is_datetime64_any_dtype(d[c]):
                d[c] = d[c].dt.strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        pass
    return d


def figure_to_png_bytes(fig, dpi: int = 200) -> bytes:
    """Render a Matplotlib Figure to high-DPI PNG bytes."""
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight", facecolor="white")
    return buf.getvalue()


def save_figure(fig, path: str, dpi: int = 300) -> None:
    """Save a Matplotlib Figure to PNG/SVG/PDF/JPG/EPS based on file extension."""
    ext = os.path.splitext(path)[1].lower()
    kwargs = {"bbox_inches": "tight", "facecolor": "white"}
    if ext in (".png", ".jpg", ".jpeg", ".tif", ".tiff"):
        kwargs["dpi"] = dpi
    fig.savefig(path, **kwargs)


def export_charts_to_folder(charts: list[ChartItem], folder: str, fmt: str = "png") -> list[str]:
    """Write all ChartItems as image files into `folder`."""
    os.makedirs(folder, exist_ok=True)
    written = []
    for i, ch in enumerate(charts, 1):
        fname = f"{i:02d}_{sanitize_filename(ch.title)}.{fmt}"
        out_path = os.path.join(folder, fname)
        if fmt == "png":
            with open(out_path, "wb") as fh:
                fh.write(ch.png_bytes)
        else:
            # Convert from PNG bytes via Pillow if another raster format requested
            from PIL import Image
            img = Image.open(io.BytesIO(ch.png_bytes))
            if fmt in ("jpg", "jpeg") and img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            img.save(out_path)
        written.append(out_path)
    return written


def export_charts_to_pdf(charts: list[ChartItem], path: str, report_title: str = "Charts Export") -> None:
    """Export all ChartItems to a clean multi-page PDF using matplotlib PdfPages (zero extra deps)."""
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.backends.backend_pdf import PdfPages
    from matplotlib.figure import Figure
    import matplotlib.image as mpimg

    with PdfPages(path) as pdf:
        for i, ch in enumerate(charts, 1):
            fig = Figure(figsize=(11, 7.5), dpi=150, facecolor="white")
            FigureCanvasAgg(fig)
            fig.suptitle(f"{i}. {ch.title}", fontsize=13, fontweight="bold", y=0.96, color="#1B365D")
            if ch.caption:
                fig.text(0.5, 0.03, ch.caption, ha="center", va="bottom", fontsize=9, color="#555555")
            ax = fig.add_axes([0.05, 0.08, 0.90, 0.82])
            img = mpimg.imread(io.BytesIO(ch.png_bytes), format="png")
            ax.imshow(img)
            ax.axis("off")
            pdf.savefig(fig, facecolor="white")
        d = pdf.infodict()
        d["Title"] = report_title
        d["Creator"] = "Data Helper"


def generate_auto_charts(df, roles: dict[str, str], existing_sources: set[str],
                         dpi: int = 180) -> list[ChartItem]:
    """Generate clean, high-value overview charts using headless Matplotlib Agg Figures.

    Never touches Tk/TkAgg, so it is safe and won't interfere with active tab canvases.
    """
    import numpy as np
    import pandas as pd
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.figure import Figure

    out: list[ChartItem] = []
    if df is None or df.empty:
        return out

    num_cols = list(df.select_dtypes("number").columns)
    val_col = roles.get("value")
    if val_col not in df.columns:
        val_col = num_cols[0] if num_cols else None
    date_col = roles.get("date")
    if date_col not in df.columns:
        date_col = None
    cat_col = roles.get("category")
    if cat_col not in df.columns:
        cat_col = None
        for c in df.select_dtypes(exclude="number").columns:
            if c != date_col and 2 <= df[c].nunique(dropna=True) <= 25:
                cat_col = c
                break

    def _render(fig, title, caption):
        FigureCanvasAgg(fig)
        fig.tight_layout()
        png = figure_to_png_bytes(fig, dpi=dpi)
        out.append(ChartItem(chart_id="", title=title, source="Auto-overview", png_bytes=png, caption=caption))

    # 1. Time trend (skip if Time Series tab chart already included)
    if date_col is not None and val_col is not None and "Time Series" not in existing_sources:
        try:
            d = pd.to_datetime(df[date_col], errors="coerce")
            v = pd.to_numeric(df[val_col], errors="coerce")
            tmp = pd.DataFrame({"d": d, "v": v}).dropna().sort_values("d")
            if len(tmp) >= 3:
                span_days = (tmp["d"].max() - tmp["d"].min()).days
                rule, lbl = ("MS", "Monthly") if span_days > 90 else ("W", "Weekly") if span_days > 21 else ("D", "Daily")
                ser = tmp.set_index("d")["v"].resample(rule).sum()
                if len(ser) >= 2:
                    fig = Figure(figsize=(7.2, 3.8), dpi=120, facecolor="white")
                    ax = fig.add_subplot(111)
                    ax.plot(ser.index, ser.values, marker="o", ms=3.5, lw=1.8, color="#1F5A96", label=f"{lbl} sum")
                    if len(ser) >= 4:
                        w = max(2, min(6, len(ser) // 3))
                        ax.plot(ser.index, ser.rolling(w, center=True).mean(), "--", lw=1.4,
                                color="#E07A22", label=f"{w}-period trend")
                    ax.set_title(f"{lbl} {val_col} Over Time", fontsize=11, fontweight="bold")
                    ax.set_ylabel(str(val_col))
                    ax.grid(True, alpha=0.25)
                    ax.legend(fontsize=8)
                    fig.autofmt_xdate()
                    _render(fig, f"{lbl} Trend of {val_col}",
                            f"Aggregated {lbl.lower()} sum of {val_col} across {len(ser)} periods.")
        except Exception:
            pass

    # 2. Primary numeric distribution
    if val_col is not None:
        try:
            s = pd.to_numeric(df[val_col], errors="coerce").dropna()
            if len(s) >= 5 and s.nunique() > 1:
                fig = Figure(figsize=(7.2, 3.8), dpi=120, facecolor="white")
                ax = fig.add_subplot(111)
                ax.hist(s, bins=min(30, max(8, int(np.sqrt(len(s))))), color="#3A7CA5", edgecolor="white", alpha=0.88)
                mean_v, med_v = float(s.mean()), float(s.median())
                ax.axvline(mean_v, color="#D9534F", ls="--", lw=1.5, label=f"Mean: {format_cell(mean_v)}")
                ax.axvline(med_v, color="#2E7D32", ls=":", lw=1.5, label=f"Median: {format_cell(med_v)}")
                ax.set_title(f"Distribution of {val_col}", fontsize=11, fontweight="bold")
                ax.set_xlabel(str(val_col))
                ax.set_ylabel("Count")
                ax.grid(True, axis="y", alpha=0.25)
                ax.legend(fontsize=8)
                _render(fig, f"Distribution of {val_col}",
                        f"Histogram of {len(s):,} non-null values (mean={format_cell(mean_v)}, median={format_cell(med_v)}).")
        except Exception:
            pass

    # 3. Top category breakdown (skip if Pivot already present)
    if cat_col is not None and "Pivot" not in existing_sources:
        try:
            if val_col is not None:
                grp = (
                    pd.DataFrame({"c": df[cat_col].fillna("(missing)").astype(str),
                                  "v": pd.to_numeric(df[val_col], errors="coerce")})
                    .dropna(subset=["v"])
                    .groupby("c")["v"].sum()
                    .sort_values(ascending=False)
                    .head(10)
                )
                xlabel = f"Total {val_col}"
                title = f"Top {cat_col} by {val_col}"
            else:
                grp = df[cat_col].fillna("(missing)").astype(str).value_counts().head(10)
                xlabel = "Row count"
                title = f"Top Values of {cat_col}"
            if len(grp) >= 2:
                fig = Figure(figsize=(7.2, 4.0), dpi=120, facecolor="white")
                ax = fig.add_subplot(111)
                labels = [str(x)[:32] for x in grp.index[::-1]]
                ax.barh(labels, grp.values[::-1], color="#2B6CB0", alpha=0.9)
                ax.set_title(title, fontsize=11, fontweight="bold")
                ax.set_xlabel(xlabel)
                ax.grid(True, axis="x", alpha=0.25)
                _render(fig, title, f"Top {len(grp)} groups of {cat_col} ranked by {xlabel.lower()}.")
        except Exception:
            pass

    # 4. Correlation heatmap (if 2+ numeric columns)
    if len(num_cols) >= 2:
        try:
            sub_cols = num_cols[:12]
            corr = df[sub_cols].corr()
            if not corr.isna().all().all():
                fig = Figure(figsize=(7.2, 5.0), dpi=120, facecolor="white")
                ax = fig.add_subplot(111)
                im = ax.imshow(corr.values, cmap="coolwarm", vmin=-1, vmax=1, aspect="auto")
                ax.set_xticks(range(len(corr.columns)))
                ax.set_xticklabels([str(c)[:18] for c in corr.columns], rotation=45, ha="right", fontsize=8)
                ax.set_yticks(range(len(corr.columns)))
                ax.set_yticklabels([str(c)[:18] for c in corr.columns], fontsize=8)
                if len(sub_cols) <= 10:
                    for r_i in range(len(sub_cols)):
                        for c_i in range(len(sub_cols)):
                            v = corr.values[r_i, c_i]
                            if not np.isnan(v):
                                txt_color = "white" if abs(v) > 0.55 else "#222222"
                                ax.text(c_i, r_i, f"{v:.2f}", ha="center", va="center", fontsize=7.5, color=txt_color)
                ax.set_title("Correlation Heatmap (Numeric Columns)", fontsize=11, fontweight="bold")
                fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
                _render(fig, "Correlation Heatmap",
                        f"Pairwise Pearson correlations across {len(sub_cols)} numeric columns.")
        except Exception:
            pass

    return out


# ---------------------------------------------------------------------------
# Markdown parsing (for AI-written report -> PDF / Word / HTML / PPTX)
# ---------------------------------------------------------------------------

_CHART_RE = re.compile(r"^\s*\*{0,2}\[{1,2}\s*CHART[_\s-]*(\d+)\s*\]{1,2}\*{0,2}\s*$", re.IGNORECASE)
_INLINE_CHART_RE = re.compile(r"\*{0,2}\[{1,2}\s*CHART[_\s-]*(\d+)\s*\]{1,2}\*{0,2}", re.IGNORECASE)
_INLINE_SPAN_RE = re.compile(r"(`[^`]+`|\*\*[^*]+\*\*|\*[^*\n]+\*|__[^_]+__)")


def parse_inline_spans(text: str) -> list[tuple[str, str]]:
    """Split text into [(kind, content), ...] where kind in {'normal','bold','italic','code'}."""
    spans: list[tuple[str, str]] = []
    pos = 0
    for m in _INLINE_SPAN_RE.finditer(text):
        if m.start() > pos:
            spans.append(("normal", text[pos : m.start()]))
        tok = m.group(0)
        if tok.startswith("`"):
            spans.append(("code", tok[1:-1]))
        elif tok.startswith("**") or tok.startswith("__"):
            spans.append(("bold", tok[2:-2]))
        elif tok.startswith("*"):
            spans.append(("italic", tok[1:-1]))
        pos = m.end()
    if pos < len(text):
        spans.append(("normal", text[pos:]))
    return spans or [("normal", text)]


def parse_markdown_blocks(md_text: str) -> list[tuple]:
    """Parse Markdown into structured blocks including [[CHART_N]] placements.

    Returns list of tuples:
      ("h1"|"h2"|"h3", text)
      ("bullet", text)
      ("numbered", num_label, text)
      ("hr", "")
      ("chart", "CHART_N")
      ("table", headers_list, rows_list)
      ("para", text)
    """
    blocks: list[tuple] = []
    if not md_text or not md_text.strip():
        return blocks

    lines = md_text.replace("\r\n", "\n").split("\n")
    i = 0
    n = len(lines)
    para_buf: list[str] = []

    def flush_para():
        if para_buf:
            joined = " ".join(x.strip() for x in para_buf).strip()
            para_buf.clear()
            if not joined:
                return
            # Handle chart tags accidentally placed inline within a paragraph
            parts = _INLINE_CHART_RE.split(joined)
            if len(parts) == 1:
                blocks.append(("para", joined))
            else:
                for idx, part in enumerate(parts):
                    if idx % 2 == 1:
                        blocks.append(("chart", f"CHART_{part}"))
                    elif part.strip():
                        blocks.append(("para", part.strip()))

    while i < n:
        raw = lines[i]
        s = raw.strip()

        if not s:
            flush_para()
            i += 1
            continue

        # Standalone chart marker
        mc = _CHART_RE.match(s)
        if mc:
            flush_para()
            blocks.append(("chart", f"CHART_{mc.group(1)}"))
            i += 1
            continue

        # Horizontal rule
        if re.match(r"^[-*_]{3,}\s*$", s):
            flush_para()
            blocks.append(("hr", ""))
            i += 1
            continue

        # Headings
        mh = re.match(r"^(#{1,4})\s+(.*)$", s)
        if mh:
            flush_para()
            lvl = min(len(mh.group(1)), 3)
            blocks.append((f"h{lvl}", mh.group(2).strip()))
            i += 1
            continue

        # Fenced code block -> render lines as para/code
        if s.startswith("```"):
            flush_para()
            i += 1
            code_lines = []
            while i < n and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            if i < n:
                i += 1
            if code_lines:
                blocks.append(("codeblock", "\n".join(code_lines)))
            continue

        # Markdown pipe table
        if "|" in s and i + 1 < n and re.match(r"^\s*\|?[\s:\-|]+\|[\s:\-|]*$", lines[i + 1]):
            flush_para()
            headers = [c.strip() for c in s.strip().strip("|").split("|")]
            i += 2
            rows = []
            while i < n and "|" in lines[i] and lines[i].strip():
                row = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(row) < len(headers):
                    row.append("")
                rows.append(row[: len(headers)])
                i += 1
            if headers:
                blocks.append(("table", headers, rows))
            continue

        # Bullet item
        mb = re.match(r"^\s*[-*•]\s+(.*)$", raw)
        if mb:
            flush_para()
            blocks.append(("bullet", mb.group(1).strip()))
            i += 1
            continue

        # Numbered list item
        mn = re.match(r"^\s*(\d+[.)])\s+(.*)$", raw)
        if mn:
            flush_para()
            blocks.append(("numbered", mn.group(1), mn.group(2).strip()))
            i += 1
            continue

        # Blockquote -> treat as normal paragraph (strip leading >)
        if s.startswith(">"):
            para_buf.append(s.lstrip(">").strip())
            i += 1
            continue

        para_buf.append(s)
        i += 1

    flush_para()
    return blocks


# ---------------------------------------------------------------------------
# Prompt builder for Ollama full report
# ---------------------------------------------------------------------------

REPORT_STYLES = {
    "Comprehensive Analysis": (
        "Write a thorough, executive-ready data analysis report with sections: "
        "Executive Summary, Dataset Overview & Data Quality, Key Findings & Visual Analysis, "
        "Analytical Deep-Dive (covering every analysis present in the context), "
        "Actionable Recommendations, and Limitations."
    ),
    "Executive Summary": (
        "Write a crisp, high-impact executive brief (1-2 pages equivalent) focused on the "
        "headline takeaways, top drivers, biggest risks, and 3-5 concrete decisions leadership should take."
    ),
    "Business Recommendations": (
        "Write an action-oriented business strategy report: summarize key patterns briefly, "
        "then focus heavily on concrete opportunities, pricing/product/operational actions, "
        "expected impact, and what additional data should be collected next."
    ),
    "Data Quality & Technical Audit": (
        "Write a technical data audit report examining schema, missingness, duplicates, outliers, "
        "skewness, correlations, model reliability/caveats, and data cleaning recommendations."
    ),
}


def build_report_prompts(context_text: str, charts: list[ChartItem],
                         style: str = "Comprehensive Analysis",
                         custom_focus: str = "") -> tuple[str, str]:
    """Return (system_prompt, user_prompt) for generating a full Markdown report via Ollama."""
    style_desc = REPORT_STYLES.get(style, REPORT_STYLES["Comprehensive Analysis"])
    system = (
        "You are a senior data analyst writing a polished, publication-ready analytical report "
        "inside a decision-support app. Follow these strict rules:\n"
        "1. Use ONLY facts and numbers from the provided DATA CONTEXT. Never fabricate numbers.\n"
        "2. Output clean Markdown using # for the report title, ## for major sections, ### for subsections, "
        "bullet points, and **bold** for key figures.\n"
        "3. When charts are listed in AVAILABLE CHARTS, weave EVERY chart into the most relevant "
        "section by placing its exact tag (e.g. [[CHART_1]]) on its own blank-separated line, "
        "accompanied by a concise interpretation of what the chart reveals.\n"
        "4. Explicitly call out data-quality issues, statistical caveats, and questions the data cannot answer.\n"
        "5. Do not wrap the entire report in a ```markdown code fence — write the Markdown directly."
    )

    chart_lines = []
    for ch in charts:
        desc = f" — {ch.caption}" if ch.caption else ""
        chart_lines.append(f"- [[{ch.chart_id}]]: {ch.title} (from {ch.source}){desc}")
    charts_block = "\n".join(chart_lines) if chart_lines else "(No charts attached)"

    focus_block = f"\nADDITIONAL USER INSTRUCTIONS:\n{custom_focus.strip()}\n" if custom_focus.strip() else ""

    user = (
        f"REPORT STYLE:\n{style_desc}\n{focus_block}\n"
        f"AVAILABLE CHARTS (place each tag on its own line where it best supports your analysis):\n"
        f"{charts_block}\n\n"
        f"DATA CONTEXT:\n{context_text}\n\n"
        "Now write the complete report in clean Markdown."
    )
    return system, user


# ---------------------------------------------------------------------------
# Single-table multi-format exporter (CSV / TSV / Excel / JSON / HTML / MD / SQLite)
# ---------------------------------------------------------------------------

def df_to_markdown_table(df, include_index: bool = False, max_rows: int = 500) -> str:
    tbl = df_to_table_item(df, name="table", title="", include_index=include_index, max_rows=max_rows)
    return table_item_to_markdown(tbl)


def table_item_to_markdown(tbl: TableItem) -> str:
    if not tbl.headers:
        return ""
    esc = lambda s: str(s).replace("|", "\\|").replace("\n", " ")
    lines = [
        "| " + " | ".join(esc(h) for h in tbl.headers) + " |",
        "| " + " | ".join("---" for _ in tbl.headers) + " |",
    ]
    for r in tbl.rows:
        lines.append("| " + " | ".join(esc(v) for v in r) + " |")
    if tbl.note:
        lines.append(f"\n*{tbl.note}*")
    return "\n".join(lines)


def _write_styled_excel_sheet(ws, df, include_index: bool = False) -> None:
    """Write a DataFrame to an openpyxl worksheet with styled headers, freeze pane & auto-widths."""
    from openpyxl.styles import Alignment, Font, PatternFill

    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")

    out_df = df.reset_index() if include_index else df
    headers = [str(c) for c in out_df.columns]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    col_widths = [len(h) for h in headers]
    for r_idx, row in enumerate(out_df.itertuples(index=False, name=None), start=2):
        clean_row = []
        for c_i, val in enumerate(row):
            # Convert pandas NA/Timestamp/numpy scalars cleanly for openpyxl
            try:
                import pandas as pd
                if pd.isna(val):
                    val = None
                elif isinstance(val, pd.Timestamp):
                    val = val.to_pydatetime().replace(tzinfo=None)
            except Exception:
                pass
            if hasattr(val, "item") and callable(val.item):
                try:
                    val = val.item()
                except Exception:
                    val = str(val)
            clean_row.append(val)
            w = len(str(val)) if val is not None else 0
            if w > col_widths[c_i]:
                col_widths[c_i] = w
        ws.append(clean_row)
        if r_idx % 2 == 1:
            for col_idx in range(1, len(headers) + 1):
                ws.cell(row=r_idx, column=col_idx).fill = zebra_fill

    ws.freeze_panes = "A2"
    try:
        from openpyxl.utils import get_column_letter
        ws.auto_filter.ref = f"A1:{get_column_letter(max(1, len(headers)))}{max(1, len(out_df) + 1)}"
        for i, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = min(max(w + 3, 10), 45)
    except Exception:
        pass


def export_dataframe(df, path: str, include_index: bool = False, title: str = "Exported Table") -> None:
    """Export a single DataFrame to CSV, TSV, Excel (.xlsx), JSON, HTML, Markdown, or SQLite (.db)."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        df.to_csv(path, index=include_index)
    elif ext == ".tsv":
        df.to_csv(path, sep="\t", index=include_index)
    elif ext in (".xlsx", ".xls"):
        try:
            from openpyxl import Workbook
        except ImportError:
            raise ImportError("Excel export needs openpyxl: pip install openpyxl")
        wb = Workbook()
        ws = wb.active
        ws.title = sanitize_sheet_name(title, set())
        _write_styled_excel_sheet(ws, df, include_index=include_index)
        wb.save(path)
    elif ext == ".json":
        out_df = df.reset_index() if include_index else df
        out_df.to_json(path, orient="records", indent=2, date_format="iso")
    elif ext in (".html", ".htm"):
        tbl = df_to_table_item(df, name=title, title=title, include_index=include_index, max_rows=5000)
        doc = _render_standalone_table_html(tbl)
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(doc)
    elif ext in (".md", ".markdown"):
        md = f"# {title}\n\n" + df_to_markdown_table(df, include_index=include_index, max_rows=5000) + "\n"
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(md)
    elif ext in (".db", ".sqlite", ".sqlite3"):
        if os.path.exists(path):
            os.remove(path)
        conn = sqlite3.connect(path)
        try:
            d = df.reset_index() if include_index else df
            _prep_df_for_sqlite(d).to_sql("data", conn, index=False, if_exists="replace")
            conn.commit()
        finally:
            conn.close()
    else:
        df.to_csv(path, index=include_index)


# ---------------------------------------------------------------------------
# Full Report Export: 1. PDF (ReportLab primary + Matplotlib PdfPages fallback)
# ---------------------------------------------------------------------------

def _spans_to_rl_xml(text: str) -> str:
    """Convert inline markdown spans to XML-safe ReportLab Paragraph markup."""
    out = []
    for kind, chunk in parse_inline_spans(text):
        esc = _html.escape(chunk, quote=False)
        if kind == "bold":
            out.append(f"<b>{esc}</b>")
        elif kind == "italic":
            out.append(f"<i>{esc}</i>")
        elif kind == "code":
            out.append(f'<font name="Courier" size="9" color="#1B365D">{esc}</font>')
        else:
            out.append(esc)
    return "".join(out)


def _export_pdf_reportlab(bundle: ReportBundle, path: str) -> None:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import (
        HRFlowable,
        Image as RLImage,
        KeepTogether,
        Paragraph,
        SimpleDocTemplate,
        Spacer,
        Table,
        TableStyle,
    )
    from reportlab.lib.utils import ImageReader

    NAVY = colors.HexColor("#1B365D")
    BLUE = colors.HexColor("#2B5B84")
    MUTED = colors.HexColor("#5A6772")
    LIGHT_BG = colors.HexColor("#F4F7FA")
    BORDER = colors.HexColor("#D0D8E2")
    WARN_BG = colors.HexColor("#FFF6E6")

    styles = getSampleStyleSheet()
    st_title = ParagraphStyle("RTitle", parent=styles["Title"], fontName="Helvetica-Bold",
                              fontSize=20, leading=24, textColor=colors.white, alignment=TA_LEFT)
    st_sub = ParagraphStyle("RSub", parent=styles["Normal"], fontName="Helvetica",
                            fontSize=10, leading=13, textColor=colors.HexColor("#DCE6F2"))
    st_h1 = ParagraphStyle("RH1", parent=styles["Heading1"], fontName="Helvetica-Bold",
                           fontSize=14.5, leading=18, textColor=NAVY, spaceBefore=14, spaceAfter=6, keepWithNext=True)
    st_h2 = ParagraphStyle("RH2", parent=styles["Heading2"], fontName="Helvetica-Bold",
                           fontSize=12.5, leading=16, textColor=BLUE, spaceBefore=11, spaceAfter=4, keepWithNext=True)
    st_h3 = ParagraphStyle("RH3", parent=styles["Heading3"], fontName="Helvetica-Bold",
                           fontSize=10.8, leading=14, textColor=colors.HexColor("#334E68"),
                           spaceBefore=8, spaceAfter=3, keepWithNext=True)
    st_body = ParagraphStyle("RBody", parent=styles["Normal"], fontName="Helvetica",
                             fontSize=9.8, leading=14, textColor=colors.HexColor("#1F2933"), spaceAfter=5)
    st_bullet = ParagraphStyle("RBullet", parent=st_body, leftIndent=14, firstLineIndent=-8, spaceAfter=3)
    st_caption = ParagraphStyle("RCap", parent=styles["Normal"], fontName="Helvetica-Oblique",
                                fontSize=8.5, leading=11, textColor=MUTED, alignment=TA_CENTER, spaceAfter=10)
    st_code = ParagraphStyle("RCode", parent=styles["Code"], fontName="Courier",
                             fontSize=8.0, leading=10.5, textColor=colors.HexColor("#1F2933"),
                             backColor=LIGHT_BG, leftIndent=6, rightIndent=6, spaceBefore=4, spaceAfter=6)
    st_tbl_hdr = ParagraphStyle("RTblH", parent=styles["Normal"], fontName="Helvetica-Bold",
                                fontSize=8.0, leading=10, textColor=colors.white)
    st_tbl_cell = ParagraphStyle("RTblC", parent=styles["Normal"], fontName="Helvetica",
                                 fontSize=7.8, leading=10, textColor=colors.HexColor("#1F2933"))

    page_w, _ = A4
    usable_w = page_w - 3.4 * cm

    doc = SimpleDocTemplate(
        path,
        pagesize=A4,
        leftMargin=1.7 * cm,
        rightMargin=1.7 * cm,
        topMargin=1.8 * cm,
        bottomMargin=1.8 * cm,
        title=bundle.title,
        author="Data Helper",
    )

    story = []

    # Cover header banner
    banner_rows = [
        [Paragraph(_html.escape(bundle.title), st_title)],
        [Paragraph(_html.escape(f"{bundle.subtitle}  |  Generated {bundle.generated_at}"), st_sub)],
    ]
    banner = Table(banner_rows, colWidths=[usable_w])
    banner.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), NAVY),
        ("TOPPADDING", (0, 0), (-1, 0), 14),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 4),
        ("TOPPADDING", (0, 1), (-1, 1), 2),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 12),
        ("LEFTPADDING", (0, 0), (-1, -1), 14),
        ("RIGHTPADDING", (0, 0), (-1, -1), 14),
    ]))
    story.append(banner)
    story.append(Spacer(1, 0.35 * cm))

    # Metadata summary grid (2 key-value pairs per row)
    if bundle.metadata:
        meta_rows = []
        pairs = list(bundle.metadata)
        for idx in range(0, len(pairs), 2):
            k1, v1 = pairs[idx]
            if idx + 1 < len(pairs):
                k2, v2 = pairs[idx + 1]
            else:
                k2, v2 = "", ""
            meta_rows.append([
                Paragraph(f"<b>{_html.escape(k1)}</b>", st_tbl_cell),
                Paragraph(_html.escape(v1), st_tbl_cell),
                Paragraph(f"<b>{_html.escape(k2)}</b>" if k2 else "", st_tbl_cell),
                Paragraph(_html.escape(v2), st_tbl_cell),
            ])
        mt = Table(meta_rows, colWidths=[usable_w * 0.18, usable_w * 0.32, usable_w * 0.18, usable_w * 0.32])
        mt.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), LIGHT_BG),
            ("GRID", (0, 0), (-1, -1), 0.4, BORDER),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(mt)
        story.append(Spacer(1, 0.4 * cm))

    chart_map = {ch.chart_id.upper(): ch for ch in bundle.charts}
    placed_charts: set[str] = set()

    def _add_chart(ch: ChartItem):
        try:
            reader = ImageReader(io.BytesIO(ch.png_bytes))
            iw, ih = reader.getSize()
            max_w = usable_w
            max_h = 10.5 * cm
            scale = min(max_w / max(iw, 1), max_h / max(ih, 1))
            img = RLImage(io.BytesIO(ch.png_bytes), width=iw * scale, height=ih * scale)
            img.hAlign = "CENTER"
            cap_text = f"Figure: {ch.title}" + (f" — {ch.caption}" if ch.caption else "")
            story.append(Spacer(1, 0.2 * cm))
            story.append(KeepTogether([img, Spacer(1, 0.12 * cm), Paragraph(_html.escape(cap_text), st_caption)]))
        except Exception:
            story.append(Paragraph(f"<i>[Chart could not be rendered: {_html.escape(ch.title)}]</i>", st_caption))

    def _add_table(headers: list[str], rows: list[list[str]], note: str = ""):
        if not headers:
            return
        # Chunk very wide tables (> 8 columns) so columns stay readable on A4
        max_cols = 8
        if len(headers) > max_cols:
            first_h = headers[0]
            col_chunks = [
                [0] + list(range(start, min(start + max_cols - 1, len(headers))))
                for start in range(1, len(headers), max_cols - 1)
            ]
        else:
            col_chunks = [list(range(len(headers)))]

        for chunk_idx, idxs in enumerate(col_chunks):
            ch_headers = [headers[j] for j in idxs]
            data = [[Paragraph(_html.escape(h), st_tbl_hdr) for h in ch_headers]]
            for r in rows:
                data.append([Paragraph(_html.escape(r[j] if j < len(r) else ""), st_tbl_cell) for j in idxs])
            cw = [usable_w / len(ch_headers)] * len(ch_headers)
            tbl = Table(data, colWidths=cw, repeatRows=1)
            tbl.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), NAVY),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LIGHT_BG]),
                ("GRID", (0, 0), (-1, -1), 0.35, BORDER),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("TOPPADDING", (0, 0), (-1, -1), 3.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ]))
            story.append(tbl)
            if chunk_idx < len(col_chunks) - 1:
                story.append(Spacer(1, 0.15 * cm))
        if note:
            story.append(Paragraph(_html.escape(note), st_caption))
        else:
            story.append(Spacer(1, 0.25 * cm))

    # AI Narrative (with inline chart plunging!)
    if bundle.ai_narrative.strip():
        for blk in parse_markdown_blocks(bundle.ai_narrative):
            kind = blk[0]
            if kind == "h1":
                story.append(Paragraph(_spans_to_rl_xml(blk[1]), st_h1))
            elif kind == "h2":
                story.append(Paragraph(_spans_to_rl_xml(blk[1]), st_h2))
            elif kind == "h3":
                story.append(Paragraph(_spans_to_rl_xml(blk[1]), st_h3))
            elif kind == "para":
                story.append(Paragraph(_spans_to_rl_xml(blk[1]), st_body))
            elif kind == "bullet":
                story.append(Paragraph("&bull;  " + _spans_to_rl_xml(blk[1]), st_bullet))
            elif kind == "numbered":
                story.append(Paragraph(f"<b>{_html.escape(blk[1])}</b>  " + _spans_to_rl_xml(blk[2]), st_bullet))
            elif kind == "hr":
                story.append(HRFlowable(width="100%", thickness=0.6, color=BORDER, spaceBefore=6, spaceAfter=6))
            elif kind == "codeblock":
                esc_code = _html.escape(blk[1]).replace("\n", "<br/>")
                story.append(Paragraph(esc_code, st_code))
            elif kind == "table":
                _add_table(blk[1], blk[2])
            elif kind == "chart":
                cid = blk[1].upper()
                if cid in chart_map and cid not in placed_charts:
                    _add_chart(chart_map[cid])
                    placed_charts.add(cid)

    # Any charts not placed inline by the AI narrative
    remaining = [ch for ch in bundle.charts if ch.chart_id.upper() not in placed_charts]
    if remaining:
        heading = "Visual Appendix" if placed_charts else "Visual Analysis & Charts"
        story.append(Paragraph(heading, st_h1))
        for ch in remaining:
            _add_chart(ch)
            placed_charts.add(ch.chart_id.upper())

    # Auto Insights
    clean_insights = [ln.strip() for ln in bundle.insights if ln.strip()]
    if clean_insights:
        story.append(Paragraph("Automated Data Quality & Statistical Insights", st_h1))
        insight_rows = []
        for clean in clean_insights:
            is_warn = clean.startswith("!")
            prefix = "<b>[!]</b> " if is_warn else "&bull; "
            body_txt = clean[1:].strip() if clean[0] in ("!", "-", "*") else clean
            insight_rows.append([Paragraph(prefix + _html.escape(body_txt), st_body)])
        itbl = Table(insight_rows, colWidths=[usable_w])
        ts = [
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("LINEBEFORE", (0, 0), (0, -1), 2.5, BLUE),
            ("BACKGROUND", (0, 0), (-1, -1), LIGHT_BG),
        ]
        for r_i, clean in enumerate(clean_insights):
            if clean.startswith("!"):
                ts.append(("BACKGROUND", (0, r_i), (0, r_i), WARN_BG))
        itbl.setStyle(TableStyle(ts))
        story.append(itbl)
        story.append(Spacer(1, 0.3 * cm))

    # Extra text sections (e.g. Time Series / Forecast / What-if notes)
    for sec_title, sec_body in bundle.sections:
        if not sec_body.strip():
            continue
        story.append(Paragraph(_html.escape(sec_title), st_h2))
        esc = _html.escape(sec_body.strip()).replace("\n", "<br/>")
        story.append(Paragraph(esc, st_code))

    # Structured Tables
    if bundle.tables:
        story.append(Paragraph("Supporting Data & Analysis Tables", st_h1))
        for tbl in bundle.tables:
            story.append(Paragraph(_html.escape(tbl.title), st_h2))
            _add_table(tbl.headers, tbl.rows, tbl.note)

    def _draw_chrome(canvas, doc_obj):
        canvas.saveState()
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(MUTED)
        if doc_obj.page > 1:
            canvas.drawString(1.7 * cm, A4[1] - 1.15 * cm, bundle.title[:90])
            canvas.setStrokeColor(BORDER)
            canvas.setLineWidth(0.4)
            canvas.line(1.7 * cm, A4[1] - 1.3 * cm, A4[0] - 1.7 * cm, A4[1] - 1.3 * cm)
        canvas.drawString(1.7 * cm, 1.0 * cm, f"Data Helper Report  |  {bundle.filename}")
        canvas.drawRightString(A4[0] - 1.7 * cm, 1.0 * cm, f"Page {doc_obj.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=_draw_chrome, onLaterPages=_draw_chrome)


def _export_pdf_matplotlib_fallback(bundle: ReportBundle, path: str) -> None:
    """Zero-extra-dependency PDF report builder using matplotlib PdfPages."""
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.backends.backend_pdf import PdfPages
    from matplotlib.figure import Figure
    import matplotlib.image as mpimg

    chart_map = {ch.chart_id.upper(): ch for ch in bundle.charts}
    placed_charts: set[str] = set()

    with PdfPages(path) as pdf:
        fig = Figure(figsize=(8.27, 11.69), dpi=150, facecolor="white")
        FigureCanvasAgg(fig)
        y = 0.94
        page_num = 1

        def new_page():
            nonlocal fig, y, page_num
            fig.text(0.06, 0.025, f"Data Helper Report  |  {bundle.filename}", fontsize=7.5, color="#666666")
            fig.text(0.94, 0.025, f"Page {page_num}", fontsize=7.5, color="#666666", ha="right")
            pdf.savefig(fig, facecolor="white")
            page_num += 1
            fig = Figure(figsize=(8.27, 11.69), dpi=150, facecolor="white")
            FigureCanvasAgg(fig)
            y = 0.94

        def add_lines(text: str, size: float = 9.5, weight: str = "normal",
                      color: str = "#1F2933", indent: float = 0.06, width: int = 92,
                      family: str = "sans-serif", gap: float = 0.012):
            nonlocal y
            line_h = size * 0.00195
            for raw_line in text.split("\n"):
                wrapped = textwrap.wrap(raw_line, width=width) or [""]
                for ln in wrapped:
                    if y < 0.07:
                        new_page()
                    fig.text(indent, y, ln, fontsize=size, fontweight=weight,
                             color=color, va="top", family=family)
                    y -= line_h
            y -= gap

        def add_chart(ch: ChartItem):
            nonlocal y
            img_h = 0.34
            if y - img_h < 0.08:
                new_page()
            ax = fig.add_axes([0.08, y - img_h + 0.03, 0.84, img_h - 0.04])
            img = mpimg.imread(io.BytesIO(ch.png_bytes), format="png")
            ax.imshow(img)
            ax.axis("off")
            cap = f"Figure: {ch.title}" + (f" — {ch.caption}" if ch.caption else "")
            fig.text(0.5, y - img_h + 0.015, cap[:115], ha="center", va="top",
                     fontsize=8, style="italic", color="#555555")
            y -= (img_h + 0.02)

        # Header
        add_lines(bundle.title, size=17, weight="bold", color="#1B365D", width=55, gap=0.008)
        add_lines(f"{bundle.subtitle}  |  Generated {bundle.generated_at}", size=9, color="#555555", gap=0.015)
        if bundle.metadata:
            meta_str = "   |   ".join(f"{k}: {v}" for k, v in bundle.metadata)
            add_lines(meta_str, size=8.5, color="#2B5B84", gap=0.02)

        # AI Narrative
        if bundle.ai_narrative.strip():
            for blk in parse_markdown_blocks(bundle.ai_narrative):
                kind = blk[0]
                if kind == "h1":
                    add_lines(blk[1], size=13.5, weight="bold", color="#1B365D", width=65, gap=0.01)
                elif kind == "h2":
                    add_lines(blk[1], size=11.5, weight="bold", color="#2B5B84", width=75, gap=0.008)
                elif kind == "h3":
                    add_lines(blk[1], size=10.2, weight="bold", color="#334E68", width=85, gap=0.006)
                elif kind == "para":
                    plain = "".join(c for _, c in parse_inline_spans(blk[1]))
                    add_lines(plain, size=9.2, width=94, gap=0.01)
                elif kind == "bullet":
                    plain = "".join(c for _, c in parse_inline_spans(blk[1]))
                    add_lines(f"• {plain}", size=9.2, indent=0.08, width=90, gap=0.006)
                elif kind == "numbered":
                    plain = "".join(c for _, c in parse_inline_spans(blk[2]))
                    add_lines(f"{blk[1]} {plain}", size=9.2, indent=0.08, width=90, gap=0.006)
                elif kind == "codeblock":
                    add_lines(blk[1], size=7.8, family="monospace", width=98, gap=0.01)
                elif kind == "table":
                    tbl_lines = [" | ".join(blk[1]), "-" * 70] + [" | ".join(r) for r in blk[2][:25]]
                    add_lines("\n".join(tbl_lines), size=7.5, family="monospace", width=102, gap=0.012)
                elif kind == "chart":
                    cid = blk[1].upper()
                    if cid in chart_map and cid not in placed_charts:
                        add_chart(chart_map[cid])
                        placed_charts.add(cid)

        # Remaining charts
        rem = [ch for ch in bundle.charts if ch.chart_id.upper() not in placed_charts]
        if rem:
            add_lines("Visual Analysis & Charts", size=13, weight="bold", color="#1B365D", gap=0.012)
            for ch in rem:
                add_chart(ch)

        # Insights
        if bundle.insights:
            add_lines("Automated Insights", size=12.5, weight="bold", color="#1B365D", gap=0.01)
            for ln in bundle.insights:
                add_lines(ln, size=8.8, indent=0.07, width=92, gap=0.005)

        # Tables
        for tbl in bundle.tables:
            add_lines(tbl.title, size=11, weight="bold", color="#2B5B84", gap=0.008)
            cols = tbl.headers[:7]
            lines = [" | ".join(c[:14].ljust(14) for c in cols)]
            lines.append("-" * min(100, len(lines[0])))
            for r in tbl.rows[:30]:
                lines.append(" | ".join((r[j] if j < len(r) else "")[:14].ljust(14) for j in range(len(cols))))
            if tbl.note:
                lines.append(tbl.note)
            add_lines("\n".join(lines), size=7.2, family="monospace", width=105, gap=0.015)

        fig.text(0.06, 0.025, f"Data Helper Report  |  {bundle.filename}", fontsize=7.5, color="#666666")
        fig.text(0.94, 0.025, f"Page {page_num}", fontsize=7.5, color="#666666", ha="right")
        pdf.savefig(fig, facecolor="white")
        d = pdf.infodict()
        d["Title"] = bundle.title
        d["Creator"] = "Data Helper"


def export_pdf(bundle: ReportBundle, path: str) -> str:
    """Export full ReportBundle to PDF. Uses ReportLab if installed, else Matplotlib PdfPages.

    Returns the engine name used ("reportlab" or "matplotlib").
    """
    try:
        import reportlab  # noqa: F401
        _export_pdf_reportlab(bundle, path)
        return "reportlab"
    except ImportError:
        _export_pdf_matplotlib_fallback(bundle, path)
        return "matplotlib"


# ---------------------------------------------------------------------------
# Full Report Export: 2. Word (.docx)
# ---------------------------------------------------------------------------

def export_docx(bundle: ReportBundle, path: str) -> None:
    """Export full ReportBundle to a styled Microsoft Word (.docx) document."""
    try:
        from docx import Document
        from docx.enum.table import WD_TABLE_ALIGNMENT
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.shared import Inches, Pt, RGBColor
    except ImportError:
        raise ImportError("Word export needs python-docx: pip install python-docx")

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.75)
        sec.bottom_margin = Inches(0.75)
        sec.left_margin = Inches(0.8)
        sec.right_margin = Inches(0.8)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)

    def _shade_cell(cell, hex_color: str):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), hex_color)
        tcPr.append(shd)

    def _add_inline_runs(para, text: str):
        for kind, chunk in parse_inline_spans(text):
            run = para.add_run(chunk)
            if kind == "bold":
                run.bold = True
            elif kind == "italic":
                run.italic = True
            elif kind == "code":
                run.font.name = "Consolas"
                run.font.size = Pt(9.5)
                run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    def _add_styled_table(headers: list[str], rows: list[list[str]], note: str = ""):
        if not headers:
            return
        max_cols = 10
        use_headers = headers[:max_cols]
        t = doc.add_table(rows=1, cols=len(use_headers))
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_cells = t.rows[0].cells
        for j, h in enumerate(use_headers):
            _shade_cell(hdr_cells[j], "1B365D")
            p = hdr_cells[j].paragraphs[0]
            run = p.add_run(str(h))
            run.bold = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        for r_i, row in enumerate(rows[:60]):
            rc = t.add_row().cells
            for j in range(len(use_headers)):
                if r_i % 2 == 1:
                    _shade_cell(rc[j], "F4F7FA")
                p = rc[j].paragraphs[0]
                run = p.add_run(str(row[j]) if j < len(row) else "")
                run.font.size = Pt(8.5)
        if note or len(headers) > max_cols:
            extra = f" (showing first {max_cols} of {len(headers)} columns)" if len(headers) > max_cols else ""
            np = doc.add_paragraph()
            r = np.add_run((note + extra).strip())
            r.italic = True
            r.font.size = Pt(8.5)
            r.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    def _add_chart(ch: ChartItem):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(io.BytesIO(ch.png_bytes), width=Inches(6.2))
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_txt = f"Figure: {ch.title}" + (f" — {ch.caption}" if ch.caption else "")
        r = cap.add_run(cap_txt)
        r.italic = True
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    # Title & Subtitle
    tp = doc.add_paragraph()
    tr = tp.add_run(bundle.title)
    tr.bold = True
    tr.font.size = Pt(20)
    tr.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    sp = doc.add_paragraph()
    sr = sp.add_run(f"{bundle.subtitle}  |  Generated {bundle.generated_at}")
    sr.font.size = Pt(10)
    sr.font.color.rgb = RGBColor(0x5A, 0x67, 0x72)

    if bundle.metadata:
        _add_styled_table(["Metric", "Value"], [[k, v] for k, v in bundle.metadata])
        doc.add_paragraph()

    chart_map = {ch.chart_id.upper(): ch for ch in bundle.charts}
    placed_charts: set[str] = set()

    # AI Narrative
    if bundle.ai_narrative.strip():
        for blk in parse_markdown_blocks(bundle.ai_narrative):
            kind = blk[0]
            if kind == "h1":
                doc.add_heading(blk[1], level=1)
            elif kind == "h2":
                doc.add_heading(blk[1], level=2)
            elif kind == "h3":
                doc.add_heading(blk[1], level=3)
            elif kind == "para":
                p = doc.add_paragraph()
                _add_inline_runs(p, blk[1])
            elif kind == "bullet":
                p = doc.add_paragraph(style="List Bullet")
                _add_inline_runs(p, blk[1])
            elif kind == "numbered":
                p = doc.add_paragraph(style="List Number")
                _add_inline_runs(p, blk[2])
            elif kind == "codeblock":
                p = doc.add_paragraph()
                r = p.add_run(blk[1])
                r.font.name = "Consolas"
                r.font.size = Pt(8.5)
            elif kind == "table":
                _add_styled_table(blk[1], blk[2])
            elif kind == "chart":
                cid = blk[1].upper()
                if cid in chart_map and cid not in placed_charts:
                    _add_chart(chart_map[cid])
                    placed_charts.add(cid)

    # Remaining charts
    rem = [ch for ch in bundle.charts if ch.chart_id.upper() not in placed_charts]
    if rem:
        doc.add_heading("Visual Appendix" if placed_charts else "Visual Analysis & Charts", level=1)
        for ch in rem:
            _add_chart(ch)

    # Insights
    if bundle.insights:
        doc.add_heading("Automated Data Quality & Statistical Insights", level=1)
        for line in bundle.insights:
            clean = line.strip()
            if not clean:
                continue
            p = doc.add_paragraph(style="List Bullet")
            if clean.startswith("!"):
                r = p.add_run("[WARNING] ")
                r.bold = True
                r.font.color.rgb = RGBColor(0xB4, 0x53, 0x09)
                p.add_run(clean[1:].strip())
            else:
                p.add_run(clean[1:].strip() if clean[0] in ("-", "*") else clean)

    # Extra text sections
    for sec_title, sec_body in bundle.sections:
        if not sec_body.strip():
            continue
        doc.add_heading(sec_title, level=2)
        p = doc.add_paragraph()
        r = p.add_run(sec_body.strip())
        r.font.name = "Consolas"
        r.font.size = Pt(8.5)

    # Tables
    if bundle.tables:
        doc.add_heading("Supporting Data & Analysis Tables", level=1)
        for tbl in bundle.tables:
            doc.add_heading(tbl.title, level=2)
            _add_styled_table(tbl.headers, tbl.rows, tbl.note)

    doc.save(path)


# ---------------------------------------------------------------------------
# Full Report Export: 3. Self-Contained HTML (ZERO extra deps!)
# ---------------------------------------------------------------------------

_HTML_CSS = """
body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
       color: #1f2933; background: #f5f7fa; margin: 0; padding: 24px; line-height: 1.55; }
.container { max-width: 980px; margin: 0 auto; background: #fff; padding: 36px 42px;
             border-radius: 10px; box-shadow: 0 2px 14px rgba(0,0,0,0.07); }
.banner { background: linear-gradient(135deg, #1b365d, #2b5b84); color: #fff;
          padding: 24px 28px; border-radius: 8px; margin-bottom: 22px; }
.banner h1 { margin: 0 0 6px 0; font-size: 1.75rem; color: #fff; border: none; padding: 0; }
.banner .sub { opacity: 0.9; font-size: 0.92rem; }
.meta-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
             gap: 10px; margin-bottom: 24px; }
.meta-card { background: #f4f7fa; border: 1px solid #d9e2ec; border-radius: 6px; padding: 10px 14px; }
.meta-card .k { font-size: 0.76rem; text-transform: uppercase; letter-spacing: 0.04em; color: #5a6772; }
.meta-card .v { font-size: 1.02rem; font-weight: 600; color: #1b365d; margin-top: 2px; }
h1, h2, h3 { color: #1b365d; margin-top: 1.4em; margin-bottom: 0.5em; }
h2 { border-bottom: 2px solid #e4ebf2; padding-bottom: 4px; color: #2b5b84; }
figure { margin: 18px 0; text-align: center; page-break-inside: avoid; }
figure img { max-width: 100%; height: auto; border: 1px solid #e1e8f0; border-radius: 6px; padding: 4px; background: #fff; }
figcaption { font-size: 0.86rem; color: #5a6772; font-style: italic; margin-top: 6px; }
table { width: 100%; border-collapse: collapse; margin: 14px 0; font-size: 0.88rem; }
th { background: #1b365d; color: #fff; text-align: left; padding: 8px 10px; font-weight: 600; }
td { border-bottom: 1px solid #d9e2ec; padding: 7px 10px; vertical-align: top; }
tr:nth-child(even) td { background: #f8fafc; }
.table-wrap { overflow-x: auto; }
.note { font-size: 0.82rem; color: #627d98; font-style: italic; margin-top: -8px; margin-bottom: 14px; }
.insight { padding: 8px 12px; margin: 6px 0; border-left: 4px solid #2b5b84; background: #f4f7fa; border-radius: 0 4px 4px 0; }
.insight.warn { border-left-color: #d97706; background: #fff8eb; }
pre { background: #f4f7fa; border: 1px solid #d9e2ec; padding: 12px; border-radius: 6px; overflow-x: auto; font-size: 0.84rem; }
code { background: #eef2f7; padding: 1px 5px; border-radius: 3px; font-family: Consolas, monospace; font-size: 0.9em; }
hr { border: none; border-top: 1px solid #d9e2ec; margin: 20px 0; }
footer { margin-top: 32px; padding-top: 12px; border-top: 1px solid #d9e2ec; font-size: 0.82rem; color: #7b8794; text-align: center; }
@media print {
  body { background: #fff; padding: 0; }
  .container { box-shadow: none; padding: 0; max-width: 100%; }
  figure, table { page-break-inside: avoid; }
}
"""


def _spans_to_html(text: str) -> str:
    out = []
    for kind, chunk in parse_inline_spans(text):
        esc = _html.escape(chunk)
        if kind == "bold":
            out.append(f"<strong>{esc}</strong>")
        elif kind == "italic":
            out.append(f"<em>{esc}</em>")
        elif kind == "code":
            out.append(f"<code>{esc}</code>")
        else:
            out.append(esc)
    return "".join(out)


def _render_table_html(headers: list[str], rows: list[list[str]], note: str = "") -> str:
    ths = "".join(f"<th>{_html.escape(h)}</th>" for h in headers)
    trs = []
    for r in rows:
        tds = "".join(f"<td>{_html.escape(r[j] if j < len(r) else '')}</td>" for j in range(len(headers)))
        trs.append(f"<tr>{tds}</tr>")
    note_html = f'<p class="note">{_html.escape(note)}</p>' if note else ""
    return f'<div class="table-wrap"><table><thead><tr>{ths}</tr></thead><tbody>{"".join(trs)}</tbody></table></div>{note_html}'


def _render_standalone_table_html(tbl: TableItem) -> str:
    return (
        f"<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'>"
        f"<title>{_html.escape(tbl.title)}</title><style>{_HTML_CSS}</style></head><body>"
        f"<div class='container'><h1>{_html.escape(tbl.title)}</h1>"
        f"{_render_table_html(tbl.headers, tbl.rows, tbl.note)}</div></body></html>"
    )


def export_html(bundle: ReportBundle, path: str) -> None:
    """Export full ReportBundle to a self-contained single-file HTML report."""
    parts = [
        "<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'>",
        f"<title>{_html.escape(bundle.title)}</title>",
        f"<style>{_HTML_CSS}</style></head><body><div class='container'>",
        "<div class='banner'>",
        f"<h1>{_html.escape(bundle.title)}</h1>",
        f"<div class='sub'>{_html.escape(bundle.subtitle)} &nbsp;|&nbsp; Generated {_html.escape(bundle.generated_at)}</div>",
        "</div>",
    ]

    if bundle.metadata:
        parts.append("<div class='meta-grid'>")
        for k, v in bundle.metadata:
            parts.append(
                f"<div class='meta-card'><div class='k'>{_html.escape(k)}</div>"
                f"<div class='v'>{_html.escape(v)}</div></div>"
            )
        parts.append("</div>")

    chart_map = {ch.chart_id.upper(): ch for ch in bundle.charts}
    placed_charts: set[str] = set()

    def _chart_html(ch: ChartItem) -> str:
        b64 = base64.b64encode(ch.png_bytes).decode("ascii")
        cap = f"Figure: {ch.title}" + (f" — {ch.caption}" if ch.caption else "")
        return (
            f"<figure><img src='data:image/png;base64,{b64}' alt='{_html.escape(ch.title)}'>"
            f"<figcaption>{_html.escape(cap)}</figcaption></figure>"
        )

    if bundle.ai_narrative.strip():
        in_ul = False
        in_ol = False

        def close_lists():
            nonlocal in_ul, in_ol
            if in_ul:
                parts.append("</ul>")
                in_ul = False
            if in_ol:
                parts.append("</ol>")
                in_ol = False

        for blk in parse_markdown_blocks(bundle.ai_narrative):
            kind = blk[0]
            if kind != "bullet" and in_ul:
                parts.append("</ul>")
                in_ul = False
            if kind != "numbered" and in_ol:
                parts.append("</ol>")
                in_ol = False

            if kind in ("h1", "h2", "h3"):
                parts.append(f"<{kind}>{_spans_to_html(blk[1])}</{kind}>")
            elif kind == "para":
                parts.append(f"<p>{_spans_to_html(blk[1])}</p>")
            elif kind == "bullet":
                if not in_ul:
                    parts.append("<ul>")
                    in_ul = True
                parts.append(f"<li>{_spans_to_html(blk[1])}</li>")
            elif kind == "numbered":
                if not in_ol:
                    parts.append("<ol>")
                    in_ol = True
                parts.append(f"<li>{_spans_to_html(blk[2])}</li>")
            elif kind == "hr":
                parts.append("<hr>")
            elif kind == "codeblock":
                parts.append(f"<pre>{_html.escape(blk[1])}</pre>")
            elif kind == "table":
                parts.append(_render_table_html(blk[1], blk[2]))
            elif kind == "chart":
                cid = blk[1].upper()
                if cid in chart_map and cid not in placed_charts:
                    parts.append(_chart_html(chart_map[cid]))
                    placed_charts.add(cid)
        close_lists()

    rem = [ch for ch in bundle.charts if ch.chart_id.upper() not in placed_charts]
    if rem:
        heading = "Visual Appendix" if placed_charts else "Visual Analysis & Charts"
        parts.append(f"<h2>{heading}</h2>")
        for ch in rem:
            parts.append(_chart_html(ch))

    if bundle.insights:
        parts.append("<h2>Automated Data Quality &amp; Statistical Insights</h2>")
        for line in bundle.insights:
            clean = line.strip()
            if not clean:
                continue
            cls = "insight warn" if clean.startswith("!") else "insight"
            parts.append(f"<div class='{cls}'>{_html.escape(clean)}</div>")

    for sec_title, sec_body in bundle.sections:
        if sec_body.strip():
            parts.append(f"<h3>{_html.escape(sec_title)}</h3><pre>{_html.escape(sec_body.strip())}</pre>")

    if bundle.tables:
        parts.append("<h2>Supporting Data &amp; Analysis Tables</h2>")
        for tbl in bundle.tables:
            parts.append(f"<h3>{_html.escape(tbl.title)}</h3>")
            parts.append(_render_table_html(tbl.headers, tbl.rows, tbl.note))

    parts.append(f"<footer>Generated by Data Helper &nbsp;|&nbsp; {_html.escape(bundle.filename)}</footer>")
    parts.append("</div></body></html>")

    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(parts))


# ---------------------------------------------------------------------------
# Full Report Export: 4. Markdown (.md + charts subfolder, ZERO extra deps!)
# ---------------------------------------------------------------------------

def export_markdown(bundle: ReportBundle, path: str) -> None:
    """Export full ReportBundle to Markdown, saving chart PNGs in a sibling folder."""
    base_dir = os.path.dirname(os.path.abspath(path))
    stem = os.path.splitext(os.path.basename(path))[0]
    charts_rel_dir = f"{stem}_charts"
    charts_abs_dir = os.path.join(base_dir, charts_rel_dir)

    chart_paths: dict[str, str] = {}
    if bundle.charts:
        os.makedirs(charts_abs_dir, exist_ok=True)
        for i, ch in enumerate(bundle.charts, 1):
            fname = f"{i:02d}_{sanitize_filename(ch.title)}.png"
            with open(os.path.join(charts_abs_dir, fname), "wb") as fh:
                fh.write(ch.png_bytes)
            chart_paths[ch.chart_id.upper()] = f"{charts_rel_dir}/{fname}"

    lines = [f"# {bundle.title}", f"*{bundle.subtitle} | Generated {bundle.generated_at}*", ""]
    if bundle.metadata:
        lines.append("| Metric | Value |")
        lines.append("| --- | --- |")
        for k, v in bundle.metadata:
            lines.append(f"| {k} | {v} |")
        lines.append("")

    placed: set[str] = set()
    chart_map = {ch.chart_id.upper(): ch for ch in bundle.charts}

    if bundle.ai_narrative.strip():
        def _replace_marker(m):
            cid = f"CHART_{m.group(1)}".upper()
            if cid in chart_map and cid not in placed:
                placed.add(cid)
                ch = chart_map[cid]
                cap = f"{ch.title}" + (f" — {ch.caption}" if ch.caption else "")
                return f"\n![{ch.title}]({chart_paths[cid]})\n*{cap}*\n"
            return ""

        narrative = _INLINE_CHART_RE.sub(_replace_marker, bundle.ai_narrative.strip())
        lines.append(narrative)
        lines.append("")

    rem = [ch for ch in bundle.charts if ch.chart_id.upper() not in placed]
    if rem:
        lines.append("## Visual Appendix" if placed else "## Visual Analysis & Charts")
        lines.append("")
        for ch in rem:
            cid = ch.chart_id.upper()
            cap = f"{ch.title}" + (f" — {ch.caption}" if ch.caption else "")
            lines.append(f"![{ch.title}]({chart_paths[cid]})")
            lines.append(f"*{cap}*")
            lines.append("")

    if bundle.insights:
        lines.append("## Automated Insights")
        lines.append("")
        for ln in bundle.insights:
            if ln.strip():
                lines.append(f"- {ln.strip()}")
        lines.append("")

    for sec_title, sec_body in bundle.sections:
        if sec_body.strip():
            lines.append(f"### {sec_title}")
            lines.append("```")
            lines.append(sec_body.strip())
            lines.append("```")
            lines.append("")

    if bundle.tables:
        lines.append("## Supporting Data & Analysis Tables")
        lines.append("")
        for tbl in bundle.tables:
            lines.append(f"### {tbl.title}")
            lines.append("")
            lines.append(table_item_to_markdown(tbl))
            lines.append("")

    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines))


# ---------------------------------------------------------------------------
# Full Report Export: 5. Multi-Sheet Excel Workbook (.xlsx)
# ---------------------------------------------------------------------------

def export_excel_workbook(bundle: ReportBundle, path: str) -> None:
    """Export cleaned data, stats, insights, AI report, analysis tables, and charts to .xlsx."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
    except ImportError:
        raise ImportError("Excel workbook export needs openpyxl: pip install openpyxl")

    wb = Workbook()
    used_sheets: set[str] = set()

    # 1. Executive Summary sheet
    ws = wb.active
    ws.title = sanitize_sheet_name("Summary", used_sheets)
    title_font = Font(bold=True, size=15, color="FFFFFF")
    sec_font = Font(bold=True, size=11, color="1B365D")
    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    light_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")

    ws["A1"] = bundle.title
    ws["A1"].font = title_font
    ws["A1"].fill = navy_fill
    ws["B1"].fill = navy_fill
    ws["A2"] = f"{bundle.subtitle} | Generated {bundle.generated_at}"
    ws["A2"].font = Font(italic=True, color="5A6772")

    row = 4
    if bundle.metadata:
        ws.cell(row=row, column=1, value="Metadata").font = sec_font
        row += 1
        for k, v in bundle.metadata:
            c1 = ws.cell(row=row, column=1, value=k)
            c2 = ws.cell(row=row, column=2, value=v)
            c1.font = Font(bold=True)
            c1.fill = light_fill
            c2.fill = light_fill
            row += 1
        row += 1

    if bundle.insights:
        ws.cell(row=row, column=1, value="Automated Insights").font = sec_font
        row += 1
        for ln in bundle.insights:
            if ln.strip():
                ws.cell(row=row, column=1, value=ln.strip())
                row += 1
        row += 1

    if bundle.ai_narrative.strip():
        ws.cell(row=row, column=1, value="AI Report Narrative").font = sec_font
        row += 1
        for para in bundle.ai_narrative.strip().split("\n"):
            cell = ws.cell(row=row, column=1, value=para)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            row += 1

    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 60

    # 2. Cleaned Data sheet
    if bundle.raw_df is not None:
        ws_data = wb.create_sheet(sanitize_sheet_name("Data", used_sheets))
        _write_styled_excel_sheet(ws_data, bundle.raw_df, include_index=False)

    # 3. Analysis & Statistics tables
    for tbl in bundle.tables:
        ws_t = wb.create_sheet(sanitize_sheet_name(tbl.name, used_sheets))
        if tbl.df is not None:
            has_named_idx = (
                len(tbl.headers) == len(tbl.df.columns) + 1
            )
            _write_styled_excel_sheet(ws_t, tbl.df, include_index=has_named_idx)
        else:
            ws_t.append(tbl.headers)
            for r in tbl.rows:
                ws_t.append(r)

    # 4. Charts sheet (requires Pillow inside openpyxl; skip gracefully if missing)
    if bundle.charts:
        ws_ch = wb.create_sheet(sanitize_sheet_name("Charts", used_sheets))
        ws_ch["A1"] = "Embedded Charts"
        ws_ch["A1"].font = sec_font
        try:
            from openpyxl.drawing.image import Image as XLImage
            cur_row = 3
            for ch in bundle.charts:
                ws_ch.cell(row=cur_row, column=1, value=ch.title).font = Font(bold=True, size=11, color="1B365D")
                img = XLImage(io.BytesIO(ch.png_bytes))
                # Scale to reasonable Excel width (~640px)
                if img.width > 680:
                    ratio = 680.0 / img.width
                    img.width = int(img.width * ratio)
                    img.height = int(img.height * ratio)
                ws_ch.add_image(img, f"A{cur_row + 1}")
                cur_row += max(22, int(img.height / 18) + 4)
        except Exception:
            ws_ch["A3"] = "Install Pillow (pip install pillow) to embed PNG charts directly into Excel."

    wb.save(path)


# ---------------------------------------------------------------------------
# Full Report Export: 6. PowerPoint Slide Deck (.pptx)
# ---------------------------------------------------------------------------

def export_pptx(bundle: ReportBundle, path: str) -> None:
    """Export ReportBundle to a widescreen PowerPoint (.pptx) presentation."""
    try:
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.util import Inches, Pt
    except ImportError:
        raise ImportError("PowerPoint export needs python-pptx: pip install python-pptx")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    NAVY = RGBColor(0x1B, 0x36, 0x5D)
    BLUE = RGBColor(0x2B, 0x5B, 0x84)
    TEXT = RGBColor(0x1F, 0x29, 0x33)
    MUTED = RGBColor(0x5A, 0x67, 0x72)

    def _add_header_bar(slide, title_text: str):
        tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.35), Inches(12.1), Inches(0.7))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = title_text
        r.font.size = Pt(24)
        r.font.bold = True
        r.font.color.rgb = NAVY

    # Slide 1: Cover
    s0 = prs.slides.add_slide(blank_layout)
    tb = s0.shapes.add_textbox(Inches(0.9), Inches(1.8), Inches(11.5), Inches(1.6))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = bundle.title
    r.font.size = Pt(38)
    r.font.bold = True
    r.font.color.rgb = NAVY

    p2 = tf.add_paragraph()
    p2.space_before = Pt(14)
    r2 = p2.add_run()
    r2.text = f"{bundle.subtitle}\nGenerated {bundle.generated_at}"
    r2.font.size = Pt(16)
    r2.font.color.rgb = MUTED

    if bundle.metadata:
        mb = s0.shapes.add_textbox(Inches(0.9), Inches(4.4), Inches(11.5), Inches(2.2))
        mtf = mb.text_frame
        mtf.word_wrap = True
        for idx, (k, v) in enumerate(bundle.metadata[:8]):
            mp = mtf.paragraphs[0] if idx == 0 else mtf.add_paragraph()
            rk = mp.add_run()
            rk.text = f"{k}: "
            rk.font.bold = True
            rk.font.size = Pt(13)
            rk.font.color.rgb = BLUE
            rv = mp.add_run()
            rv.text = v
            rv.font.size = Pt(13)
            rv.font.color.rgb = TEXT

    # Slides from AI narrative (grouped by headings)
    if bundle.ai_narrative.strip():
        cur_heading = "AI Analysis Summary"
        cur_items: list[str] = []

        def flush_text_slide():
            nonlocal cur_items
            if not cur_items:
                return
            # Split into chunks of 7 bullets per slide
            for start in range(0, len(cur_items), 7):
                chunk = cur_items[start : start + 7]
                sl = prs.slides.add_slide(blank_layout)
                suffix = f" ({start // 7 + 1})" if len(cur_items) > 7 else ""
                _add_header_bar(sl, cur_heading + suffix)
                box = sl.shapes.add_textbox(Inches(0.75), Inches(1.25), Inches(11.8), Inches(5.7))
                btf = box.text_frame
                btf.word_wrap = True
                for i, item in enumerate(chunk):
                    bp = btf.paragraphs[0] if i == 0 else btf.add_paragraph()
                    bp.space_after = Pt(10)
                    rr = bp.add_run()
                    rr.text = "• " + item[:340]
                    rr.font.size = Pt(15)
                    rr.font.color.rgb = TEXT
            cur_items = []

        for blk in parse_markdown_blocks(bundle.ai_narrative):
            kind = blk[0]
            if kind in ("h1", "h2"):
                flush_text_slide()
                cur_heading = blk[1]
            elif kind == "h3":
                cur_items.append(blk[1])
            elif kind in ("para", "bullet"):
                cur_items.append("".join(c for _, c in parse_inline_spans(blk[1])))
            elif kind == "numbered":
                cur_items.append(f"{blk[1]} " + "".join(c for _, c in parse_inline_spans(blk[2])))
        flush_text_slide()

    # One slide per chart (fit proportionally inside 11.6 x 5.2 inches, centered)
    for ch in bundle.charts:
        sl = prs.slides.add_slide(blank_layout)
        _add_header_bar(sl, ch.title)
        pw, ph = _png_size(ch.png_bytes)
        max_w, max_h = 11.6, 5.2
        scale = min(max_w / pw, max_h / ph)
        w_in, h_in = pw * scale, ph * scale
        left_in = (13.333 - w_in) / 2.0
        top_in = 1.2 + (max_h - h_in) / 2.0
        sl.shapes.add_picture(io.BytesIO(ch.png_bytes), Inches(left_in), Inches(top_in),
                              width=Inches(w_in), height=Inches(h_in))
        if ch.caption:
            cb = sl.shapes.add_textbox(Inches(0.8), Inches(6.6), Inches(11.7), Inches(0.65))
            ctf = cb.text_frame
            ctf.word_wrap = True
            cp = ctf.paragraphs[0]
            cr = cp.add_run()
            cr.text = ch.caption
            cr.font.size = Pt(12)
            cr.font.italic = True
            cr.font.color.rgb = MUTED

    # Automated Insights slide
    if bundle.insights:
        sl = prs.slides.add_slide(blank_layout)
        _add_header_bar(sl, "Automated Data Quality & Insights")
        box = sl.shapes.add_textbox(Inches(0.75), Inches(1.25), Inches(11.8), Inches(5.7))
        btf = box.text_frame
        btf.word_wrap = True
        for i, ln in enumerate(bundle.insights[:10]):
            bp = btf.paragraphs[0] if i == 0 else btf.add_paragraph()
            bp.space_after = Pt(8)
            rr = bp.add_run()
            rr.text = ln.strip()
            rr.font.size = Pt(14)
            rr.font.color.rgb = TEXT

    prs.save(path)


# ---------------------------------------------------------------------------
# Full Bundle Export: 7. JSON & 8. SQLite (ZERO extra deps!)
# ---------------------------------------------------------------------------

def export_json_bundle(bundle: ReportBundle, path: str) -> None:
    """Export full analysis bundle (metadata, insights, AI narrative, tables) as structured JSON."""
    payload = {
        "title": bundle.title,
        "subtitle": bundle.subtitle,
        "generated_at": bundle.generated_at,
        "filename": bundle.filename,
        "metadata": dict(bundle.metadata),
        "ai_narrative": bundle.ai_narrative,
        "insights": bundle.insights,
        "sections": {k: v for k, v in bundle.sections},
        "charts": [{"id": c.chart_id, "title": c.title, "source": c.source, "caption": c.caption}
                   for c in bundle.charts],
        "tables": {
            t.name: {
                "title": t.title,
                "headers": t.headers,
                "rows": [dict(zip(t.headers, r)) for r in t.rows],
                "note": t.note,
            }
            for t in bundle.tables
        },
    }
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, indent=2, ensure_ascii=False)


def export_sqlite_bundle(bundle: ReportBundle, path: str) -> None:
    """Export cleaned dataset and all computed analysis tables into a single SQLite .db file."""
    if os.path.exists(path):
        os.remove(path)
    conn = sqlite3.connect(path)
    try:
        conn.execute("CREATE TABLE report_meta (key TEXT, value TEXT)")
        meta_rows = [
            ("title", bundle.title),
            ("generated_at", bundle.generated_at),
            ("filename", bundle.filename),
        ] + list(bundle.metadata)
        if bundle.ai_narrative.strip():
            meta_rows.append(("ai_narrative", bundle.ai_narrative))
        if bundle.insights:
            meta_rows.append(("insights", "\n".join(bundle.insights)))
        conn.executemany("INSERT INTO report_meta VALUES (?, ?)", meta_rows)

        if bundle.raw_df is not None:
            _prep_df_for_sqlite(bundle.raw_df).to_sql("data", conn, index=False, if_exists="replace")

        used = {"report_meta", "data"}
        for tbl in bundle.tables:
            tname = re.sub(r"[^\w]+", "_", tbl.name.lower()).strip("_") or "table"
            if tname in used:
                tname = f"{tname}_{len(used)}"
            used.add(tname)
            if tbl.df is not None:
                d = tbl.df
                has_idx = len(tbl.headers) == len(d.columns) + 1
                if has_idx:
                    d = d.reset_index()
                _prep_df_for_sqlite(d).to_sql(tname, conn, index=False, if_exists="replace")
        conn.commit()
    finally:
        conn.close()


def now_timestamp() -> str:
    return _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
