"""Modul BI Dashboard (Ultimul Capitol — Proiect SAD / Lab 6 OLAP & DWH):
1. Modelare automată Star Schema (Fact_Sales, Dim_Customers, Dim_Products, Dim_Stores, Dim_Date, Exchange_Rates)
   din orice set de date încărcat în aplicație (ex: Superstore sales dataset.csv, vanzari_vinuri_tema2.csv etc.),
   cu relații directe 1 -> * către Fact_Sales (evitând capcana ierarhiilor nelegate tip DimGeography).
2. Motor analitic cu cele 40 de măsuri echivalente DAX + măsuri în cascadă + comutare agregare KPI SUM vs AVERAGE.
3. Vizualizare nativă multi-pagină în Tkinter/Matplotlib (7 pagini BI interactive cu slicere globale).
4. Export Dashboard Web Interactiv (.html) stil Power BI (7 pagini, slicere live, comutator KPI SUM/AVERAGE,
   matrici OLAP ierarhice cu expand/collapse [+] / [-], hartă Choropleth/Color Saturation, drillthrough produs).
5. Generator Power BI Web (.xlsx cu tabele OpenXML Star Schema native pentru upload direct în app.powerbi.com pe Linux)
   + Generator Power BI Template (.pbit PBIR v2.0 / TOM 1606) + CSV-uri Star Schema & documentație DAX.
"""

from __future__ import annotations

import base64
from collections import Counter, defaultdict
import csv
from datetime import date, datetime, timedelta
import hashlib
import html as _html
import io
import json
import math
import os
import re
import struct
import zipfile
import zlib

from filtered_exports import RO_GEO_CACHE, _normalize_geo_key, serve_and_open_html


# ---------------------------------------------------------------------------
# 1. Constante pagini BI, roluri semantice și coordonate geografice offline
# ---------------------------------------------------------------------------

BI_PAGES: list[tuple[str, str]] = [
    ("overview", "1. Overview"),
    ("time", "2. Time & Trends"),
    ("products", "3. Products & ABC"),
    ("customers", "4. Customers"),
    ("stores", "5. Stores & Channels"),
    ("online", "6. Online & Delivery"),
    ("scenarios", "7. Scenarios & Currency"),
]

BI_ROLE_DEFS: list[tuple[str, str]] = [
    ("order_id", "ID Comandă (Order ID)"),
    ("order_date", "Dată Comandă (Order Date)"),
    ("delivery_date", "Dată Livrare (Ship/Delivery Date)"),
    ("revenue", "Venit / Vânzări (Sales/Revenue)"),
    ("profit", "Profit (opțional)"),
    ("cost", "Cost (opțional)"),
    ("price", "Preț Unitar (opțional)"),
    ("quantity", "Cantitate (Quantity)"),
    ("product_name", "Produs (Product Name)"),
    ("category", "Categorie (Category)"),
    ("subcategory", "Subcategorie / Brand"),
    ("customer_name", "Client (Customer)"),
    ("segment", "Segment Client (Segment)"),
    ("state", "Regiune / Stat (Region/State)"),
    ("city", "Oraș (City)"),
    ("country", "Țară (Country)"),
    ("channel", "Canal / Livrare (Channel/Ship Mode)"),
]

# Rate de schimb de referință raportate la 1 USD (pentru conversie relativă între oricare două monede)
FX_PER_USD: dict[str, float] = {
    "USD": 1.0000,
    "EUR": 0.9200,
    "RON": 4.5800,
    "GBP": 0.7900,
    "CAD": 1.3600,
    "AUD": 1.5200,
}

# Coordonate offline (SUA state, țări UE/globale + localități/regiuni din România prin RO_GEO_CACHE)
WORLD_AND_US_GEO: dict[str, tuple[float, float]] = {
    # US States
    "alabama": (32.8067, -86.7911), "alaska": (61.3707, -152.4044), "arizona": (33.7298, -111.4312),
    "arkansas": (34.9697, -92.3731), "california": (36.1162, -119.6816), "colorado": (39.0598, -105.3111),
    "connecticut": (41.5978, -72.7554), "delaware": (39.3185, -75.5071), "district of columbia": (38.9072, -77.0369),
    "florida": (27.7663, -81.6868), "georgia": (33.0406, -83.6431), "hawaii": (21.0943, -157.4983),
    "idaho": (44.2405, -114.4788), "illinois": (40.3495, -88.9861), "indiana": (39.8494, -86.2583),
    "iowa": (42.0115, -93.2105), "kansas": (38.5266, -96.7265), "kentucky": (37.6681, -84.6701),
    "louisiana": (31.1695, -91.8678), "maine": (44.6939, -69.3819), "maryland": (39.0639, -76.8021),
    "massachusetts": (42.2302, -71.5301), "michigan": (43.3266, -84.5361), "minnesota": (45.6945, -93.9002),
    "mississippi": (32.7416, -89.6787), "missouri": (38.4561, -92.2884), "montana": (46.9219, -110.4544),
    "nebraska": (41.1254, -98.2681), "nevada": (38.3135, -117.0554), "new hampshire": (43.4525, -71.5639),
    "new jersey": (40.2989, -74.5210), "new mexico": (34.8405, -106.2485), "new york": (42.1657, -74.9481),
    "north carolina": (35.6301, -79.8064), "north dakota": (47.5289, -99.7840), "ohio": (40.3888, -82.7649),
    "oklahoma": (35.5653, -96.9289), "oregon": (44.5720, -122.0709), "pennsylvania": (40.5908, -77.2098),
    "rhode island": (41.6809, -71.5118), "south carolina": (33.8569, -80.9450), "south dakota": (44.2998, -99.4388),
    "tennessee": (35.7478, -86.6923), "texas": (31.0545, -97.5635), "utah": (40.1500, -111.8624),
    "vermont": (44.0459, -72.7107), "virginia": (37.7693, -78.1700), "washington": (47.4009, -121.4905),
    "west virginia": (38.4912, -80.9545), "wisconsin": (44.2685, -89.6165), "wyoming": (42.7560, -107.3025),
    # US Regions
    "west": (37.8, -119.4), "east": (40.7, -74.0), "central": (41.8, -87.6), "south": (33.7, -84.4),
    # Countries (EU27 + Global)
    "romania": (45.9432, 24.9668), "united states": (39.8283, -98.5795), "usa": (39.8283, -98.5795),
    "united kingdom": (54.7024, -3.2766), "uk": (54.7024, -3.2766), "germany": (51.1657, 10.4515),
    "france": (46.2276, 2.2137), "italy": (41.8719, 12.5674), "spain": (40.4637, -3.7492),
    "netherlands": (52.1326, 5.2913), "belgium": (50.5039, 4.4699), "austria": (47.5162, 14.5501),
    "poland": (51.9194, 19.1451), "sweden": (60.1282, 18.6435), "denmark": (56.2639, 9.5018),
    "finland": (61.9241, 25.7482), "ireland": (53.1424, -7.6921), "portugal": (39.3999, -8.2245),
    "greece": (39.0742, 21.8243), "czechia": (49.8175, 15.4730), "czech republic": (49.8175, 15.4730),
    "hungary": (47.1625, 19.5033), "bulgaria": (42.7339, 25.4858), "croatia": (45.1000, 15.2000),
    "slovakia": (48.6690, 19.6990), "slovenia": (46.1512, 14.9955), "lithuania": (55.1694, 23.8813),
    "latvia": (56.8796, 24.6032), "estonia": (58.5953, 25.0136), "luxembourg": (49.8153, 6.1296),
    "malta": (35.9375, 14.3754), "cyprus": (35.1264, 33.4299), "canada": (56.1304, -106.3468),
    "australia": (-25.2744, 133.7751), "switzerland": (46.8182, 8.2275), "norway": (60.4720, 8.4689),
    "serbia": (44.0165, 21.0059), "moldova": (47.4116, 28.3699), "scotland": (56.4907, -4.2026),
    # Denumiri țări în limba română (compatibil și cu seturile EU / diaspora Lab 6)
    "marea britanie": (54.7024, -3.2766), "germania": (51.1657, 10.4515), "italia": (41.8719, 12.5674),
    "franta": (46.2276, 2.2137), "spania": (40.4637, -3.7492), "elvetia": (46.8182, 8.2275),
    "belgia": (50.5039, 4.4699), "ungaria": (47.1625, 19.5033), "grecia": (39.0742, 21.8243),
    "olanda": (52.1326, 5.2913), "portugalia": (39.3999, -8.2245), "danemarca": (56.2639, 9.5018),
    "norvegia": (60.4720, 8.4689), "polonia": (51.9194, 19.1451), "suedia": (60.1282, 18.6435),
    "cehia": (49.8175, 15.4730), "irlanda": (53.1424, -7.6921), "lituania": (55.1694, 23.8813),
    "luxemburg": (49.8153, 6.1296), "scotia": (56.4907, -4.2026), "cipru": (35.1264, 33.4299),
    "finlanda": (61.9241, 25.7482),
    # Extra județe RO
    "alba": (46.0667, 23.5833), "arges": (44.8565, 24.8692), "bihor": (47.0722, 21.9211),
    "bistrita-nasaud": (47.1333, 24.5000), "braila": (45.2692, 27.9575), "calarasi": (44.2000, 27.3333),
    "caras-severin": (45.3000, 21.8833), "covasna": (45.8667, 25.7833), "dambovita": (44.9250, 25.4567),
    "dolj": (44.3302, 23.7949), "giurgiu": (43.9037, 25.9699), "gorj": (45.0378, 23.2747),
    "harghita": (46.3600, 25.8000), "hunedoara": (45.8800, 22.9000), "ilfov": (44.5300, 26.1300),
    "mehedinti": (44.6369, 22.6597), "mures": (46.5386, 24.5514), "olt": (44.4300, 24.3600),
    "prahova": (44.9462, 26.0254), "salaj": (47.1911, 23.0572), "teleorman": (43.9700, 25.3300),
    "tulcea": (45.1786, 28.8053), "valcea": (45.1047, 24.3756), "vaslui": (46.6407, 27.7276),
}

RO_REGIONS_SET = {
    "transilvania", "moldova", "muntenia", "dobrogea", "oltenia",
    "banat", "crisana", "maramures", "bucovina", "bucuresti",
}

RO_REGION_HUBS: dict[str, list[tuple[str, str]]] = {
    "transilvania": [("Cluj-Napoca", "CJ"), ("Brașov", "BV"), ("Sibiu", "SB"), ("Târgu Mureș", "MS")],
    "moldova": [("Iași", "IS"), ("Suceava", "SV"), ("Bacău", "BC"), ("Piatra Neamț", "NT")],
    "muntenia": [("București", "B"), ("Ploiești", "PH"), ("Pitești", "AG"), ("Buzău", "BZ")],
    "dobrogea": [("Constanța", "CT"), ("Tulcea", "TL")],
    "oltenia": [("Craiova", "DJ"), ("Râmnicu Vâlcea", "VL")],
    "banat": [("Timișoara", "TM"), ("Arad", "AR")],
    "crisana": [("Oradea", "BH")],
    "maramures": [("Baia Mare", "MM"), ("Satu Mare", "SM")],
    "bucovina": [("Suceava", "SV"), ("Rădăuți", "SV")],
}

US_STATE_CODES: dict[str, str] = {
    "Alabama": "AL", "Alaska": "AK", "Arizona": "AZ", "Arkansas": "AR", "California": "CA",
    "Colorado": "CO", "Connecticut": "CT", "Delaware": "DE", "District of Columbia": "DC",
    "Florida": "FL", "Georgia": "GA", "Hawaii": "HI", "Idaho": "ID", "Illinois": "IL",
    "Indiana": "IN", "Iowa": "IA", "Kansas": "KS", "Kentucky": "KY", "Louisiana": "LA",
    "Maine": "ME", "Maryland": "MD", "Massachusetts": "MA", "Michigan": "MI", "Minnesota": "MN",
    "Mississippi": "MS", "Missouri": "MO", "Montana": "MT", "Nebraska": "NE", "Nevada": "NV",
    "New Hampshire": "NH", "New Jersey": "NJ", "New Mexico": "NM", "New York": "NY",
    "North Carolina": "NC", "North Dakota": "ND", "Ohio": "OH", "Oklahoma": "OK", "Oregon": "OR",
    "Pennsylvania": "PA", "Rhode Island": "RI", "South Carolina": "SC", "South Dakota": "SD",
    "Tennessee": "TN", "Texas": "TX", "Utah": "UT", "Vermont": "VT", "Virginia": "VA",
    "Washington": "WA", "West Virginia": "WV", "Wisconsin": "WI", "Wyoming": "WY",
}

MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
WEEKDAY_ABBR = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]


# ---------------------------------------------------------------------------
# 2. Funcții utilitare (conversie date, parsing numere, hashing determinist, geo)
# ---------------------------------------------------------------------------

def _det_hash(text: str) -> int:
    """Hash determinist pe 32 de biți (stabil între sesiuni Python, spre deosebire de hash())."""
    return int.from_bytes(hashlib.md5(text.encode("utf-8", errors="replace")).digest()[:4], "little")


def _to_float(val) -> float | None:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        if isinstance(val, bool) or math.isnan(val) or math.isinf(val):
            return None
        return float(val)
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "null", "n/a", "-"):
        return None
    s = re.sub(r"[$€£¥]|RON|lei|USD|EUR", "", s, flags=re.IGNORECASE).strip()
    s = s.replace(" ", "")
    # Tratare separatoare mii/zecimale (ex: 1,234.56 vs 1.234,56)
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) in (1, 2):
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        v = float(s)
        return None if (math.isnan(v) or math.isinf(v)) else v
    except ValueError:
        return None


def _detect_slash_dayfirst(raw_values: list) -> bool:
    """Detectează automat dacă datele cu '/' sunt DD/MM/YYYY (ex: Superstore 16/6/2016) sau MM/DD/YYYY."""
    first_gt_12 = 0
    second_gt_12 = 0
    for v in raw_values[:800]:
        if v is None:
            continue
        s = str(v).strip().split(" ")[0]
        if "/" in s:
            parts = s.split("/")
            if len(parts) == 3 and parts[0].isdigit() and parts[1].isdigit():
                a, b = int(parts[0]), int(parts[1])
                if 13 <= a <= 31:
                    first_gt_12 += 1
                if 13 <= b <= 31:
                    second_gt_12 += 1
    if first_gt_12 > 0 and second_gt_12 == 0:
        return True
    if second_gt_12 > 0 and first_gt_12 == 0:
        return False
    return True


def _parse_date_val(val, dayfirst: bool = True) -> date | None:
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    # Pandas Timestamp / numpy datetime64
    if hasattr(val, "to_pydatetime"):
        try:
            return val.to_pydatetime().date()
        except Exception:
            pass
    s = str(val).strip()
    if not s or s.lower() in ("nan", "nat", "none", "null"):
        return None
    s_date = s.split(" ")[0].split("T")[0]
    # YYYY-MM-DD sau YYYY/MM/DD
    m_iso = re.match(r"^(\d{4})[-/.](\d{1,2})(?:[-/.](\d{1,2}))?$", s_date)
    if m_iso:
        y, mo = int(m_iso.group(1)), int(m_iso.group(2))
        dy = int(m_iso.group(3)) if m_iso.group(3) else 1
        try:
            return date(y, mo, dy)
        except ValueError:
            return None
    # DD/MM/YYYY sau MM/DD/YYYY (inclusiv cu '-')
    m_sl = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$", s_date)
    if m_sl:
        p1, p2, y = int(m_sl.group(1)), int(m_sl.group(2)), int(m_sl.group(3))
        if y < 100:
            y += 2000 if y < 70 else 1900
        orders = [(p2, p1), (p1, p2)] if dayfirst else [(p1, p2), (p2, p1)]
        for mo, dy in orders:
            if 1 <= mo <= 12 and 1 <= dy <= 31:
                try:
                    return date(y, mo, dy)
                except ValueError:
                    continue
    # Doar an (ex: 2023 în seturi macroeconomice EU27)
    if re.match(r"^(19\d{2}|20\d{2})$", s_date):
        return date(int(s_date), 1, 1)
    return None


def lookup_geo_offline(*names: str) -> tuple[float, float] | None:
    """Caută rapid coordonatele (lat, lon) în cache-ul local RO + US States + Țări globale."""
    for raw in names:
        if not raw:
            continue
        k = _normalize_geo_key(raw)
        if not k or k in ("(none)", "online", "n/a", "unknown"):
            continue
        if k in RO_GEO_CACHE:
            return RO_GEO_CACHE[k]
        if k in WORLD_AND_US_GEO:
            return WORLD_AND_US_GEO[k]
        # Căutare pe bucăți separate prin virgulă / cratimă
        for token in re.split(r"[,;/()-]+", k):
            t = token.strip()
            if t in RO_GEO_CACHE:
                return RO_GEO_CACHE[t]
            if t in WORLD_AND_US_GEO:
                return WORLD_AND_US_GEO[t]
    return None


_GEO_ACRONYMS = {"USA", "UK", "EU", "UAE", "US", "RO", "DC"}
_GEO_LOWER_WORDS = {"of", "de", "la", "si", "și", "cel", "din", "and"}


def _clean_text_val(raw: object, default: str = "") -> str:
    """Curăță șiruri goale / NaN / spații multiple într-un câmp textual."""
    if raw is None or (isinstance(raw, float) and math.isnan(raw)):
        return default
    s = re.sub(r"\s+", " ", str(raw).strip())
    if not s or s.lower() in ("nan", "none", "null"):
        return default
    return s


def _canonicalize_geo_text(raw: object, seen_canon: dict[str, str], default: str = "") -> str:
    """Normalizează majusculele și spațiile redundante în etichetele geografice (ex: AUSTRIA/austria -> Austria),
    păstrând diacriticele și acronimele consacrate (USA, UK, DC).
    """
    s = _clean_text_val(raw, default)
    if not s:
        return ""
    cf = s.casefold()
    if cf in seen_canon:
        return seen_canon[cf]

    has_weird_inner_cap = any(
        any(ch.isupper() for ch in part[1:])
        for word in s.split(" ")
        for part in word.split("-")
        if len(part) > 1 and not (part.startswith(("Mc", "Mac")) and len(part) > 3)
    )
    if s.upper() in _GEO_ACRONYMS:
        norm = s.upper()
    elif s.isupper() or s.islower() or has_weird_inner_cap:
        words_out = []
        for w_idx, word in enumerate(s.split(" ")):
            parts_out = []
            for p_idx, part in enumerate(word.split("-")):
                if not part:
                    parts_out.append(part)
                elif part.upper() in _GEO_ACRONYMS:
                    parts_out.append(part.upper())
                elif (w_idx > 0 or p_idx > 0) and part.casefold() in _GEO_LOWER_WORDS:
                    parts_out.append(part.casefold())
                else:
                    parts_out.append(part[0].upper() + part[1:].casefold())
            words_out.append("-".join(parts_out))
        norm = " ".join(words_out)
    else:
        norm = s

    seen_canon[cf] = norm
    return norm


def _infer_continent(country_val: str) -> str:
    """Deduce continentul din numele țării, evitând clasificarea greșită (ex: Australia -> Oceania)."""
    clow = country_val.strip().lower()
    if clow in ("united states", "united states of america", "usa", "us", "canada", "mexico"):
        return "North America"
    if clow in ("australia", "new zealand"):
        return "Oceania"
    if clow in ("brazil", "argentina", "chile", "colombia", "peru"):
        return "South America"
    if clow in ("china", "japan", "india", "south korea", "singapore"):
        return "Asia"
    return "Europe"


def _extract_records(data) -> tuple[list[str], list[dict]]:
    """Acceptă pandas.DataFrame, cale către fișier CSV sau listă de dicționare."""
    if isinstance(data, str):
        with open(data, encoding="utf-8-sig", errors="replace") as fh:
            reader = csv.DictReader(fh)
            cols = [str(c) for c in (reader.fieldnames or [])]
            return cols, list(reader)
    if hasattr(data, "to_dict") and hasattr(data, "columns"):
        cols = [str(c) for c in data.columns]
        recs = data.to_dict(orient="records")
        return cols, recs
    if isinstance(data, list):
        if not data:
            return [], []
        cols = [str(c) for c in data[0].keys()]
        return cols, data
    raise TypeError("Format de date nesuportat pentru BI Dashboard.")


def _quantile(sorted_vals: list[float], q: float) -> float:
    if not sorted_vals:
        return 0.0
    if len(sorted_vals) == 1:
        return sorted_vals[0]
    pos = q * (len(sorted_vals) - 1)
    lo = int(math.floor(pos))
    hi = min(len(sorted_vals) - 1, lo + 1)
    frac = pos - lo
    return sorted_vals[lo] * (1.0 - frac) + sorted_vals[hi] * frac


# ---------------------------------------------------------------------------
# 3. Auto-detecție roluri semantice BI & construire Star Schema
# ---------------------------------------------------------------------------

def guess_bi_roles(columns: list[str], sample_rows: list[dict]) -> dict[str, str]:
    """mapează automat coloanele oricărui CSV/Excel către rolurile Star Schema BI."""
    cols = [str(c) for c in columns]
    low = {c: c.lower().strip() for c in cols}

    num_cols: list[str] = []
    date_cols: list[str] = []
    text_cols: list[str] = []

    for c in cols:
        vals = [r.get(c) for r in sample_rows[:200] if r.get(c) not in (None, "")]
        if not vals:
            text_cols.append(c)
            continue
        num_ok = sum(1 for v in vals if _to_float(v) is not None) / len(vals)
        # Evităm clasificarea numerelor pure drept date (excepție: coloană numită explicit 'year'/'an')
        is_year_name = any(w in low[c] for w in ("year", "yearmonth", "an", "date", "data", "ship", "delivery"))
        if num_ok >= 0.85 and not (any(w in low[c] for w in ("yearmonth", "date", "data", "ship", "delivery")) and num_ok < 0.95):
            if low[c] in ("year", "an") and all(1900 <= (_to_float(v) or 0) <= 2100 for v in vals[:30]):
                date_cols.append(c)
            else:
                num_cols.append(c)
            continue
        df_flag = _detect_slash_dayfirst(vals)
        dt_ok = sum(1 for v in vals[:80] if _parse_date_val(v, df_flag) is not None) / min(len(vals), 80)
        if dt_ok >= 0.75 and (is_year_name or not all(str(v).isdigit() for v in vals[:20])):
            date_cols.append(c)
        else:
            text_cols.append(c)

    def pick(keywords: list[str], pool: list[str], exclude: set[str] | None = None) -> str | None:
        ex = exclude or set()
        # Potrivire exactă mai întâi
        for kw in keywords:
            for c in pool:
                if c not in ex and low[c] == kw:
                    return c
        # Potrivire pe subșir
        for kw in keywords:
            for c in pool:
                if c not in ex and kw in low[c]:
                    return c
        return None

    out: dict[str, str] = {}
    used: set[str] = set()

    def assign(role: str, col: str | None) -> None:
        if col:
            out[role] = col
            used.add(col)

    assign("order_date", pick(["order date", "order_date", "date", "data", "yearmonth", "period", "year"], date_cols)
           or (date_cols[0] if date_cols else None))
    assign("delivery_date", pick(["ship date", "delivery date", "ship_date", "delivery_date", "livrare"], date_cols, used))
    assign("order_id", pick(["order id", "order_id", "invoice", "transaction", "order number", "cmd", "row id"], cols, used))

    # Metrici numerice
    id_like = {c for c in num_cols if any(k in low[c] for k in ("id", "key", "postal", "zip", "code", "row"))}
    metric_pool = [c for c in num_cols if c not in id_like] or num_cols

    assign("revenue", pick(["sales", "revenue", "vanzari", "venit", "total", "amount", "gdp", "value"], metric_pool, used)
           or (metric_pool[0] if metric_pool else None))
    assign("profit", pick(["profit", "beneficiu", "net income"], metric_pool, used))
    assign("cost", pick(["cost", "cogs", "cheltuieli", "expense"], metric_pool, used))
    assign("price", pick(["price", "unit price", "pret", "tarif"], metric_pool, used))
    assign("quantity", pick(["quantity", "qty", "cantitate", "units", "volume"], metric_pool, used))

    # Dimensiuni text / categoriale
    assign("product_name", pick(["product name", "product_name", "product", "produs", "item", "wine", "denumire"], text_cols, used))
    assign("category", pick(["category", "categorie", "department", "sector", "type"], text_cols, used))
    assign("subcategory", pick(["sub-category", "subcategory", "sub_category", "subcategorie", "brand", "marca"], text_cols, used))
    assign("segment", pick(["customer_segment", "customer segment", "segment", "age group", "grup"], text_cols, used))
    assign("customer_name", pick(["customer name", "customer_name", "customer id", "customer", "client", "firm", "companie"], text_cols, used))
    assign("country", pick(["country", "tara", "nation"], text_cols, used))
    assign("state", pick(["state", "judet", "county", "province", "region", "regiune"], text_cols, used))
    assign("city", pick(["city", "oras", "localitate", "town"], text_cols, used))
    assign("channel", pick(["channel", "ship mode", "ship_mode", "canal", "store", "mode"], text_cols, used))

    # Fallback pentru categorii rămase dacă setul are puține coloane text
    rem_text = [c for c in text_cols if c not in used]
    if "category" not in out and rem_text:
        assign("category", rem_text.pop(0))
    if "product_name" not in out and rem_text:
        assign("product_name", rem_text.pop(0))
    if "state" not in out and rem_text:
        assign("state", rem_text.pop(0))

    return out


def build_star_schema(
    data,
    dataset_name: str = "Dataset",
    role_overrides: dict[str, str] | None = None,
) -> dict:
    """Construiește modelul complet Star Schema (Fact_Sales + 5 tabele dimensiune/FX) din orice tabel sursă."""
    cols, raw_rows = _extract_records(data)
    if not raw_rows:
        raise ValueError("Setul de date este gol — încarcă mai întâi un fișier CSV/Excel.")

    roles = guess_bi_roles(cols, raw_rows)
    if role_overrides:
        for k, v in role_overrides.items():
            if v and v != "(none)" and v in cols:
                roles[k] = v
            elif v == "(none)" and k in roles:
                del roles[k]

    # Caz special: serie de timp wide (ex: AusWineSales.csv cu YearMonth + Red, Sparkling, Sweetwhite)
    has_any_dim = any(k in roles for k in ("product_name", "category", "state", "customer_name", "segment"))
    if not has_any_dim and "order_date" in roles:
        dt_col = roles["order_date"]
        wide_metrics = [
            c for c in cols
            if c != dt_col and _to_float(raw_rows[0].get(c)) is not None
        ]
        if len(wide_metrics) >= 2:
            melted: list[dict] = []
            for idx, r in enumerate(raw_rows, 1):
                for m_col in wide_metrics:
                    v = _to_float(r.get(m_col))
                    if v is not None:
                        melted.append({
                            "Order_ID": f"ORD-{idx:04d}",
                            "Date": r.get(dt_col),
                            "Product_Name": f"{m_col} Selection",
                            "Category": m_col,
                            "Sales": v,
                            "Quantity": max(1, int(round(v / 45.0))) if v > 45 else 1,
                        })
            if melted:
                cols = ["Order_ID", "Date", "Product_Name", "Category", "Sales", "Quantity"]
                raw_rows = melted
                roles = guess_bi_roles(cols, raw_rows)

    # Detectăm moneda de bază (RON dacă regiunile/orașele sunt din România sau numele fișierului indică RO)
    state_col = roles.get("state")
    city_col = roles.get("city")
    country_col = roles.get("country")
    sample_geo = " ".join(
        str(r.get(c, ""))
        for r in raw_rows[:120]
        for c in (state_col, city_col, country_col)
        if c
    )
    norm_geo = _normalize_geo_key(sample_geo + " " + dataset_name)
    is_romanian = any(reg in norm_geo for reg in ("transilvania", "moldova", "muntenia", "dobrogea", "vinuri", "romania", "bucuresti"))
    base_currency = "RON" if is_romanian else "USD"

    od_col = roles.get("order_date")
    dd_col = roles.get("delivery_date")
    od_dayfirst = _detect_slash_dayfirst([r.get(od_col) for r in raw_rows[:600]]) if od_col else True
    dd_dayfirst = _detect_slash_dayfirst([r.get(dd_col) for r in raw_rows[:600]]) if dd_col else od_dayfirst

    # Mapări chei surrogate
    prod_map: dict[str, dict] = {}
    cust_map: dict[str, dict] = {}
    store_map: dict[tuple[str, str], int] = {}
    order_num_map: dict[str, int] = {}
    order_line_cnt: dict[int, int] = defaultdict(int)
    cat_keys: dict[str, str] = {}
    subcat_keys: dict[str, str] = {}

    canon_country: dict[str, str] = {}
    canon_state: dict[str, str] = {}
    canon_city: dict[str, str] = {}

    dim_stores: list[dict] = [{
        "StoreKey": 0,
        "Country": "Online",
        "State": "Online",
        "Square Meters": 0,
        "Open Date": "2014-01-01",
    }]

    parsed_lines: list[dict] = []
    synthetic_base_date = date(2024, 1, 1)

    rev_col = roles.get("revenue")
    prof_col = roles.get("profit")
    cost_col = roles.get("cost")
    price_col = roles.get("price")
    qty_col = roles.get("quantity")
    oid_col = roles.get("order_id")
    pname_col = roles.get("product_name")
    cat_col = roles.get("category")
    subcat_col = roles.get("subcategory")
    cname_col = roles.get("customer_name")
    seg_col = roles.get("segment")
    chan_col = roles.get("channel")

    for idx, r in enumerate(raw_rows, 1):
        # 1. Dată comandă & dată livrare
        odate = _parse_date_val(r.get(od_col), od_dayfirst) if od_col else None
        if odate is None:
            odate = synthetic_base_date + timedelta(days=(idx - 1) % 365)

        raw_oid = str(r.get(oid_col) or f"ORD-{idx:05d}").strip()
        if raw_oid not in order_num_map:
            # Păstrăm numărul dacă e numeric sau extragem secvență unică întreagă
            order_num_map[raw_oid] = 100000 + len(order_num_map) + 1
        order_num = order_num_map[raw_oid]
        order_line_cnt[order_num] += 1
        line_item = order_line_cnt[order_num]

        ddate = _parse_date_val(r.get(dd_col), dd_dayfirst) if dd_col else None
        if ddate is None or ddate < odate:
            lag = 1 + (_det_hash(raw_oid) % 9)  # 1..9 zile determinist pe comandă
            ddate = odate + timedelta(days=lag)
        delivery_days = max(0, (ddate - odate).days)

        # 2. Cantitate, Venit, Cost, Profit
        qty_f = _to_float(r.get(qty_col)) if qty_col else None
        qty = max(1, int(round(qty_f))) if (qty_f is not None and qty_f >= 1) else 1

        rev = _to_float(r.get(rev_col)) if rev_col else None
        uprice = _to_float(r.get(price_col)) if price_col else None
        if rev is None and uprice is not None:
            rev = round(uprice * qty, 2)
        if rev is None:
            continue
        if uprice is None:
            uprice = rev / qty if qty else rev

        prof = _to_float(r.get(prof_col)) if prof_col else None
        cost = _to_float(r.get(cost_col)) if cost_col else None
        if cost is None and prof is not None:
            cost = round(rev - prof, 4)
        elif cost is None and prof is None:
            # Marjă deterministă realistă (33%–45%) în funcție de produs/categorie
            cat_hint = str(r.get(cat_col) or "Standard")
            margin_pct = 0.34 + ((_det_hash(cat_hint) % 12) / 100.0)
            prof = round(rev * margin_pct, 2)
            cost = round(rev - prof, 2)
        elif prof is None and cost is not None:
            prof = round(rev - cost, 4)

        # 3. Dim_Products
        cat_val = _clean_text_val(r.get(cat_col), "General") if cat_col else "General"
        pname_val = _clean_text_val(r.get(pname_col), cat_val) if pname_col else cat_val
        brand_guess = pname_val.split()[0].strip(",.-") if pname_val else cat_val
        subcat_val = _clean_text_val(r.get(subcat_col), brand_guess) if subcat_col else brand_guess

        if cat_val not in cat_keys:
            cat_keys[cat_val] = f"{len(cat_keys) + 1:02d}"
        if subcat_val not in subcat_keys:
            subcat_keys[subcat_val] = f"{len(subcat_keys) + 1:03d}"

        if pname_val not in prod_map:
            pkey = len(prod_map) + 1
            color_choices = ["Black", "Silver", "Ruby", "Gold", "White", "Blue", "Amber"]
            if "rosu" in _normalize_geo_key(cat_val):
                p_color = "Roșu Rubiniu"
            elif "alb" in _normalize_geo_key(cat_val):
                p_color = "Alb Auriu"
            elif "rose" in _normalize_geo_key(cat_val):
                p_color = "Rosé Somon"
            else:
                p_color = color_choices[_det_hash(pname_val) % len(color_choices)]
            prod_map[pname_val] = {
                "ProductKey": pkey,
                "Product Name": pname_val,
                "Brand": brand_guess,
                "Color": p_color,
                "CategoryKey": cat_keys[cat_val],
                "Category": cat_val,
                "SubcategoryKey": subcat_keys[subcat_val],
                "Subcategory": subcat_val,
                "_rev_sum": 0.0,
                "_cost_sum": 0.0,
                "_qty_sum": 0,
            }
        p_entry = prod_map[pname_val]
        p_entry["_rev_sum"] += rev
        p_entry["_cost_sum"] += cost
        p_entry["_qty_sum"] += qty

        # 4. Geografie & Dim_Customers
        country_val = _canonicalize_geo_text(
            r.get(country_col) if country_col else None,
            canon_country,
            "Romania" if is_romanian else "United States",
        )
        state_val = _canonicalize_geo_text(
            r.get(state_col) if state_col else None,
            canon_state,
            "Muntenia" if is_romanian else "California",
        )
        city_val = _canonicalize_geo_text(r.get(city_col) if city_col else None, canon_city, "")
        seg_raw = _clean_text_val(r.get(seg_col), "Standard") if seg_col else "Standard"

        if not city_val:
            hubs = RO_REGION_HUBS.get(_normalize_geo_key(state_val))
            if hubs:
                city_val, st_code = hubs[_det_hash(raw_oid) % len(hubs)]
            else:
                city_val = state_val
                st_code = US_STATE_CODES.get(state_val, state_val[:2].upper())
        else:
            st_code = US_STATE_CODES.get(state_val, state_val[:2].upper())

        cname_clean = _clean_text_val(r.get(cname_col), "") if cname_col else ""
        if cname_clean:
            cname_val = cname_clean
            ckey_id = cname_val
        else:
            # Generăm profiluri de clienți recurenți pe (Regiune, Oraș, Segment) pentru seturi fără coloană Client (ex: vanzari_vinuri)
            slot = (_det_hash(raw_oid) % 12) + 1
            cname_val = f"Client {city_val} #{slot:02d} ({seg_raw})"
            ckey_id = f"{state_val}|{city_val}|{seg_raw}|{slot}"

        if ckey_id not in cust_map:
            ckey = len(cust_map) + 1
            seg_norm = _normalize_geo_key(seg_raw)
            # Deducem Gen și Vârstă din segment dacă există indicii (ex: 'Barbati 25-54 ani', 'Femei 25-54 ani', 'Tineri 18-24 ani', 'Peste 55 ani')
            if "barbati" in seg_norm or seg_norm in ("m", "male", "masculin"):
                gender = "Male"
            elif "femei" in seg_norm or seg_norm in ("f", "female", "feminin"):
                gender = "Female"
            else:
                gender = "Female" if (_det_hash(ckey_id) % 2 == 0) else "Male"

            if "18-24" in seg_norm or "tineri" in seg_norm:
                age_yrs = 20 + (_det_hash(ckey_id) % 8)
            elif "25-54" in seg_norm:
                age_yrs = 27 + (_det_hash(ckey_id) % 26)
            elif "55" in seg_norm or "senior" in seg_norm:
                age_yrs = 56 + (_det_hash(ckey_id) % 20)
            else:
                age_yrs = 22 + (_det_hash(ckey_id) % 52)

            bday = date(max(1942, odate.year - age_yrs), 1 + (_det_hash(ckey_id + "m") % 12), 1 + (_det_hash(ckey_id + "d") % 27))
            zip_int = 10000 + (_det_hash(city_val + state_val) % 89999)
            continent = _infer_continent(country_val)

            cust_map[ckey_id] = {
                "CustomerKey": ckey,
                "Gender": gender,
                "Name": cname_val,
                "City": city_val,
                "State Code": st_code,
                "State": state_val,
                "Zip Code": zip_int,
                "Country": country_val,
                "Continent": continent,
                "Birthday": bday.isoformat(),
                "SourceSegment": seg_raw,
                "_lifetime_rev": 0.0,
            }
        c_entry = cust_map[ckey_id]
        c_entry["_lifetime_rev"] += rev

        # 5. Canal (Online StoreKey=0 vs In-store StoreKey>=1) & Dim_Stores
        chan_raw = str(r.get(chan_col) or "").strip()
        chan_low = chan_raw.lower()
        if "online" in chan_low or "web" in chan_low or "e-commerce" in chan_low:
            is_online = True
        elif "store" in chan_low or "magazin" in chan_low or "retail" in chan_low:
            is_online = False
        else:
            # Împărțire deterministă pe comandă (~34% Online, ~66% In-store) ca ambele pagini BI (Stores & Online) să fie populate realist
            is_online = (_det_hash(raw_oid + "|ch") % 100) < 34

        if is_online:
            store_key = 0
            channel_label = "Online"
        else:
            st_tuple = (country_val, state_val)
            if st_tuple not in store_map:
                skey = len(dim_stores)
                store_map[st_tuple] = skey
                sqm = 180 + ((_det_hash(state_val) % 17) * 45)  # 180..900 m²
                open_yr = max(2010, odate.year - 1 - (_det_hash(state_val + "y") % 6))
                dim_stores.append({
                    "StoreKey": skey,
                    "Country": country_val,
                    "State": state_val,
                    "Square Meters": sqm,
                    "Open Date": f"{open_yr}-03-15",
                })
            store_key = store_map[st_tuple]
            channel_label = "In-store"

        if delivery_days <= 3:
            dbucket = "01-03 zile"
        elif delivery_days <= 6:
            dbucket = "04-06 zile"
        elif delivery_days <= 9:
            dbucket = "07-09 zile"
        else:
            dbucket = "10+ zile"

        parsed_lines.append({
            "Order Number": order_num,
            "Order Code": raw_oid,
            "Line Item": line_item,
            "Order Date": odate.isoformat(),
            "Delivery Date": ddate.isoformat(),
            "CustomerKey": c_entry["CustomerKey"],
            "StoreKey": store_key,
            "ProductKey": p_entry["ProductKey"],
            "Quantity": qty,
            "Currency Code": base_currency,
            "Revenue USD": round(rev, 4),
            "Cost USD": round(cost, 4),
            "Profit USD": round(rev - cost, 4),
            "Channel": channel_label,
            "Ship Mode": chan_raw or channel_label,
            "Delivery Days": delivery_days,
            "Delivery Bucket": dbucket,
        })

    if not parsed_lines:
        raise ValueError("Nu s-au putut extrage tranzacții numerice valide din setul de date.")

    # Intervalul calendaristic complet (ani întregi 1 Ian - 31 Dec) pentru Dim_Date și Time Intelligence
    all_odates = [date.fromisoformat(x["Order Date"]) for x in parsed_lines]
    all_ddates = [date.fromisoformat(x["Delivery Date"]) for x in parsed_lines]
    min_d = date(min(all_odates).year, 1, 1)
    max_raw_d = max(max(all_odates), max(all_ddates))
    max_d = date(max_raw_d.year, 12, 31)

    dim_date: list[dict] = []
    cur_d = min_d
    while cur_d <= max_d:
        q_num = (cur_d.month - 1) // 3 + 1
        dim_date.append({
            "Date": cur_d.isoformat(),
            "Year": cur_d.year,
            "Quarter": f"Q{q_num}",
            "Month No": cur_d.month,
            "Month": MONTH_ABBR[cur_d.month - 1],
            "Year-Month": f"{cur_d.year:04d}-{cur_d.month:02d}",
            "Weekday No": cur_d.isoweekday(),
            "Weekday": WEEKDAY_ABBR[cur_d.weekday()],
        })
        cur_d += timedelta(days=1)

    # Calibrăm pragurile dinamice pentru Dim_Products (Price Tier & ABC Class)
    dim_products: list[dict] = []
    unit_prices: list[float] = []
    for p in prod_map.values():
        q_tot = max(1, p["_qty_sum"])
        up = round(p["_rev_sum"] / q_tot, 2)
        uc = round(p["_cost_sum"] / q_tot, 2)
        if uc >= up and up > 0:
            uc = round(up * 0.72, 2)
        p["Unit Price USD"] = max(0.01, up)
        p["Unit Cost USD"] = max(0.01, uc)
        p["Units Sold"] = p["_qty_sum"]
        p["Total Revenue"] = round(p["_rev_sum"], 2)
        p["Unit Margin %"] = round((up - uc) / up, 4) if up > 0 else 0.0
        unit_prices.append(p["Unit Price USD"])

    up_sorted = sorted(unit_prices)
    p_t1 = max(1.0, round(_quantile(up_sorted, 0.35), 2))
    p_t2 = max(p_t1 + 1.0, round(_quantile(up_sorted, 0.70), 2))
    p_t3 = max(p_t2 + 1.0, round(_quantile(up_sorted, 0.90), 2))

    tot_prod_rev = sum(p["Total Revenue"] for p in prod_map.values()) or 1.0
    cum_r = 0.0
    for p in sorted(prod_map.values(), key=lambda x: x["Total Revenue"], reverse=True):
        cum_r += p["Total Revenue"]
        share_cum = cum_r / tot_prod_rev
        p["Cumulative Revenue %"] = round(share_cum, 4)
        p["ABC Class"] = "A" if share_cum <= 0.80 else ("B" if share_cum <= 0.95 else "C")
        up = p["Unit Price USD"]
        if up < p_t1:
            p["Price Tier"] = "1-Budget"
        elif up < p_t2:
            p["Price Tier"] = "2-Mid"
        elif up < p_t3:
            p["Price Tier"] = "3-Premium"
        else:
            p["Price Tier"] = "4-Luxury"
        dim_products.append(p)
    top_product_name = dim_products[0]["Product Name"] if dim_products else "Produs"
    dim_products.sort(key=lambda x: x["ProductKey"])

    # Calibrăm pragurile dinamice pentru Dim_Customers (Age, Age Group, Customer Segment VIP)
    lt_revs = sorted(c["_lifetime_rev"] for c in cust_map.values())
    c_t_reg = max(1.0, round(_quantile(lt_revs, 0.35), 2))
    c_t_loy = max(c_t_reg + 1.0, round(_quantile(lt_revs, 0.70), 2))
    c_t_vip = max(c_t_loy + 1.0, round(_quantile(lt_revs, 0.90), 2))

    ref_date = max(all_odates)
    dim_customers: list[dict] = []
    for c in sorted(cust_map.values(), key=lambda x: x["CustomerKey"]):
        bd = date.fromisoformat(c["Birthday"])
        age = max(18, int((ref_date - bd).days / 365.25))
        if age < 30:
            ag = "19-29"
        elif age < 45:
            ag = "30-44"
        elif age < 60:
            ag = "45-59"
        elif age < 75:
            ag = "60-74"
        else:
            ag = "75+"
        lr = round(c["_lifetime_rev"], 2)
        if lr >= c_t_vip:
            cseg = "1-VIP"
        elif lr >= c_t_loy:
            cseg = "2-Loyal"
        elif lr >= c_t_reg:
            cseg = "3-Regular"
        elif lr > 0:
            cseg = "4-Occasional"
        else:
            cseg = "5-No purchase"
        c["Age"] = age
        c["Age Group"] = ag
        c["Lifetime Revenue"] = lr
        c["Customer Segment"] = cseg
        dim_customers.append(c)

    # Completăm atributele calculate pe Dim_Stores
    store_rev_by_key: dict[int, float] = defaultdict(float)
    for f in parsed_lines:
        store_rev_by_key[f["StoreKey"]] += f["Revenue USD"]
    for s in dim_stores:
        sk = s["StoreKey"]
        s["Store Label"] = (
            "Online Store (#0)" if sk == 0
            else f"{s['Country']} - {s['State']} (#{sk})"
        )
        s["Store Revenue"] = round(store_rev_by_key.get(sk, 0.0), 2)
        s["Open Year"] = int(s["Open Date"][:4])

    # Exchange_Rates pentru toate datele distincte din Fact_Sales (100% match la LOOKUPVALUE în DAX)
    base_per_usd = FX_PER_USD.get(base_currency, 1.0)
    distinct_odates = sorted({f["Order Date"] for f in parsed_lines})
    currencies_order = [base_currency] + [c for c in ("RON", "EUR", "USD", "GBP", "CAD", "AUD") if c != base_currency]
    exchange_rates: list[dict] = []
    for d_str in distinct_odates:
        d_obj = date.fromisoformat(d_str)
        day_idx = (d_obj - min_d).days
        for cur in currencies_order:
            if cur == base_currency:
                rate = 1.0
            else:
                rel = FX_PER_USD[cur] / base_per_usd
                # Variație zilnică fină ±1.8% ca graficele multi-currency să reflecte evoluția cursului
                wave = 1.0 + 0.018 * math.sin(day_idx / 29.0 + (_det_hash(cur) % 7))
                rate = round(rel * wave, 6)
            exchange_rates.append({
                "Date": d_str,
                "Currency": cur,
                "Exchange": rate,
            })

    # Coordonate geografice pe regiune/oraș pentru harta interactivă
    geo_points: dict[str, tuple[float, float]] = {}
    for c in dim_customers:
        loc_label = f"{c['City']}, {c['State']}" if c["City"] != c["State"] else c["State"]
        if loc_label not in geo_points:
            coords = lookup_geo_offline(c["City"], c["State"], c["Country"])
            if coords:
                # Mic jitter determinist pe oraș în cadrul aceluiași stat ca bulinele să nu se suprapună perfect
                if c["City"] != c["State"] and lookup_geo_offline(c["City"]) is None:
                    j_lat = ((_det_hash(c["City"] + "lat") % 100) - 50) * 0.008
                    j_lon = ((_det_hash(c["City"] + "lon") % 100) - 50) * 0.010
                    coords = (round(coords[0] + j_lat, 4), round(coords[1] + j_lon, 4))
                geo_points[loc_label] = coords

    return {
        "dataset_name": dataset_name,
        "roles": roles,
        "base_currency": base_currency,
        "currencies": currencies_order,
        "min_date": min(all_odates).isoformat(),
        "max_date": max(all_odates).isoformat(),
        "min_year": min(all_odates).year,
        "max_year": max(all_odates).year,
        "ref_date": ref_date.isoformat(),
        "top_product_name": top_product_name,
        "thresholds": {
            "price": (p_t1, p_t2, p_t3),
            "customer_rev": (c_t_reg, c_t_loy, c_t_vip),
        },
        "fact_sales": parsed_lines,
        "dim_customers": dim_customers,
        "dim_products": dim_products,
        "dim_stores": dim_stores,
        "dim_date": dim_date,
        "exchange_rates": exchange_rates,
        "geo_points": geo_points,
    }


# ---------------------------------------------------------------------------
# 4. Motorul de calcul al celor 40 de măsuri echivalente DAX (pentru UI & teste)
# ---------------------------------------------------------------------------

def get_slicer_options(star: dict) -> dict[str, list[str]]:
    """Returnează valorile distincte disponibile pentru slicerele globale BI."""
    years = sorted({str(d["Year"]) for d in star["dim_date"] if any(f["Order Date"][:4] == str(d["Year"]) for f in star["fact_sales"])})
    cats = sorted({p["Category"] for p in star["dim_products"]})
    states = sorted({c["State"] for c in star["dim_customers"]})
    segs = sorted({c["Customer Segment"] for c in star["dim_customers"]})
    src_segs = sorted({c["SourceSegment"] for c in star["dim_customers"]})
    return {
        "years": ["(all)"] + years,
        "quarters": ["(all)", "Q1", "Q2", "Q3", "Q4"],
        "categories": ["(all)"] + cats,
        "states": ["(all)"] + states,
        "segments": ["(all)"] + segs,
        "source_segments": ["(all)"] + src_segs,
        "channels": ["(all)", "Online", "In-store"],
        "currencies": list(star["currencies"]),
    }


def compute_bi_measures(star: dict, slicers: dict | None = None) -> dict:
    """Evaluează toate cele 40 de măsuri DAX + seriile agregate pe selecția curentă de slicere."""
    sl = slicers or {}
    yr_flt = str(sl.get("year", "(all)"))
    q_flt = str(sl.get("quarter", "(all)"))
    cat_flt = str(sl.get("category", "(all)"))
    st_flt = str(sl.get("state", "(all)"))
    seg_flt = str(sl.get("segment", "(all)"))
    ch_flt = str(sl.get("channel", "(all)"))
    sel_cur = str(sl.get("currency") or star["base_currency"])
    growth_target = float(sl.get("growth_target", 0.10))
    price_delta = float(sl.get("price_delta", 0.0))
    agg_mode = str(sl.get("agg_mode", "SUM")).upper()
    if agg_mode not in ("SUM", "AVERAGE"):
        agg_mode = "SUM"

    prod_by_k = {p["ProductKey"]: p for p in star["dim_products"]}
    cust_by_k = {c["CustomerKey"]: c for c in star["dim_customers"]}
    store_by_k = {s["StoreKey"]: s for s in star["dim_stores"]}
    fx_lookup = {(e["Date"], e["Currency"]): e["Exchange"] for e in star["exchange_rates"]}

    price_mult = 1.0 + price_delta

    # Filtrăm mai întâi pe dimensiunile non-timp (pentru a calcula corect PY / Prev Month / Rolling 3M)
    dim_filtered: list[dict] = []
    for f in star["fact_sales"]:
        p = prod_by_k[f["ProductKey"]]
        c = cust_by_k[f["CustomerKey"]]
        if cat_flt not in ("(all)", "") and p["Category"] != cat_flt:
            continue
        if st_flt not in ("(all)", "") and c["State"] != st_flt:
            continue
        if seg_flt not in ("(all)", "") and c["Customer Segment"] != seg_flt and c["SourceSegment"] != seg_flt:
            continue
        if ch_flt not in ("(all)", "") and f["Channel"] != ch_flt:
            continue
        dim_filtered.append(f)

    # Aplicăm filtrul de timp (Year / Quarter)
    filtered: list[dict] = []
    rev_by_ym_all: dict[str, float] = defaultdict(float)
    deliv_rev_by_ym: dict[str, float] = defaultdict(float)

    for f in dim_filtered:
        od = f["Order Date"]
        ym = od[:7]
        mo = int(od[5:7])
        q_str = f"Q{(mo - 1) // 3 + 1}"
        fx = fx_lookup.get((od, sel_cur), 1.0)
        line_rev = f["Revenue USD"] * price_mult * fx
        rev_by_ym_all[ym] += line_rev
        deliv_rev_by_ym[f["Delivery Date"][:7]] += line_rev

        if yr_flt not in ("(all)", "") and od[:4] != yr_flt:
            continue
        if q_flt not in ("(all)", "") and q_str != q_flt:
            continue
        filtered.append(f)

    # Agregări principale
    tot_rev = 0.0
    tot_cost = 0.0
    units = 0
    online_rev = 0.0
    instore_rev = 0.0
    online_lines = 0
    online_ontime = 0
    deliv_days_list: list[int] = []
    order_revs: dict[int, float] = defaultdict(float)
    active_cust_keys: set[int] = set()
    active_store_keys: set[int] = set()

    cat_rev: dict[str, float] = defaultdict(float)
    subcat_rev: dict[str, float] = defaultdict(float)
    subcat_cat: dict[str, str] = {}
    prod_agg: dict[int, list[float]] = defaultdict(lambda: [0.0, 0.0, 0.0])  # rev, profit, qty
    cust_agg: dict[int, list[float]] = defaultdict(lambda: [0.0, 0.0, 0.0])  # rev, profit, orders_cnt
    seg_rev: dict[str, float] = defaultdict(float)
    age_gender_custs: dict[tuple[str, str], set[int]] = defaultdict(set)
    state_rev: dict[str, float] = defaultdict(float)
    geo_rev: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])  # rev, orders
    store_agg: dict[int, list[float]] = defaultdict(lambda: [0.0, 0.0, 0.0])  # rev, profit, lines
    bucket_cnt: dict[str, int] = defaultdict(int)
    ym_rev: dict[str, float] = defaultdict(float)
    ym_prof: dict[str, float] = defaultdict(float)
    ym_online: dict[str, float] = defaultdict(float)
    ym_instore: dict[str, float] = defaultdict(float)
    ym_cat_rev: dict[tuple[str, str], float] = defaultdict(float)
    tier_cat_rev: dict[tuple[str, str], float] = defaultdict(float)

    for f in filtered:
        od = f["Order Date"]
        ym = od[:7]
        fx = fx_lookup.get((od, sel_cur), 1.0)
        r_val = f["Revenue USD"] * price_mult * fx
        c_val = f["Cost USD"] * fx
        pr_val = r_val - c_val
        q_val = f["Quantity"]

        p = prod_by_k[f["ProductKey"]]
        c = cust_by_k[f["CustomerKey"]]
        sk = f["StoreKey"]

        tot_rev += r_val
        tot_cost += c_val
        units += q_val
        order_revs[f["Order Number"]] += r_val
        active_cust_keys.add(c["CustomerKey"])
        deliv_days_list.append(f["Delivery Days"])
        bucket_cnt[f["Delivery Bucket"]] += 1

        if sk == 0:
            online_rev += r_val
            online_lines += 1
            if f["Delivery Days"] <= 7:
                online_ontime += 1
            ym_online[ym] += r_val
        else:
            instore_rev += r_val
            active_store_keys.add(sk)
            ym_instore[ym] += r_val

        cat_rev[p["Category"]] += r_val
        subcat_rev[p["Subcategory"]] += r_val
        subcat_cat[p["Subcategory"]] = p["Category"]
        prod_agg[p["ProductKey"]][0] += r_val
        prod_agg[p["ProductKey"]][1] += pr_val
        prod_agg[p["ProductKey"]][2] += q_val

        cust_agg[c["CustomerKey"]][0] += r_val
        cust_agg[c["CustomerKey"]][1] += pr_val
        cust_agg[c["CustomerKey"]][2] += 1
        seg_rev[c["Customer Segment"]] += r_val
        age_gender_custs[(c["Age Group"], c["Gender"])].add(c["CustomerKey"])
        state_rev[c["State"]] += r_val
        loc_lbl = f"{c['City']}, {c['State']}" if c["City"] != c["State"] else c["State"]
        geo_rev[loc_lbl][0] += r_val
        geo_rev[loc_lbl][1] += 1

        store_agg[sk][0] += r_val
        store_agg[sk][1] += pr_val
        store_agg[sk][2] += 1

        ym_rev[ym] += r_val
        ym_prof[ym] += pr_val
        ym_cat_rev[(ym, p["Category"])] += r_val
        tier_cat_rev[(p["Category"], p["Price Tier"])] += r_val

    tot_profit = tot_rev - tot_cost
    margin_pct = (tot_profit / tot_rev) if tot_rev else 0.0
    orders_cnt = len(order_revs)
    order_lines = len(filtered)
    active_custs = len(active_cust_keys)
    aov = (tot_rev / orders_cnt) if orders_cnt else 0.0
    avg_units_order = (units / orders_cnt) if orders_cnt else 0.0
    avg_rev_cust = (tot_rev / active_custs) if active_custs else 0.0
    largest_order = max(order_revs.values()) if order_revs else 0.0
    smallest_order = min(order_revs.values()) if order_revs else 0.0
    vip_custs = sum(1 for ck in active_cust_keys if cust_by_k[ck]["Customer Segment"] == "1-VIP")

    # Time Intelligence: Monthly series + YTD + PY + MoM + Rolling 3M
    all_yms = sorted(rev_by_ym_all.keys())
    sel_yms = sorted(ym_rev.keys()) or all_yms
    monthly_series: list[dict] = []
    ytd_acc: dict[str, float] = defaultdict(float)

    for i, ym in enumerate(all_yms):
        yr_s, mo_s = ym[:4], ym[5:7]
        val = rev_by_ym_all[ym]
        ytd_acc[yr_s] += val
        py_ym = f"{int(yr_s) - 1:04d}-{mo_s}"
        py_val = rev_by_ym_all.get(py_ym)
        prev_val = rev_by_ym_all[all_yms[i - 1]] if i > 0 else None
        r3_slice = [rev_by_ym_all[all_yms[j]] for j in range(max(0, i - 2), i + 1)]
        r3_val = sum(r3_slice)
        if ym in ym_rev or not filtered:
            monthly_series.append({
                "ym": ym,
                "revenue": round(ym_rev.get(ym, 0.0), 2),
                "profit": round(ym_prof.get(ym, 0.0), 2),
                "ytd": round(ytd_acc[yr_s], 2),
                "py": round(py_val, 2) if py_val is not None else None,
                "prev_month": round(prev_val, 2) if prev_val is not None else None,
                "mom_pct": round((val - prev_val) / prev_val, 4) if (prev_val and prev_val > 0) else None,
                "yoy_pct": round((val - py_val) / py_val, 4) if (py_val and py_val > 0) else None,
                "rolling_3m": round(r3_val, 2),
                "online": round(ym_online.get(ym, 0.0), 2),
                "instore": round(ym_instore.get(ym, 0.0), 2),
                "delivery_rev": round(deliv_rev_by_ym.get(ym, 0.0), 2),
            })

    # PY total pe selecția curentă (sau fallback inteligent COALESCE pe 1-year dataset ca în DAX)
    rev_py_exact = 0.0
    has_py = False
    for ym in sel_yms:
        py_ym = f"{int(ym[:4]) - 1:04d}-{ym[5:7]}"
        if py_ym in rev_by_ym_all:
            has_py = True
            rev_py_exact += rev_by_ym_all[py_ym]

    last_ms = monthly_series[-1] if monthly_series else {}
    rev_ytd = last_ms.get("ytd", tot_rev)
    rev_prev_m = last_ms.get("prev_month") or 0.0
    rev_mom_pct = last_ms.get("mom_pct")
    rev_r3m = last_ms.get("rolling_3m", tot_rev)
    rev_yoy_pct = ((tot_rev - rev_py_exact) / rev_py_exact) if (has_py and rev_py_exact > 0) else None

    baseline_for_target = rev_py_exact if (has_py and rev_py_exact > 0) else (tot_rev * 0.92)
    rev_target = baseline_for_target * (1.0 + growth_target)
    target_gap = tot_rev - rev_target
    kpi_hit = tot_rev >= rev_target if rev_target > 0 else True
    kpi_status = "▲ Target atins" if kpi_hit else "▼ Sub target"
    kpi_color = "#2E7D32" if kpi_hit else "#C62828"

    # Stores & Channels
    total_sqm = sum(store_by_k[sk]["Square Meters"] for sk in active_store_keys) or sum(
        s["Square Meters"] for s in star["dim_stores"] if s["StoreKey"] != 0
    )
    online_share = (online_rev / tot_rev) if tot_rev else 0.0
    rev_per_m2 = (instore_rev / total_sqm) if total_sqm else 0.0
    avg_deliv = (sum(deliv_days_list) / len(deliv_days_list)) if deliv_days_list else 0.0
    max_deliv = max(deliv_days_list) if deliv_days_list else 0
    ontime_pct = (online_ontime / online_lines) if online_lines else (
        sum(1 for d in deliv_days_list if d <= 7) / len(deliv_days_list) if deliv_days_list else 0.0
    )

    # Pareto ABC pe Subcategorie / Produs
    abc_subcats: list[dict] = []
    sub_tot = sum(subcat_rev.values()) or 1.0
    cum_s = 0.0
    for sc, rv in sorted(subcat_rev.items(), key=lambda x: x[1], reverse=True):
        cum_s += rv
        cp = cum_s / sub_tot
        abc_subcats.append({
            "subcategory": sc,
            "category": subcat_cat.get(sc, ""),
            "revenue": round(rv, 2),
            "cum_pct": round(cp, 4),
            "abc": "A" if cp <= 0.80 else ("B" if cp <= 0.95 else "C"),
        })

    top_products: list[dict] = []
    p_tot = sum(v[0] for v in prod_agg.values()) or 1.0
    cum_p = 0.0
    for pk, (rv, pr, qt) in sorted(prod_agg.items(), key=lambda x: x[1][0], reverse=True):
        cum_p += rv
        cp = cum_p / p_tot
        p = prod_by_k[pk]
        top_products.append({
            "name": p["Product Name"],
            "category": p["Category"],
            "subcategory": p["Subcategory"],
            "tier": p["Price Tier"],
            "unit_price": round(p["Unit Price USD"] * fx_lookup.get((star["max_date"], sel_cur), 1.0), 2),
            "margin_pct": round((pr / rv) if rv else 0.0, 4),
            "units": int(qt),
            "revenue": round(rv, 2),
            "profit": round(pr, 2),
            "cum_pct": round(cp, 4),
            "abc": "A" if cp <= 0.80 else ("B" if cp <= 0.95 else "C"),
        })

    top_customers: list[dict] = []
    for ck, (rv, pr, oc) in sorted(cust_agg.items(), key=lambda x: x[1][0], reverse=True)[:25]:
        c = cust_by_k[ck]
        top_customers.append({
            "name": c["Name"],
            "segment": c["Customer Segment"],
            "state": c["State"],
            "city": c["City"],
            "age_group": c["Age Group"],
            "gender": c["Gender"],
            "lines": int(oc),
            "revenue": round(rv, 2),
            "profit": round(pr, 2),
        })

    stores_perf: list[dict] = []
    for sk, (rv, pr, ln) in sorted(store_agg.items(), key=lambda x: x[1][0], reverse=True):
        s = store_by_k[sk]
        sqm = s["Square Meters"]
        stores_perf.append({
            "store_key": sk,
            "label": s["Store Label"],
            "state": s["State"],
            "sqm": sqm,
            "open_year": s["Open Year"],
            "revenue": round(rv, 2),
            "profit": round(pr, 2),
            "rev_m2": round(rv / sqm, 2) if sqm > 0 else 0.0,
            "lines": int(ln),
        })

    yr_range_lbl = f"{star['min_year']}–{star['max_year']}"
    denom_lines = max(1, order_lines)
    avg_rev_line = tot_rev / denom_lines if order_lines else 0.0
    avg_cost_line = tot_cost / denom_lines if order_lines else 0.0
    avg_prof_line = tot_profit / denom_lines if order_lines else 0.0
    avg_target_line = rev_target / denom_lines if order_lines else 0.0
    disp_rev = avg_rev_line if agg_mode == "AVERAGE" else tot_rev
    disp_cost = avg_cost_line if agg_mode == "AVERAGE" else tot_cost
    disp_prof = avg_prof_line if agg_mode == "AVERAGE" else tot_profit
    disp_target = avg_target_line if agg_mode == "AVERAGE" else rev_target
    disp_gap = disp_rev - disp_target
    return {
        "currency": sel_cur,
        "agg_mode": agg_mode,
        "overview_title": f"Performanță {yr_flt if yr_flt != '(all)' else yr_range_lbl} [{agg_mode}]",
        "kpis": {
            "agg_mode": agg_mode,
            "total_revenue": round(tot_rev, 2),
            "total_cost": round(tot_cost, 2),
            "total_profit": round(tot_profit, 2),
            "avg_line_revenue": round(avg_rev_line, 2),
            "avg_line_profit": round(avg_prof_line, 2),
            "display_revenue": round(disp_rev, 2),
            "display_cost": round(disp_cost, 2),
            "display_profit": round(disp_prof, 2),
            "display_target": round(disp_target, 2),
            "display_target_gap": round(disp_gap, 2),
            "profit_margin_pct": round(margin_pct, 4),
            "units": int(units),
            "orders": orders_cnt,
            "order_lines": order_lines,
            "active_customers": active_custs,
            "aov": round(aov, 2),
            "avg_units_per_order": round(avg_units_order, 2),
            "avg_rev_per_customer": round(avg_rev_cust, 2),
            "largest_order": round(largest_order, 2),
            "smallest_order": round(smallest_order, 2),
            "vip_customers": vip_custs,
            "revenue_ytd": round(rev_ytd, 2),
            "revenue_py": round(rev_py_exact, 2) if has_py else None,
            "revenue_yoy_pct": round(rev_yoy_pct, 4) if rev_yoy_pct is not None else None,
            "revenue_prev_month": round(rev_prev_m, 2),
            "revenue_mom_pct": round(rev_mom_pct, 4) if rev_mom_pct is not None else None,
            "revenue_rolling_3m": round(rev_r3m, 2),
            "online_revenue": round(online_rev, 2),
            "instore_revenue": round(instore_rev, 2),
            "online_share_pct": round(online_share, 4),
            "revenue_per_m2": round(rev_per_m2, 2),
            "active_stores": len(active_store_keys),
            "avg_delivery_days": round(avg_deliv, 2),
            "max_delivery_days": int(max_deliv),
            "ontime_delivery_pct": round(ontime_pct, 4),
            "growth_target_pct": round(growth_target, 4),
            "revenue_target": round(rev_target, 2),
            "target_gap": round(target_gap, 2),
            "kpi_status": kpi_status,
            "kpi_color": kpi_color,
        },
        "monthly_series": monthly_series,
        "by_category": sorted(cat_rev.items(), key=lambda x: x[1], reverse=True),
        "by_state": sorted(state_rev.items(), key=lambda x: x[1], reverse=True),
        "by_segment": sorted(seg_rev.items(), key=lambda x: x[1]),
        "age_gender": {f"{ag}|{gd}": len(cks) for (ag, gd), cks in age_gender_custs.items()},
        "delivery_buckets": [(b, bucket_cnt.get(b, 0)) for b in ("01-03 zile", "04-06 zile", "07-09 zile", "10+ zile")],
        "abc_subcats": abc_subcats,
        "top_products": top_products,
        "top_customers": top_customers,
        "stores_perf": stores_perf,
        "tier_cat_rev": tier_cat_rev,
        "ym_cat_rev": ym_cat_rev,
        "geo_rev": geo_rev,
    }


# ---------------------------------------------------------------------------
# 5. Randare Matplotlib multi-pagină pentru tabul nativ "BI Dashboard" din Tkinter
# ---------------------------------------------------------------------------

FLUENT_COLORS = ["#0F4C81", "#008080", "#D97706", "#2E7D32", "#7C3AED", "#C62828", "#0284C7", "#475569"]


def _fmt_num(val: float, cur: str = "") -> str:
    abs_v = abs(val)
    if abs_v >= 1_000_000:
        s = f"{val / 1_000_000:,.2f}M"
    elif abs_v >= 10_000:
        s = f"{val / 1_000:,.1f}K"
    else:
        s = f"{val:,.0f}"
    return f"{s} {cur}".strip()


def render_bi_page_figure(fig, star: dict, res: dict, page_key: str = "overview") -> None:
    """Desenează pagina selectată din BI Dashboard pe un obiect matplotlib.figure.Figure."""
    fig.clear()
    fig.patch.set_facecolor("#F4F6F9")
    cur = res["currency"]
    kpis = res["kpis"]
    ms = res["monthly_series"]

    def style_ax(ax, title: str):
        ax.set_facecolor("#FFFFFF")
        ax.set_title(title, fontsize=9.5, fontweight="bold", color="#102A43", pad=7, loc="left")
        ax.tick_params(labelsize=8, colors="#334E68")
        ax.grid(True, linestyle="--", alpha=0.30, color="#9FB3C8")
        for sp in ("top", "right"):
            ax.spines[sp].set_visible(False)
        for sp in ("left", "bottom"):
            ax.spines[sp].set_color("#CBD5E1")

    if page_key == "overview":
        gs = fig.add_gridspec(2, 2, hspace=0.38, wspace=0.25, left=0.07, right=0.97, top=0.91, bottom=0.10)
        # 1. Evoluție lunară Venit + Rolling 3M + Target
        ax1 = fig.add_subplot(gs[0, 0])
        style_ax(ax1, f"Evoluție Venit Lunar & Medie Mobilă ({cur})")
        if ms:
            xs = list(range(len(ms)))
            lbls = [m["ym"] for m in ms]
            ys = [m["revenue"] for m in ms]
            r3 = [m["rolling_3m"] / 3.0 for m in ms]
            ax1.fill_between(xs, ys, color="#0F4C81", alpha=0.14)
            ax1.plot(xs, ys, color="#0F4C81", linewidth=2.0, marker="o", markersize=3.2, label="Venit Lunar")
            ax1.plot(xs, r3, color="#D97706", linewidth=1.6, linestyle="--", label="Medie 3L")
            step = max(1, len(lbls) // 8)
            ax1.set_xticks(xs[::step])
            ax1.set_xticklabels(lbls[::step], rotation=28, ha="right")
            ax1.legend(fontsize=7.5, frameon=False)

        # 2. Venit pe Categorii
        ax2 = fig.add_subplot(gs[0, 1])
        style_ax(ax2, f"Venit pe Categorii ({cur})")
        cats = res["by_category"][:8]
        if cats:
            names = [c[0][:18] for c in cats]
            vals = [c[1] for c in cats]
            bars = ax2.bar(names, vals, color=FLUENT_COLORS[:len(names)], width=0.6)
            ax2.tick_params(axis="x", rotation=22)
            for b, v in zip(bars, vals):
                ax2.text(b.get_x() + b.get_width() / 2, v, _fmt_num(v), ha="center", va="bottom", fontsize=7.5, color="#102A43")

        # 3. Top Regiuni / State
        ax3 = fig.add_subplot(gs[1, 0])
        style_ax(ax3, f"Top Regiuni / State după Venit ({cur})")
        sts = list(reversed(res["by_state"][:8]))
        if sts:
            ax3.barh([s[0][:20] for s in sts], [s[1] for s in sts], color="#008080", height=0.62)

        # 4. Distribuție pe Canal & Segment Client
        ax4 = fig.add_subplot(gs[1, 1])
        style_ax(ax4, "Structură Venit pe Segmente Clienți")
        segs = [(k, v) for k, v in res["by_segment"] if v > 0]
        if segs:
            ax4.pie(
                [v for _, v in segs],
                labels=[f"{k}\n({_fmt_num(v)})" for k, v in segs],
                autopct="%1.1f%%",
                startangle=140,
                colors=FLUENT_COLORS[:len(segs)],
                wedgeprops={"width": 0.46, "edgecolor": "#FFFFFF"},
                textprops={"fontsize": 7.5, "color": "#102A43"},
            )

    elif page_key == "time":
        gs = fig.add_gridspec(2, 2, hspace=0.40, wspace=0.25, left=0.07, right=0.97, top=0.91, bottom=0.11)
        ax1 = fig.add_subplot(gs[0, :])
        style_ax(ax1, f"Time Intelligence: Venit Curent vs. Rolling 3M Sum & Perioada Anterioară ({cur})")
        if ms:
            xs = list(range(len(ms)))
            lbls = [m["ym"] for m in ms]
            ax1.bar(xs, [m["revenue"] for m in ms], color="#0F4C81", alpha=0.80, width=0.55, label="Venit Lunar")
            if any(m["py"] is not None for m in ms):
                ax1.plot(xs, [m["py"] or 0 for m in ms], color="#94A3B8", linestyle="--", linewidth=1.6, label="Same Period PY")
            ax1.plot(xs, [m["profit"] for m in ms], color="#2E7D32", linewidth=1.9, marker="s", markersize=3, label="Profit Lunar")
            step = max(1, len(lbls) // 12)
            ax1.set_xticks(xs[::step])
            ax1.set_xticklabels(lbls[::step], rotation=25, ha="right")
            ax1.legend(fontsize=8, frameon=False, ncol=3)

        ax2 = fig.add_subplot(gs[1, 0])
        style_ax(ax2, "Waterfall Variație Lunară Δ Venit (MoM)")
        if len(ms) >= 2:
            tail = ms[-10:]
            deltas = [tail[i]["revenue"] - tail[i - 1]["revenue"] for i in range(1, len(tail))]
            dlbls = [tail[i]["ym"] for i in range(1, len(tail))]
            dcols = ["#2E7D32" if d >= 0 else "#C62828" for d in deltas]
            ax2.bar(dlbls, deltas, color=dcols, width=0.6)
            ax2.axhline(0, color="#475569", linewidth=0.9)
            ax2.tick_params(axis="x", rotation=28)

        ax3 = fig.add_subplot(gs[1, 1])
        style_ax(ax3, f"Venit Cumulat YTD pe Parcursul Perioadei ({cur})")
        if ms:
            xs = list(range(len(ms)))
            ax3.fill_between(xs, [m["ytd"] for m in ms], color="#008080", alpha=0.22)
            ax3.plot(xs, [m["ytd"] for m in ms], color="#008080", linewidth=2.0)
            step = max(1, len(ms) // 7)
            ax3.set_xticks(xs[::step])
            ax3.set_xticklabels([ms[i]["ym"] for i in xs[::step]], rotation=28, ha="right")

    elif page_key == "products":
        gs = fig.add_gridspec(2, 2, hspace=0.40, wspace=0.26, left=0.07, right=0.95, top=0.91, bottom=0.12)
        # 1. Pareto ABC Combo
        ax1 = fig.add_subplot(gs[0, :])
        style_ax(ax1, f"Analiză Pareto ABC pe Subcategorii / Branduri ({cur})")
        abc = res["abc_subcats"][:14]
        if abc:
            xs = list(range(len(abc)))
            abc_cols = [{"A": "#0F4C81", "B": "#008080", "C": "#D97706"}[x["abc"]] for x in abc]
            ax1.bar(xs, [x["revenue"] for x in abc], color=abc_cols, width=0.6)
            ax1.set_xticks(xs)
            ax1.set_xticklabels([f"{x['subcategory'][:14]} [{x['abc']}]" for x in abc], rotation=24, ha="right")
            ax1b = ax1.twinx()
            ax1b.plot(xs, [x["cum_pct"] * 100 for x in abc], color="#C62828", marker="o", markersize=4, linewidth=2.0)
            ax1b.axhline(80, color="#2E7D32", linestyle=":", linewidth=1.1)
            ax1b.axhline(95, color="#D97706", linestyle=":", linewidth=1.1)
            ax1b.set_ylim(0, 105)
            ax1b.set_ylabel("Cumulat %", fontsize=8, color="#C62828")
            ax1b.tick_params(labelsize=8, colors="#C62828")

        # 2. Scatter Preț vs Marjă %
        ax2 = fig.add_subplot(gs[1, 0])
        style_ax(ax2, "Scatter Produse: Preț Unitar vs. Marjă Profit %")
        prods = res["top_products"][:40]
        if prods:
            max_r = max(p["revenue"] for p in prods) or 1.0
            ax2.scatter(
                [p["unit_price"] for p in prods],
                [p["margin_pct"] * 100 for p in prods],
                s=[35 + 220 * (p["revenue"] / max_r) for p in prods],
                c="#008080", alpha=0.68, edgecolors="#0F4C81",
            )
            ax2.set_xlabel(f"Preț Unitar ({cur})", fontsize=8)
            ax2.set_ylabel("Marjă %", fontsize=8)

        # 3. 100% Stacked Column Categorie x Price Tier
        ax3 = fig.add_subplot(gs[1, 1])
        style_ax(ax3, "Structură 100% Price Tier pe Categorie")
        cats = [c[0] for c in res["by_category"][:6]]
        tiers = ["1-Budget", "2-Mid", "3-Premium", "4-Luxury"]
        if cats:
            bottoms = [0.0] * len(cats)
            t_cols = ["#38BDF8", "#0284C7", "#0F4C81", "#D97706"]
            for ti, tr in enumerate(tiers):
                shares = []
                for ct in cats:
                    tot_ct = sum(res["tier_cat_rev"].get((ct, t), 0.0) for t in tiers) or 1.0
                    shares.append(res["tier_cat_rev"].get((ct, tr), 0.0) / tot_ct * 100.0)
                ax3.bar([c[:14] for c in cats], shares, bottom=bottoms, label=tr, color=t_cols[ti], width=0.55)
                bottoms = [b + s for b, s in zip(bottoms, shares)]
            ax3.tick_params(axis="x", rotation=22)
            ax3.legend(fontsize=7, frameon=False, loc="upper right")

    elif page_key == "customers":
        gs = fig.add_gridspec(2, 2, hspace=0.38, wspace=0.25, left=0.07, right=0.97, top=0.91, bottom=0.11)
        ax1 = fig.add_subplot(gs[0, 0])
        style_ax(ax1, "Clienți Activi pe Grupe de Vârstă & Gen")
        ags = ["19-29", "30-44", "45-59", "60-74", "75+"]
        xs = list(range(len(ags)))
        m_vals = [res["age_gender"].get(f"{ag}|Male", 0) for ag in ags]
        f_vals = [res["age_gender"].get(f"{ag}|Female", 0) for ag in ags]
        ax1.bar([x - 0.18 for x in xs], m_vals, width=0.35, color="#0F4C81", label="Male")
        ax1.bar([x + 0.18 for x in xs], f_vals, width=0.35, color="#D97706", label="Female")
        ax1.set_xticks(xs)
        ax1.set_xticklabels(ags)
        ax1.legend(fontsize=8, frameon=False)

        ax2 = fig.add_subplot(gs[0, 1])
        style_ax(ax2, f"Venit pe Segment RFM/VIP ({cur})")
        segs = [(k, v) for k, v in res["by_segment"] if v > 0]
        if segs:
            ax2.bar([s[0] for s in segs], [s[1] for s in segs], color=FLUENT_COLORS[:len(segs)], width=0.55)

        ax3 = fig.add_subplot(gs[1, :])
        style_ax(ax3, f"Top 10 Clienți după Venit Generat ({cur})")
        tc = list(reversed(res["top_customers"][:10]))
        if tc:
            ax3.barh([f"{c['name'][:28]} [{c['segment']}]" for c in tc], [c["revenue"] for c in tc], color="#008080", height=0.62)

    elif page_key == "stores":
        gs = fig.add_gridspec(2, 2, hspace=0.38, wspace=0.25, left=0.07, right=0.97, top=0.91, bottom=0.11)
        ax1 = fig.add_subplot(gs[0, 0])
        style_ax(ax1, f"Online vs. In-store: Evoluție Lunară ({cur})")
        if ms:
            xs = list(range(len(ms)))
            ax1.plot(xs, [m["instore"] for m in ms], color="#0F4C81", linewidth=2.0, label="In-store")
            ax1.plot(xs, [m["online"] for m in ms], color="#008080", linewidth=2.0, linestyle="--", label="Online")
            step = max(1, len(ms) // 7)
            ax1.set_xticks(xs[::step])
            ax1.set_xticklabels([ms[i]["ym"] for i in xs[::step]], rotation=25, ha="right")
            ax1.legend(fontsize=8, frameon=False)

        ax2 = fig.add_subplot(gs[0, 1])
        style_ax(ax2, f"Eficiență Magazine: Suprafață (m²) vs. Venit ({cur})")
        phys = [s for s in res["stores_perf"] if s["store_key"] != 0]
        if phys:
            ax2.scatter([s["sqm"] for s in phys], [s["revenue"] for s in phys], s=85, color="#D97706", alpha=0.8, edgecolors="#102A43")
            ax2.set_xlabel("Suprafață (m²)", fontsize=8)
            ax2.set_ylabel(f"Venit ({cur})", fontsize=8)

        ax3 = fig.add_subplot(gs[1, :])
        style_ax(ax3, f"Top Magazine Fizice după Venit / m² ({cur}/m²)")
        top_m2 = list(reversed(sorted(phys, key=lambda x: x["rev_m2"], reverse=True)[:10]))
        if top_m2:
            ax3.barh([s["label"][:32] for s in top_m2], [s["rev_m2"] for s in top_m2], color="#0F4C81", height=0.6)

    elif page_key == "online":
        gs = fig.add_gridspec(2, 2, hspace=0.38, wspace=0.25, left=0.07, right=0.97, top=0.91, bottom=0.11)
        ax1 = fig.add_subplot(gs[0, 0])
        style_ax(ax1, "Distribuție Comenzi pe Intervale Zile de Livrare")
        bks = res["delivery_buckets"]
        ax1.bar([b[0] for b in bks], [b[1] for b in bks], color=["#2E7D32", "#008080", "#D97706", "#C62828"], width=0.55)

        ax2 = fig.add_subplot(gs[0, 1])
        style_ax(ax2, "KPI On-Time Delivery % (Livrare <= 7 zile)")
        ot = kpis["ontime_delivery_pct"] * 100.0
        rem = max(0.0, 100.0 - ot)
        ax2.pie(
            [ot, rem],
            labels=[f"La timp ({ot:.1f}%)", f"Întârziat ({rem:.1f}%)"],
            colors=["#2E7D32" if ot >= 75 else "#D97706", "#E2E8F0"],
            startangle=180,
            wedgeprops={"width": 0.42, "edgecolor": "#FFFFFF"},
            textprops={"fontsize": 8.5, "color": "#102A43"},
        )

        ax3 = fig.add_subplot(gs[1, :])
        style_ax(ax3, f"Venit după Data Comenzii vs. Data Livrării ({cur} — USERELATIONSHIP)")
        if ms:
            xs = list(range(len(ms)))
            ax3.plot(xs, [m["revenue"] for m in ms], color="#0F4C81", linewidth=2.0, label="După Order Date")
            ax3.plot(xs, [m["delivery_rev"] for m in ms], color="#7C3AED", linewidth=1.8, linestyle="--", label="După Delivery Date")
            step = max(1, len(ms) // 10)
            ax3.set_xticks(xs[::step])
            ax3.set_xticklabels([ms[i]["ym"] for i in xs[::step]], rotation=25, ha="right")
            ax3.legend(fontsize=8, frameon=False)

    else:  # scenarios
        gs = fig.add_gridspec(2, 2, hspace=0.38, wspace=0.25, left=0.07, right=0.97, top=0.91, bottom=0.11)
        ax1 = fig.add_subplot(gs[0, 0])
        style_ax(ax1, f"Scenariu What-If: Realizat vs. Target (+{kpis['growth_target_pct']*100:.0f}%)")
        vals = [kpis["revenue_target"], kpis["total_revenue"], kpis["total_profit"]]
        lbls = ["Revenue Target", "Total Revenue", "Total Profit"]
        cols = ["#64748B", kpis["kpi_color"], "#0F4C81"]
        bars = ax1.bar(lbls, vals, color=cols, width=0.5)
        for b, v in zip(bars, vals):
            ax1.text(b.get_x() + b.get_width() / 2, v, _fmt_num(v, cur), ha="center", va="bottom", fontsize=8, fontweight="bold")

        ax2 = fig.add_subplot(gs[0, 1])
        style_ax(ax2, "Simulare Sensibilitate Target (+0% .. +40% Growth)")
        base = kpis["revenue_target"] / max(0.01, 1.0 + kpis["growth_target_pct"])
        g_rates = [0, 10, 20, 30, 40]
        t_vals = [base * (1 + g / 100.0) for g in g_rates]
        ax2.plot([f"+{g}%" for g in g_rates], t_vals, color="#D97706", marker="o", linewidth=2.0, label="Target necesar")
        ax2.axhline(kpis["total_revenue"], color="#2E7D32", linestyle="--", linewidth=1.6, label="Venit Curent")
        ax2.legend(fontsize=8, frameon=False)

        ax3 = fig.add_subplot(gs[1, :])
        style_ax(ax3, "Conversie Multi-Currency a Venitului Total (RON / EUR / USD / GBP / CAD)")
        base_cur = star["base_currency"]
        rev_in_base = kpis["total_revenue"] * (FX_PER_USD[base_cur] / FX_PER_USD.get(cur, 1.0))
        c_list = ["RON", "EUR", "USD", "GBP", "CAD"]
        c_vals = [rev_in_base * (FX_PER_USD[c] / FX_PER_USD[base_cur]) for c in c_list]
        bars = ax3.bar(c_list, c_vals, color=FLUENT_COLORS[:len(c_list)], width=0.5)
        for b, v, cn in zip(bars, c_vals, c_list):
            ax3.text(b.get_x() + b.get_width() / 2, v, _fmt_num(v, cn), ha="center", va="bottom", fontsize=8)

    fig.suptitle(
        f"{star['dataset_name']}  •  {res['overview_title']}  •  {kpis['kpi_status']} ({_fmt_num(kpis['total_revenue'], cur)})",
        fontsize=11, fontweight="bold", color="#0F4C81", y=0.975,
    )


# ---------------------------------------------------------------------------
# 6. Export Dashboard Web Interactiv (.html) stil Power BI (7 pagini + Slicere live)
# ---------------------------------------------------------------------------

def export_bi_dashboard_html(
    star: dict,
    html_path: str,
    title: str | None = None,
    initial_slicers: dict | None = None,
    open_in_browser: bool = False,
) -> dict:
    """Generează o aplicație web BI single-file (.html) 100% interactivă cu 7 pagini,
    slicere globale, cross-filtering, drillthrough pe produs, arbore de descompunere și hartă.
    """
    app_title = title or f"{star['dataset_name']} — Executive BI Dashboard"
    init_sl = initial_slicers or {}

    # Împachetăm Star Schema compact în JSON pentru recalculare instantanee în browser (<15ms la 10.000 rânduri)
    payload = {
        "title": app_title,
        "dataset": star["dataset_name"],
        "baseCurrency": star["base_currency"],
        "currencies": star["currencies"],
        "fxPerUsd": FX_PER_USD,
        "fxMinDate": f"{star['min_year']:04d}-01-01",
        "fxOffsets": {c: (_det_hash(c) % 7) for c in star["currencies"]},
        "minYear": star["min_year"],
        "maxYear": star["max_year"],
        "initialSlicers": {
            "year": str(init_sl.get("year", "(all)")),
            "quarter": str(init_sl.get("quarter", "(all)")),
            "category": str(init_sl.get("category", "(all)")),
            "state": str(init_sl.get("state", "(all)")),
            "segment": str(init_sl.get("segment", "(all)")),
            "channel": str(init_sl.get("channel", "(all)")),
            "currency": str(init_sl.get("currency") or star["base_currency"]),
            "aggMode": str(init_sl.get("agg_mode", "SUM")).upper(),
            "growthTarget": round(float(init_sl.get("growth_target", 0.10)) * 100),
            "priceDelta": round(float(init_sl.get("price_delta", 0.0)) * 100),
        },
        "products": [
            [
                p["ProductKey"], p["Product Name"], p["Brand"], p["Category"],
                p["Subcategory"], p["Price Tier"], p["Unit Price USD"], p["Unit Cost USD"],
            ]
            for p in star["dim_products"]
        ],
        "customers": [
            [
                c["CustomerKey"], c["Name"], c["Gender"], c["Age Group"],
                c["Customer Segment"], c["City"], c["State"], c["Country"], c["Continent"],
            ]
            for c in star["dim_customers"]
        ],
        "stores": [
            [s["StoreKey"], s["Store Label"], s["Country"], s["State"], s["Square Meters"], s["Open Year"]]
            for s in star["dim_stores"]
        ],
        "sales": [
            [
                f["Order Number"], f["Order Date"], f["Delivery Date"],
                f["CustomerKey"], f["StoreKey"], f["ProductKey"],
                f["Quantity"], round(f["Revenue USD"], 2), round(f["Cost USD"], 2),
                f["Delivery Days"],
            ]
            for f in star["fact_sales"]
        ],
        "geo": {k: [v[0], v[1]] for k, v in star["geo_points"].items()},
    }
    data_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))

    html_doc = f"""<!DOCTYPE html>
<html lang="ro">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{_html.escape(app_title)}</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style>
  :root {{
    --bg: #eef2f6; --card: #ffffff; --navy: #0f2942; --primary: #0f4c81;
    --teal: #0d9488; --amber: #d97706; --green: #15803d; --red: #b91c1c;
    --purple: #6d28d9; --text: #102a43; --muted: #627d98; --border: #d9e2ec;
  }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: "Segoe UI", system-ui, -apple-system, sans-serif; background: var(--bg); color: var(--text); }}
  .app-shell {{ display: grid; grid-template-columns: 225px 1fr 250px; min-height: 100vh; }}
  /* Left Page Navigator (Power BI style) */
  .nav-rail {{ background: linear-gradient(180deg, #0b1f33 0%, #133657 100%); color: #fff; padding: 16px 12px; display: flex; flex-direction: column; gap: 6px; }}
  .brand-box {{ padding: 10px 10px 14px; border-bottom: 1px solid rgba(255,255,255,0.14); margin-bottom: 8px; }}
  .brand-badge {{ font-size: 0.72rem; text-transform: uppercase; letter-spacing: 1.2px; color: #5eead4; font-weight: 700; }}
  .brand-title {{ font-size: 1.02rem; font-weight: 700; margin-top: 4px; line-height: 1.25; }}
  .nav-hdr {{ font-size: 0.72rem; text-transform: uppercase; letter-spacing: 1px; color: #9fb3c8; padding: 4px 10px; }}
  .nav-btn {{ background: transparent; color: #dbeafe; border: 1px solid transparent; border-radius: 8px; padding: 10px 12px; text-align: left; font-size: 0.88rem; font-weight: 600; cursor: pointer; transition: all 0.15s; display: flex; align-items: center; gap: 9px; }}
  .nav-btn:hover {{ background: rgba(255,255,255,0.09); color: #fff; }}
  .nav-btn.active {{ background: #0d9488; color: #fff; box-shadow: 0 3px 10px rgba(13,148,136,0.35); }}
  .nav-foot {{ margin-top: auto; font-size: 0.75rem; color: #9fb3c8; padding: 10px; border-top: 1px solid rgba(255,255,255,0.12); line-height: 1.4; }}

  /* Center Canvas */
  .main-area {{ padding: 16px 20px 28px; overflow-x: hidden; }}
  .top-header {{ display: flex; justify-content: space-between; align-items: center; background: var(--card); padding: 12px 18px; border-radius: 10px; border: 1px solid var(--border); margin-bottom: 14px; box-shadow: 0 1px 4px rgba(15,41,66,0.05); flex-wrap: wrap; gap: 10px; }}
  .top-header h1 {{ margin: 0; font-size: 1.26rem; color: var(--navy); }}
  .top-sub {{ font-size: 0.83rem; color: var(--muted); margin-top: 2px; }}
  .status-pill {{ padding: 6px 13px; border-radius: 20px; font-weight: 700; font-size: 0.84rem; }}
  .kpi-strip {{ display: grid; grid-template-columns: repeat(6, minmax(135px, 1fr)); gap: 10px; margin-bottom: 14px; }}
  .kpi-card {{ background: var(--card); border: 1px solid var(--border); border-top: 3.5px solid var(--primary); border-radius: 9px; padding: 10px 12px; box-shadow: 0 1px 4px rgba(15,41,66,0.04); }}
  .kpi-card.teal {{ border-top-color: var(--teal); }}
  .kpi-card.amber {{ border-top-color: var(--amber); }}
  .kpi-card.green {{ border-top-color: var(--green); }}
  .kpi-card.red {{ border-top-color: var(--red); }}
  .kpi-lbl {{ font-size: 0.73rem; text-transform: uppercase; letter-spacing: 0.5px; color: var(--muted); font-weight: 700; }}
  .kpi-val {{ font-size: 1.28rem; font-weight: 800; color: var(--navy); margin: 4px 0 2px; }}
  .kpi-sub {{ font-size: 0.76rem; color: var(--muted); }}

  .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; margin-bottom: 14px; }}
  .grid-3 {{ display: grid; grid-template-columns: 1.35fr 1fr; gap: 14px; margin-bottom: 14px; }}
  .visual-card {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 14px 16px; box-shadow: 0 1px 5px rgba(15,41,66,0.04); display: flex; flex-direction: column; }}
  .visual-card.full {{ margin-bottom: 14px; }}
  .v-title {{ font-size: 0.92rem; font-weight: 700; color: var(--navy); margin: 0 0 10px; display: flex; justify-content: space-between; align-items: center; }}
  .v-hint {{ font-size: 0.73rem; font-weight: 500; color: var(--muted); }}
  .svg-host {{ width: 100%; min-height: 250px; position: relative; }}
  #bi-leaflet-map {{ width: 100%; height: 290px; border-radius: 8px; border: 1px solid var(--border); }}

  /* Right Slicers Pane */
  .slicer-pane {{ background: #f8fafc; border-left: 1px solid var(--border); padding: 16px 14px; display: flex; flex-direction: column; gap: 11px; }}
  .slicer-hdr {{ font-size: 0.92rem; font-weight: 800; color: var(--navy); display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid var(--border); padding-bottom: 8px; }}
  .reset-btn {{ background: #e2e8f0; border: none; color: var(--navy); padding: 4px 9px; border-radius: 5px; font-size: 0.75rem; font-weight: 700; cursor: pointer; }}
  .reset-btn:hover {{ background: #cbd5e1; }}
  .sl-group label {{ display: block; font-size: 0.76rem; font-weight: 700; color: #334e68; margin-bottom: 4px; }}
  .sl-group select, .sl-group input[type=range] {{ width: 100%; padding: 6px 8px; border-radius: 6px; border: 1px solid #cbd5e1; background: #fff; font-size: 0.83rem; color: var(--text); }}
  .sl-val-badge {{ float: right; color: var(--primary); font-weight: 800; }}
  .active-filters {{ font-size: 0.75rem; color: var(--muted); background: #fff; border: 1px dashed #cbd5e1; border-radius: 7px; padding: 8px; line-height: 1.4; }}

  /* Tables & Matrix */
  .tbl-scroll {{ overflow-x: auto; max-height: 320px; overflow-y: auto; }}
  table.bi-tbl {{ width: 100%; border-collapse: collapse; font-size: 0.81rem; }}
  table.bi-tbl th {{ position: sticky; top: 0; background: #102a43; color: #fff; text-align: left; padding: 7px 9px; font-weight: 600; z-index: 2; }}
  table.bi-tbl td {{ padding: 6px 9px; border-bottom: 1px solid #e2e8f0; }}
  table.bi-tbl tr:hover td {{ background: #f0f9ff; cursor: pointer; }}
  .bar-cell {{ position: relative; min-width: 95px; }}
  .bar-fill {{ position: absolute; left: 0; top: 3px; bottom: 3px; background: rgba(13,148,136,0.20); border-radius: 3px; }}
  .bar-txt {{ position: relative; z-index: 1; font-weight: 600; }}
  .abc-pill {{ display: inline-block; padding: 1px 7px; border-radius: 10px; font-weight: 700; font-size: 0.73rem; color: #fff; }}
  .abc-A {{ background: #0f4c81; }} .abc-B {{ background: #0d9488; }} .abc-C {{ background: #d97706; }}

  /* Decomposition Tree */
  .decomp-wrap {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; }}
  .decomp-col {{ background: #f8fafc; border: 1px solid var(--border); border-radius: 8px; padding: 8px; max-height: 295px; overflow-y: auto; }}
  .decomp-col-hdr {{ font-size: 0.74rem; font-weight: 800; text-transform: uppercase; color: var(--muted); margin-bottom: 6px; }}
  .decomp-node {{ padding: 6px 8px; border-radius: 6px; border: 1px solid #e2e8f0; background: #fff; margin-bottom: 5px; cursor: pointer; font-size: 0.79rem; }}
  .decomp-node.sel {{ border-color: var(--teal); background: #f0fdfa; box-shadow: 0 0 0 1px var(--teal); }}
  .decomp-bar {{ height: 5px; background: #e2e8f0; border-radius: 3px; margin-top: 4px; overflow: hidden; }}
  .decomp-bar > div {{ height: 100%; background: var(--primary); }}

  /* Tooltip & Drillthrough Modal */
  #bi-tooltip {{ position: fixed; pointer-events: none; background: rgba(15,41,66,0.95); color: #fff; padding: 7px 10px; border-radius: 6px; font-size: 0.78rem; z-index: 9999; display: none; box-shadow: 0 4px 12px rgba(0,0,0,0.22); line-height: 1.35; }}
  .modal-bg {{ position: fixed; inset: 0; background: rgba(15,41,66,0.55); display: none; align-items: center; justify-content: center; z-index: 1000; padding: 20px; }}
  .modal-box {{ background: #fff; border-radius: 12px; max-width: 820px; width: 100%; padding: 20px 24px; box-shadow: 0 12px 35px rgba(0,0,0,0.25); max-height: 90vh; overflow-y: auto; }}
  @media (max-width: 1120px) {{
    .app-shell {{ grid-template-columns: 1fr; }}
    .kpi-strip {{ grid-template-columns: repeat(3, 1fr); }}
    .grid-2, .grid-3 {{ grid-template-columns: 1fr; }}
  }}
</style>
</head>
<body>
<div id="bi-tooltip"></div>
<div class="modal-bg" id="drill-modal" onclick="if(event.target===this)closeDrillModal()">
  <div class="modal-box" id="drill-content"></div>
</div>

<div class="app-shell">
  <!-- Left Navigation Rail -->
  <aside class="nav-rail">
    <div class="brand-box">
      <div class="brand-badge">PROIECT SAD • BI</div>
      <div class="brand-title" id="nav-dataset-title"></div>
    </div>
    <div class="nav-hdr">Pagini Raport</div>
    <button class="nav-btn active" data-page="overview" onclick="switchPage('overview')">📊 1. Overview</button>
    <button class="nav-btn" data-page="time" onclick="switchPage('time')">📈 2. Time &amp; Trends</button>
    <button class="nav-btn" data-page="products" onclick="switchPage('products')">📦 3. Products &amp; ABC</button>
    <button class="nav-btn" data-page="customers" onclick="switchPage('customers')">👥 4. Customers</button>
    <button class="nav-btn" data-page="stores" onclick="switchPage('stores')">🏬 5. Stores &amp; Channels</button>
    <button class="nav-btn" data-page="online" onclick="switchPage('online')">🚚 6. Online &amp; Delivery</button>
    <button class="nav-btn" data-page="scenarios" onclick="switchPage('scenarios')">🎯 7. Scenarios &amp; FX</button>
    <div class="nav-foot">
      Model Star Schema:<br>
      • Fact_Sales (<span id="meta-lines">0</span> linii)<br>
      • Dim_Products / Customers<br>
      • Dim_Stores / Dim_Date / FX<br>
      Click pe un produs din tabel pentru <b>Details Drillthrough</b>.
    </div>
  </aside>

  <!-- Center Report Canvas -->
  <main class="main-area">
    <div class="top-header">
      <div>
        <h1 id="page-heading">Overview</h1>
        <div class="top-sub" id="page-subheading"></div>
      </div>
      <div id="goal-badge" class="status-pill"></div>
    </div>
    <div class="kpi-strip" id="kpi-strip"></div>
    <div id="page-canvas"></div>
  </main>

  <!-- Right Slicers & What-If Panel -->
  <aside class="slicer-pane">
    <div class="slicer-hdr">
      <span>🔎 Filters &amp; Slicers</span>
      <button class="reset-btn" onclick="resetSlicers()">Reset</button>
    </div>
    <div class="sl-group"><label>An (Dim_Date[Year])</label><select id="sl-year" onchange="onSlicerChange()"></select></div>
    <div class="sl-group"><label>Trimestru (Quarter)</label><select id="sl-quarter" onchange="onSlicerChange()"></select></div>
    <div class="sl-group"><label>Categorie (Dim_Products)</label><select id="sl-category" onchange="onSlicerChange()"></select></div>
    <div class="sl-group"><label>Regiune / Stat</label><select id="sl-state" onchange="onSlicerChange()"></select></div>
    <div class="sl-group"><label>Segment Client (RFM/VIP)</label><select id="sl-segment" onchange="onSlicerChange()"></select></div>
    <div class="sl-group"><label>Canal (Channel)</label><select id="sl-channel" onchange="onSlicerChange()"></select></div>
    <div class="sl-group"><label>Monedă (Currency Selector)</label><select id="sl-currency" onchange="onSlicerChange()"></select></div>
    <div class="sl-group">
      <label>Agregare KPI (SUM vs AVERAGE)</label>
      <select id="sl-agg" onchange="onSlicerChange()">
        <option value="SUM">SUM — Total Agregat</option>
        <option value="AVERAGE">AVERAGE — Medie / Tranzacție</option>
      </select>
    </div>
    <div class="sl-group">
      <label>What-If Growth Target <span class="sl-val-badge" id="lbl-growth">+10%</span></label>
      <input type="range" id="sl-growth" min="0" max="50" step="1" value="10" oninput="onSlicerChange()">
    </div>
    <div class="sl-group">
      <label>Simulare Preț Δ % <span class="sl-val-badge" id="lbl-price">0%</span></label>
      <input type="range" id="sl-price" min="-25" max="30" step="1" value="0" oninput="onSlicerChange()">
    </div>
    <div class="active-filters" id="active-filters"></div>
  </aside>
</div>

<script>
const BI = {data_json};
const COLORS = ["#0f4c81","#0d9488","#d97706","#15803d","#6d28d9","#b91c1c","#0284c7","#475569"];
let currentPage = "overview";
let decompSel = {{ state: null, segment: null, category: null }};
let geoExpanded = new Set();
let prodExpanded = new Set();
let leafletMap = null;

const prodMap = new Map(BI.products.map(p => [p[0], {{key:p[0], name:p[1], brand:p[2], cat:p[3], subcat:p[4], tier:p[5], price:p[6], cost:p[7]}}]));
const custMap = new Map(BI.customers.map(c => [pKey(c[0]), {{key:c[0], name:c[1], gender:c[2], ageGroup:c[3], seg:c[4], city:c[5], state:c[6], country:c[7], continent:c[8]||"Global"}}]));
function pKey(k) {{ return k; }}
const storeMap = new Map(BI.stores.map(s => [s[0], {{key:s[0], label:s[1], country:s[2], state:s[3], sqm:s[4], openYear:s[5]}}]));

function fmtNum(v, cur="") {{
  if (v === null || v === undefined || isNaN(v)) return "n/a";
  const a = Math.abs(v);
  let s = a >= 1e6 ? (v/1e6).toFixed(2)+"M" : (a >= 1e4 ? (v/1e3).toFixed(1)+"K" : (a > 0 && a < 100 ? v.toLocaleString("en-US", {{maximumFractionDigits:2}}) : v.toLocaleString("en-US", {{maximumFractionDigits:0}})));
  return cur ? s + " " + cur : s;
}}
function fmtPct(v) {{
  if (v === null || v === undefined || isNaN(v)) return "n/a";
  return (v >= 0 ? "+" : "") + (v * 100).toFixed(1) + "%";
}}
function esc(s) {{
  return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
}}
function showTip(ev, html) {{
  const t = document.getElementById("bi-tooltip");
  t.innerHTML = html; t.style.display = "block";
  t.style.left = Math.min(window.innerWidth - 230, ev.clientX + 14) + "px";
  t.style.top = Math.max(10, ev.clientY - 28) + "px";
}}
function hideTip() {{ document.getElementById("bi-tooltip").style.display = "none"; }}

function fillSelect(id, opts, val) {{
  const el = document.getElementById(id);
  el.innerHTML = opts.map(o => `<option value="${{esc(o)}}">${{esc(o)}}</option>`).join("");
  el.value = opts.includes(val) ? val : opts[0];
}}

function initControls() {{
  document.getElementById("nav-dataset-title").textContent = BI.dataset;
  document.getElementById("meta-lines").textContent = BI.sales.length.toLocaleString();
  const years = ["(all)", ...Array.from(new Set(BI.sales.map(s => s[1].slice(0,4)))).sort()];
  const cats = ["(all)", ...Array.from(new Set(BI.products.map(p => p[3]))).sort()];
  const states = ["(all)", ...Array.from(new Set(BI.customers.map(c => c[6]))).sort()];
  const segs = ["(all)", ...Array.from(new Set(BI.customers.map(c => c[4]))).sort()];
  const ini = BI.initialSlicers;
  fillSelect("sl-year", years, ini.year);
  fillSelect("sl-quarter", ["(all)","Q1","Q2","Q3","Q4"], ini.quarter);
  fillSelect("sl-category", cats, ini.category);
  fillSelect("sl-state", states, ini.state);
  fillSelect("sl-segment", segs, ini.segment);
  fillSelect("sl-channel", ["(all)","Online","In-store"], ini.channel);
  fillSelect("sl-currency", BI.currencies, ini.currency);
  document.getElementById("sl-agg").value = (ini.aggMode === "AVERAGE") ? "AVERAGE" : "SUM";
  document.getElementById("sl-growth").value = ini.growthTarget;
  document.getElementById("sl-price").value = ini.priceDelta;
}}

function resetSlicers() {{
  ["sl-year","sl-quarter","sl-category","sl-state","sl-segment","sl-channel"].forEach(id => document.getElementById(id).value = "(all)");
  document.getElementById("sl-currency").value = BI.baseCurrency;
  document.getElementById("sl-agg").value = "SUM";
  document.getElementById("sl-growth").value = 10;
  document.getElementById("sl-price").value = 0;
  decompSel = {{ state: null, segment: null, category: null }};
  onSlicerChange();
}}

function getSlicers() {{
  return {{
    year: document.getElementById("sl-year").value,
    quarter: document.getElementById("sl-quarter").value,
    category: document.getElementById("sl-category").value,
    state: document.getElementById("sl-state").value,
    segment: document.getElementById("sl-segment").value,
    channel: document.getElementById("sl-channel").value,
    currency: document.getElementById("sl-currency").value,
    aggMode: document.getElementById("sl-agg").value,
    growth: parseFloat(document.getElementById("sl-growth").value) / 100.0,
    priceDelta: parseFloat(document.getElementById("sl-price").value) / 100.0,
  }};
}}

function fxRate(cur, dateStr) {{
  if (cur === BI.baseCurrency) return 1.0;
  const base = BI.fxPerUsd[cur] / BI.fxPerUsd[BI.baseCurrency];
  const tCur = Date.parse(dateStr + "T00:00:00Z");
  const tMin = Date.parse((BI.fxMinDate || (BI.minYear + "-01-01")) + "T00:00:00Z");
  const dayIdx = Math.round((tCur - tMin) / 86400000);
  const off = (BI.fxOffsets && Object.prototype.hasOwnProperty.call(BI.fxOffsets, cur)) ? BI.fxOffsets[cur] : 0;
  return Math.round(base * (1.0 + 0.018 * Math.sin(dayIdx / 29.0 + off)) * 1e6) / 1e6;
}}

function computeModel() {{
  const sl = getSlicers();
  document.getElementById("lbl-growth").textContent = "+" + Math.round(sl.growth*100) + "%";
  document.getElementById("lbl-price").textContent = (sl.priceDelta>=0?"+":"") + Math.round(sl.priceDelta*100) + "%";

  const pMult = 1.0 + sl.priceDelta;
  const allYmRev = new Map();
  const delivYmRev = new Map();
  const dimRows = [];

  for (const s of BI.sales) {{
    const p = prodMap.get(s[5]);
    const c = custMap.get(s[3]);
    const ch = s[4] === 0 ? "Online" : "In-store";
    if (sl.category !== "(all)" && p.cat !== sl.category) continue;
    if (sl.state !== "(all)" && c.state !== sl.state) continue;
    if (sl.segment !== "(all)" && c.seg !== sl.segment) continue;
    if (sl.channel !== "(all)" && ch !== sl.channel) continue;
    const fx = fxRate(sl.currency, s[1]);
    const rev = s[7] * pMult * fx;
    const cost = s[8] * fx;
    const ym = s[1].slice(0,7);
    const dym = s[2].slice(0,7);
    allYmRev.set(ym, (allYmRev.get(ym) || 0) + rev);
    delivYmRev.set(dym, (delivYmRev.get(dym) || 0) + rev);
    dimRows.push({{ s, p, c, ch, rev, cost, ym }});
  }}

  const rows = [];
  for (const r of dimRows) {{
    const yr = r.ym.slice(0,4);
    const mo = parseInt(r.ym.slice(5,7), 10);
    const q = "Q" + (Math.floor((mo - 1) / 3) + 1);
    if (sl.year !== "(all)" && yr !== sl.year) continue;
    if (sl.quarter !== "(all)" && q !== sl.quarter) continue;
    rows.push(r);
  }}

  let totRev=0, totCost=0, units=0, onlineRev=0, instoreRev=0, onLines=0, onTime=0, sumDeliv=0, maxDeliv=0;
  const orders = new Map(), custSet = new Set(), storeSet = new Set();
  const catRev = new Map(), subRev = new Map(), stateRev = new Map(), segRev = new Map();
  const prodAgg = new Map(), custAgg = new Map(), storeAgg = new Map(), ymAgg = new Map();
  const ageGen = new Map(), buckets = new Map([["01-03 zile",0],["04-06 zile",0],["07-09 zile",0],["10+ zile",0]]);
  const tierCat = new Map(), geoAgg = new Map();

  for (const r of rows) {{
    const {{ s, p, c, ch, rev, cost, ym }} = r;
    const prof = rev - cost;
    const ddays = s[9];
    totRev += rev; totCost += cost; units += s[6];
    orders.set(s[0], (orders.get(s[0]) || 0) + rev);
    custSet.add(c.key);
    sumDeliv += ddays; if (ddays > maxDeliv) maxDeliv = ddays;
    const bk = ddays <= 3 ? "01-03 zile" : (ddays <= 6 ? "04-06 zile" : (ddays <= 9 ? "07-09 zile" : "10+ zile"));
    buckets.set(bk, buckets.get(bk) + 1);

    if (s[4] === 0) {{ onlineRev += rev; onLines++; if (ddays <= 7) onTime++; }}
    else {{ instoreRev += rev; storeSet.add(s[4]); }}

    catRev.set(p.cat, (catRev.get(p.cat)||0) + rev);
    subRev.set(p.subcat, (subRev.get(p.subcat)||0) + rev);
    stateRev.set(c.state, (stateRev.get(c.state)||0) + rev);
    segRev.set(c.seg, (segRev.get(c.seg)||0) + rev);

    const pa = prodAgg.get(p.key) || {{ p, rev:0, prof:0, qty:0, byYm: new Map() }};
    pa.rev += rev; pa.prof += prof; pa.qty += s[6];
    pa.byYm.set(ym, (pa.byYm.get(ym)||0) + rev);
    prodAgg.set(p.key, pa);

    const ca = custAgg.get(c.key) || {{ c, rev:0, prof:0, lines:0 }};
    ca.rev += rev; ca.prof += prof; ca.lines++;
    custAgg.set(c.key, ca);

    const sa = storeAgg.get(s[4]) || {{ st: storeMap.get(s[4]), rev:0, prof:0, lines:0 }};
    sa.rev += rev; sa.prof += prof; sa.lines++;
    storeAgg.set(s[4], sa);

    const ya = ymAgg.get(ym) || {{ rev:0, prof:0, online:0, instore:0 }};
    ya.rev += rev; ya.prof += prof;
    if (s[4]===0) ya.online += rev; else ya.instore += rev;
    ymAgg.set(ym, ya);

    const agKey = c.ageGroup + "|" + c.gender;
    if (!ageGen.has(agKey)) ageGen.set(agKey, new Set());
    ageGen.get(agKey).add(c.key);

    const tcKey = p.cat + "|" + p.tier;
    tierCat.set(tcKey, (tierCat.get(tcKey)||0) + rev);

    const loc = c.city !== c.state ? (c.city + ", " + c.state) : c.state;
    const ga = geoAgg.get(loc) || {{ rev:0, lines:0, state:c.state }};
    ga.rev += rev; ga.lines++;
    geoAgg.set(loc, ga);
  }}

  const allYms = Array.from(allYmRev.keys()).sort();
  const selYms = Array.from(ymAgg.keys()).sort();
  let ytdByYr = {{}};
  const monthly = [];
  for (let i=0; i<allYms.length; i++) {{
    const ym = allYms[i], yr = ym.slice(0,4), mo = ym.slice(5,7);
    const v = allYmRev.get(ym) || 0;
    ytdByYr[yr] = (ytdByYr[yr]||0) + v;
    const pyYm = (parseInt(yr,10)-1) + "-" + mo;
    const py = allYmRev.has(pyYm) ? allYmRev.get(pyYm) : null;
    const prev = i > 0 ? allYmRev.get(allYms[i-1]) : null;
    let r3 = 0; for (let j=Math.max(0,i-2); j<=i; j++) r3 += allYmRev.get(allYms[j]);
    if (ymAgg.has(ym)) {{
      const ya = ymAgg.get(ym);
      monthly.push({{
        ym, rev: ya.rev, prof: ya.prof, online: ya.online, instore: ya.instore,
        ytd: ytdByYr[yr], py, prev, r3, deliv: delivYmRev.get(ym)||0,
        mom: (prev && prev>0) ? (v-prev)/prev : null
      }});
    }}
  }}

  let pySum = 0, hasPy = false;
  for (const ym of selYms) {{
    const pyYm = (parseInt(ym.slice(0,4),10)-1) + "-" + ym.slice(5,7);
    if (allYmRev.has(pyYm)) {{ hasPy = true; pySum += allYmRev.get(pyYm); }}
  }}
  const baseTarget = (hasPy && pySum > 0) ? pySum : (totRev * 0.92);
  const revTarget = baseTarget * (1.0 + sl.growth);
  const hit = totRev >= revTarget;
  const lastM = monthly.length ? monthly[monthly.length-1] : {{}};
  let vipCnt = 0; custSet.forEach(k => {{ if (custMap.get(k).seg === "1-VIP") vipCnt++; }});
  let sqmSum = 0; storeSet.forEach(k => {{ sqmSum += (storeMap.get(k)?.sqm || 0); }});
  if (!sqmSum) BI.stores.forEach(s => {{ if (s[0]!==0) sqmSum += s[4]; }});

  return {{
    sl, rows, totRev, totCost, totProf: totRev-totCost,
    margin: totRev ? (totRev-totCost)/totRev : 0,
    units, ordersCnt: orders.size, linesCnt: rows.length,
    aov: orders.size ? totRev/orders.size : 0,
    custCnt: custSet.size, vipCnt,
    avgRevCust: custSet.size ? totRev/custSet.size : 0,
    ytd: lastM.ytd || totRev, r3m: lastM.r3 || totRev,
    mom: lastM.mom, yoy: (hasPy && pySum>0) ? (totRev-pySum)/pySum : null,
    pySum: hasPy ? pySum : null,
    onlineRev, instoreRev, onlineShare: totRev ? onlineRev/totRev : 0,
    revM2: sqmSum ? instoreRev/sqmSum : 0, activeStores: storeSet.size,
    avgDeliv: rows.length ? sumDeliv/rows.length : 0, maxDeliv,
    onTimePct: onLines ? onTime/onLines : (rows.length ? (buckets.get("01-03 zile")+buckets.get("04-06 zile"))/rows.length : 0),
    revTarget, targetGap: totRev - revTarget, hit,
    monthly,
    byCat: Array.from(catRev.entries()).sort((a,b)=>b[1]-a[1]),
    bySub: Array.from(subRev.entries()).sort((a,b)=>b[1]-a[1]),
    byState: Array.from(stateRev.entries()).sort((a,b)=>b[1]-a[1]),
    bySeg: Array.from(segRev.entries()).sort((a,b)=>a[0].localeCompare(b[0])),
    prods: Array.from(prodAgg.values()).sort((a,b)=>b.rev-a.rev),
    custs: Array.from(custAgg.values()).sort((a,b)=>b.rev-a.rev),
    stores: Array.from(storeAgg.values()).sort((a,b)=>b.rev-a.rev),
    ageGen, buckets, tierCat, geoAgg
  }};
}}

/* --- SVG Visual Primitives --- */
function svgLineChart(items, seriesDefs, h=245) {{
  if (!items.length) return "<div class='v-hint'>Fără date în selecția curentă.</div>";
  const w=620, padL=56, padR=18, padT=18, padB=42;
  let maxV = 1;
  seriesDefs.forEach(sd => items.forEach(it => {{ const v = it[sd.key]; if (v!==null && v>maxV) maxV=v; }}));
  const xAt = i => padL + (items.length===1 ? (w-padL-padR)/2 : i*(w-padL-padR)/(items.length-1));
  const yAt = v => padT + (h-padT-padB)*(1 - (v||0)/maxV);
  let grid = "";
  for (let g=0; g<=4; g++) {{
    const gv = maxV*g/4, gy = yAt(gv);
    grid += `<line x1="${{padL}}" y1="${{gy}}" x2="${{w-padR}}" y2="${{gy}}" stroke="#e2e8f0" stroke-dasharray="3,3"/>`;
    grid += `<text x="${{padL-6}}" y="${{gy+4}}" text-anchor="end" font-size="10" fill="#627d98">${{fmtNum(gv)}}</text>`;
  }}
  let paths = "", dots = "", leg = "";
  seriesDefs.forEach((sd, si) => {{
    const pts = items.map((it,i) => it[sd.key]!==null ? `${{xAt(i).toFixed(1)}},${{yAt(it[sd.key]).toFixed(1)}}` : null).filter(Boolean);
    if (!pts.length) return;
    if (sd.area) {{
      paths += `<polygon points="${{xAt(0)}},${{h-padB}} ${{pts.join(' ')}} ${{xAt(items.length-1)}},${{h-padB}}" fill="${{sd.color}}" fill-opacity="0.12"/>`;
    }}
    paths += `<polyline fill="none" stroke="${{sd.color}}" stroke-width="${{sd.dash?'2':'2.5'}}" ${{sd.dash?'stroke-dasharray="5,4"':''}} points="${{pts.join(' ')}}"/>`;
    items.forEach((it,i) => {{
      if (it[sd.key]===null) return;
      const tip = esc(`<b>${{it.ym}}</b><br>${{sd.label}}: ${{fmtNum(it[sd.key])}}`);
      dots += `<circle cx="${{xAt(i).toFixed(1)}}" cy="${{yAt(it[sd.key]).toFixed(1)}}" r="3.6" fill="${{sd.color}}" onmousemove="showTip(event,'${{tip}}')" onmouseout="hideTip()"/>`;
    }});
    leg += `<span style="margin-right:12px;font-size:0.76rem;color:#334e68;"><span style="display:inline-block;width:10px;height:10px;background:${{sd.color}};border-radius:2px;margin-right:4px;"></span>${{esc(sd.label)}}</span>`;
  }});
  const step = Math.max(1, Math.ceil(items.length / 9));
  let xlbls = "";
  items.forEach((it,i) => {{
    if (i % step === 0 || i === items.length-1)
      xlbls += `<text x="${{xAt(i)}}" y="${{h-14}}" text-anchor="middle" font-size="10" fill="#486581">${{esc(it.ym)}}</text>`;
  }});
  return `<div>${{leg}}</div><svg viewBox="0 0 ${{w}} ${{h}}" style="width:100%;height:auto;">${{grid}}${{paths}}${{dots}}${{xlbls}}</svg>`;
}}

function svgBarChart(pairs, cur="", horiz=false, clickFilterKey=null) {{
  if (!pairs.length) return "<div class='v-hint'>Fără date.</div>";
  const top = pairs.slice(0, 10);
  const maxV = Math.max(...top.map(p => Math.abs(p[1])), 1);
  if (horiz) {{
    const h = Math.max(190, top.length * 26 + 24), w = 560, padL = 155, padR = 72;
    let rows = "";
    top.forEach((p, i) => {{
      const y = 12 + i * 25, bw = Math.max(2, (Math.abs(p[1]) / maxV) * (w - padL - padR));
      const clk = clickFilterKey ? `onclick="applyQuickFilter('${{clickFilterKey}}','${{esc(p[0])}}')" style="cursor:pointer"` : "";
      rows += `<g ${{clk}} onmousemove="showTip(event,'<b>${{esc(p[0])}}</b>: ${{fmtNum(p[1],cur)}}')" onmouseout="hideTip()">
        <text x="${{padL-8}}" y="${{y+13}}" text-anchor="end" font-size="11" fill="#102a43">${{esc(p[0].slice(0,22))}}</text>
        <rect x="${{padL}}" y="${{y+2}}" width="${{bw}}" height="16" rx="3" fill="${{COLORS[i%COLORS.length]}}"/>
        <text x="${{padL+bw+6}}" y="${{y+13}}" font-size="10.5" font-weight="600" fill="#334e68">${{fmtNum(p[1],cur)}}</text>
      </g>`;
    }});
    return `<svg viewBox="0 0 ${{w}} ${{h}}" style="width:100%;height:auto;">${{rows}}</svg>`;
  }}
  const w=560, h=240, padL=52, padR=16, padT=20, padB=52;
  const slot = (w - padL - padR) / top.length;
  let bars = "";
  top.forEach((p, i) => {{
    const bh = Math.max(2, (Math.abs(p[1]) / maxV) * (h - padT - padB));
    const x = padL + i * slot + slot * 0.16, bw = slot * 0.68, y = h - padB - bh;
    const col = p[2] || COLORS[i % COLORS.length];
    const clk = clickFilterKey ? `onclick="applyQuickFilter('${{clickFilterKey}}','${{esc(p[0])}}')" style="cursor:pointer"` : "";
    bars += `<g ${{clk}} onmousemove="showTip(event,'<b>${{esc(p[0])}}</b>: ${{fmtNum(p[1],cur)}}')" onmouseout="hideTip()">
      <rect x="${{x}}" y="${{y}}" width="${{bw}}" height="${{bh}}" rx="3" fill="${{col}}"/>
      <text x="${{x+bw/2}}" y="${{y-4}}" text-anchor="middle" font-size="9.5" font-weight="600" fill="#102a43">${{fmtNum(p[1])}}</text>
      <text x="${{x+bw/2}}" y="${{h-padB+14}}" text-anchor="end" transform="rotate(-24 ${{x+bw/2}} ${{h-padB+14}})" font-size="10" fill="#334e68">${{esc(p[0].slice(0,15))}}</text>
    </g>`;
  }});
  return `<svg viewBox="0 0 ${{w}} ${{h}}" style="width:100%;height:auto;">${{bars}}</svg>`;
}}

function svgDonut(pairs, cur="") {{
  const nz = pairs.filter(p => p[1] > 0);
  if (!nz.length) return "<div class='v-hint'>Fără date.</div>";
  const tot = nz.reduce((a,b)=>a+b[1], 0) || 1;
  let acc = 0, arcs = "", leg = "";
  const cx=115, cy=110, r=82, ir=48;
  nz.forEach((p, i) => {{
    const frac = p[1] / tot;
    const a0 = acc * 2 * Math.PI - Math.PI/2;
    acc += frac;
    const a1 = acc * 2 * Math.PI - Math.PI/2;
    const large = frac > 0.5 ? 1 : 0;
    const col = COLORS[i % COLORS.length];
    if (frac >= 0.999) {{
      arcs += `<circle cx="${{cx}}" cy="${{cy}}" r="${{(r+ir)/2}}" fill="none" stroke="${{col}}" stroke-width="${{r-ir}}"/>`;
    }} else {{
      const x0=cx+r*Math.cos(a0), y0=cy+r*Math.sin(a0), x1=cx+r*Math.cos(a1), y1=cy+r*Math.sin(a1);
      const ix0=cx+ir*Math.cos(a1), iy0=cy+ir*Math.sin(a1), ix1=cx+ir*Math.cos(a0), iy1=cy+ir*Math.sin(a0);
      const d = `M ${{x0}} ${{y0}} A ${{r}} ${{r}} 0 ${{large}} 1 ${{x1}} ${{y1}} L ${{ix0}} ${{iy0}} A ${{ir}} ${{ir}} 0 ${{large}} 0 ${{ix1}} ${{iy1}} Z`;
      arcs += `<path d="${{d}}" fill="${{col}}" stroke="#fff" stroke-width="1.5" onmousemove="showTip(event,'<b>${{esc(p[0])}}</b>: ${{fmtNum(p[1],cur)}} (${{(frac*100).toFixed(1)}}%)')" onmouseout="hideTip()"/>`;
    }}
    leg += `<div style="display:flex;justify-content:space-between;font-size:0.79rem;margin-bottom:5px;gap:8px;">
      <span><span style="display:inline-block;width:10px;height:10px;border-radius:2px;background:${{col}};margin-right:6px;"></span>${{esc(p[0])}}</span>
      <b>${{(frac*100).toFixed(1)}}%</b></div>`;
  }});
  arcs += `<text x="${{cx}}" y="${{cy-2}}" text-anchor="middle" font-size="13" font-weight="800" fill="#0f2942">${{fmtNum(tot)}}</text>
           <text x="${{cx}}" y="${{cy+14}}" text-anchor="middle" font-size="10" fill="#627d98">${{esc(cur)}}</text>`;
  return `<div style="display:flex;align-items:center;gap:14px;"><svg viewBox="0 0 230 220" style="width:215px;flex-shrink:0;">${{arcs}}</svg><div style="flex:1;">${{leg}}</div></div>`;
}}

function applyQuickFilter(kind, val) {{
  const id = {{ category:"sl-category", state:"sl-state", segment:"sl-segment", channel:"sl-channel" }}[kind];
  if (!id) return;
  const el = document.getElementById(id);
  el.value = (el.value === val) ? "(all)" : val;
  onSlicerChange();
}}

function openDrillModal(prodKey) {{
  const m = computeModel();
  const pa = m.prods.find(x => x.p.key === prodKey);
  if (!pa) return;
  const p = pa.p, cur = m.sl.currency;
  const ymPairs = Array.from(pa.byYm.entries()).sort((a,b)=>a[0].localeCompare(b[0])).map(([ym,rev]) => ({{ym, rev}}));
  document.getElementById("drill-content").innerHTML = `
    <div style="display:flex;justify-content:space-between;align-items:start;margin-bottom:12px;">
      <div>
        <div style="font-size:0.75rem;font-weight:800;color:#0d9488;text-transform:uppercase;">Details Products • Drillthrough</div>
        <h2 style="margin:3px 0 0;color:#0f2942;">${{esc(p.name)}}</h2>
        <div style="font-size:0.83rem;color:#627d98;">Categorie: <b>${{esc(p.cat)}}</b> &nbsp;|&nbsp; Subcategorie/Brand: <b>${{esc(p.subcat)}}</b> &nbsp;|&nbsp; Tier: <b>${{esc(p.tier)}}</b></div>
      </div>
      <button class="reset-btn" onclick="closeDrillModal()">✕ Închide</button>
    </div>
    <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:14px;">
      <div class="kpi-card"><div class="kpi-lbl">Venit Produs</div><div class="kpi-val">${{fmtNum(pa.rev, cur)}}</div></div>
      <div class="kpi-card teal"><div class="kpi-lbl">Profit Produs</div><div class="kpi-val">${{fmtNum(pa.prof, cur)}}</div></div>
      <div class="kpi-card amber"><div class="kpi-lbl">Marjă %</div><div class="kpi-val">${{(pa.rev?pa.prof/pa.rev*100:0).toFixed(1)}}%</div></div>
      <div class="kpi-card green"><div class="kpi-lbl">Unități Vândute</div><div class="kpi-val">${{pa.qty.toLocaleString()}}</div></div>
    </div>
    <div class="visual-card">${{svgLineChart(ymPairs, [{{key:"rev", label:"Venit Lunar ("+cur+")", color:"#0f4c81", area:true}}], 210)}}</div>
  `;
  document.getElementById("drill-modal").style.display = "flex";
}}
function closeDrillModal() {{ document.getElementById("drill-modal").style.display = "none"; }}

/* --- Color Saturation (Power BI Choropleth / Heat Ramp: Coral -> Amber -> Teal) --- */
function satColor(ratio) {{
  const t = Math.max(0, Math.min(1, ratio));
  // Low (#ef6c6c coral-rose) -> Mid (#d99b52) -> High (#0d9488 Power BI teal)
  const r = Math.round(239 * (1 - t) + 13 * t);
  const g = Math.round(108 * (1 - t) + 148 * t);
  const b = Math.round(108 * (1 - t) + 136 * t);
  return `rgb(${{r}},${{g}},${{b}})`;
}}

function toggleHier(kind, id) {{
  const set = kind === "geo" ? geoExpanded : prodExpanded;
  if (set.has(id)) set.delete(id); else set.add(id);
  renderPage(computeModel());
}}
function expandAllHier(kind, expand) {{
  const m = computeModel();
  const set = kind === "geo" ? geoExpanded : prodExpanded;
  set.clear();
  if (expand) {{
    if (kind === "geo") {{
      m.rows.forEach(r => {{
        const k1 = r.c.continent;
        const k2 = k1 + "||" + r.c.country;
        const k3 = k2 + "||" + r.c.state;
        set.add(k1); set.add(k2); set.add(k3);
      }});
    }} else {{
      m.prods.forEach(pa => {{
        set.add(pa.p.cat);
        set.add(pa.p.cat + "||" + pa.p.subcat);
      }});
    }}
  }}
  renderPage(m);
}}

/* --- Map Renderer (Leaflet online + SVG Geo Bubble fallback offline, Power BI Color Saturation) --- */
function renderGeoMap(m, hostId) {{
  const isAvg = m.sl.aggMode === "AVERAGE";
  const pts = [];
  m.geoAgg.forEach((v, loc) => {{
    const coords = BI.geo[loc] || BI.geo[v.state];
    const metricVal = isAvg ? (v.rev / Math.max(1, v.lines)) : v.rev;
    if (coords) pts.push({{ loc, lat: coords[0], lon: coords[1], rev: v.rev, val: metricVal, lines: v.lines, state: v.state }});
  }});
  const host = document.getElementById(hostId);
  if (!host) return;
  if (!pts.length) {{ host.innerHTML = "<div class='v-hint'>Nu există coordonate geografice mapate pentru selecție.</div>"; return; }}
  const maxR = Math.max(...pts.map(p=>p.val), 1);
  const minR = Math.min(...pts.map(p=>p.val), 0);
  const spanR = Math.max(maxR - minR, 1e-6);
  const satLegend = `<div style="display:flex;align-items:center;gap:8px;margin-top:7px;font-size:0.74rem;color:#486581;">
    <span>Color Saturation (${{m.sl.aggMode}}): <b>${{fmtNum(minR, m.sl.currency)}}</b></span>
    <div style="flex:1;height:8px;border-radius:4px;background:linear-gradient(90deg, rgb(239,108,108) 0%, rgb(126,128,122) 50%, rgb(13,148,136) 100%);"></div>
    <span><b>${{fmtNum(maxR, m.sl.currency)}}</b></span>
  </div>`;

  if (typeof L !== "undefined") {{
    host.innerHTML = `<div id="bi-leaflet-map"></div>${{satLegend}}`;
    leafletMap = L.map("bi-leaflet-map");
    L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{{z}}/{{y}}/{{x}}", {{
      attribution: "Tiles &copy; Esri", maxZoom: 17
    }}).addTo(leafletMap);
    const bounds = [];
    pts.forEach(p => {{
      bounds.push([p.lat, p.lon]);
      const ratio = (p.val - minR) / spanR;
      const rad = 8 + 18 * Math.sqrt(p.val / maxR);
      const col = satColor(ratio);
      const mk = L.circleMarker([p.lat, p.lon], {{ radius: rad, fillColor: col, color: "#0f2942", weight: 1.5, fillOpacity: 0.84 }}).addTo(leafletMap);
      mk.bindTooltip(`<b>${{esc(p.loc)}}</b><br>${{m.sl.aggMode}} Venit: ${{fmtNum(p.val, m.sl.currency)}}<br>Total SUM: ${{fmtNum(p.rev, m.sl.currency)}} (${{p.lines}} linii)`);
      mk.on("click", () => applyQuickFilter("state", p.state));
    }});
    if (bounds.length === 1) leafletMap.setView(bounds[0], 7);
    else leafletMap.fitBounds(bounds, {{ padding: [30, 30], maxZoom: 8 }});
    return;
  }}
  // Offline pure-SVG coordinate map fallback with Color Saturation
  const lats = pts.map(p=>p.lat), lons = pts.map(p=>p.lon);
  const minLat=Math.min(...lats)-0.8, maxLat=Math.max(...lats)+0.8, minLon=Math.min(...lons)-1.0, maxLon=Math.max(...lons)+1.0;
  const w=540, h=255;
  let circles = "";
  pts.forEach(p => {{
    const x = 35 + (p.lon - minLon) / Math.max(0.1, maxLon - minLon) * (w - 70);
    const y = h - 30 - (p.lat - minLat) / Math.max(0.1, maxLat - minLat) * (h - 60);
    const ratio = (p.val - minR) / spanR;
    const r = 7 + 17 * Math.sqrt(p.val / maxR);
    const col = satColor(ratio);
    circles += `<circle cx="${{x}}" cy="${{y}}" r="${{r}}" fill="${{col}}" fill-opacity="0.82" stroke="#0f2942" stroke-width="1.4"
      onclick="applyQuickFilter('state','${{esc(p.state)}}')" style="cursor:pointer"
      onmousemove="showTip(event,'<b>${{esc(p.loc)}}</b><br>${{m.sl.aggMode}}: ${{fmtNum(p.val,m.sl.currency)}} (${{p.lines}} linii)')" onmouseout="hideTip()"/>
      <text x="${{x}}" y="${{y-r-3}}" text-anchor="middle" font-size="9.5" fill="#102a43">${{esc(p.loc.split(',')[0])}}</text>`;
  }});
  host.innerHTML = `<svg viewBox="0 0 ${{w}} ${{h}}" style="width:100%;background:#eef6fb;border-radius:8px;">${{circles}}</svg>${{satLegend}}`;
}}

/* --- Page Renderers --- */
function renderKPIStrip(m) {{
  const cur = m.sl.currency;
  const isAvg = m.sl.aggMode === "AVERAGE";
  const denom = Math.max(1, m.linesCnt);
  const dispRev = isAvg ? (m.totRev / denom) : m.totRev;
  const dispProf = isAvg ? (m.totProf / denom) : m.totProf;
  const dispTarg = isAvg ? (m.revTarget / denom) : m.revTarget;
  const dispGap = dispRev - dispTarg;
  const deltaSub = isAvg
    ? `SUM Total: ${{fmtNum(m.totRev, cur)}}`
    : (m.yoy !== null ? `YoY: ${{fmtPct(m.yoy)}}` : (m.mom !== null ? `MoM: ${{fmtPct(m.mom)}}` : `YTD: ${{fmtNum(m.ytd, cur)}}`));
  const cards = [
    {{ cls:"", lbl:isAvg?"Avg Revenue / Linie [AVG]":"Total Revenue [SUM]", val:fmtNum(dispRev, cur), sub:deltaSub }},
    {{ cls:"teal", lbl:isAvg?"Avg Profit / Linie [AVG]":"Total Profit [SUM]", val:fmtNum(dispProf, cur), sub:`Marjă: ${{(m.margin*100).toFixed(1)}}%` }},
    {{ cls:"amber", lbl:"Orders & AOV", val:m.ordersCnt.toLocaleString(), sub:`AOV/Cmd: ${{fmtNum(m.aov, cur)}}` }},
    {{ cls:"", lbl:"Active Customers", val:m.custCnt.toLocaleString(), sub:`VIP: ${{m.vipCnt}} | Avg/Cl: ${{fmtNum(m.avgRevCust)}}` }},
    {{ cls:"teal", lbl:"Online Share %", val:(m.onlineShare*100).toFixed(1)+"%", sub:`On-time: ${{(m.onTimePct*100).toFixed(1)}}%` }},
    {{ cls:m.hit?"green":"red", lbl:`Target [${{m.sl.aggMode}}] (+${{Math.round(m.sl.growth*100)}}%)`, val:fmtNum(dispTarg, cur), sub:`Gap: ${{dispGap>=0?"+":""}}${{fmtNum(dispGap)}}` }},
  ];
  document.getElementById("kpi-strip").innerHTML = cards.map(c =>
    `<div class="kpi-card ${{c.cls}}"><div class="kpi-lbl">${{c.lbl}}</div><div class="kpi-val">${{c.val}}</div><div class="kpi-sub">${{c.sub}}</div></div>`
  ).join("");

  const gb = document.getElementById("goal-badge");
  gb.textContent = (m.hit ? "▲ Target atins" : "▼ Sub target") + ` (${{m.sl.currency}} • ${{m.sl.aggMode}})`;
  gb.style.background = m.hit ? "#dcfce7" : "#fee2e2";
  gb.style.color = m.hit ? "#15803d" : "#b91c1c";
}}

function renderPage(m) {{
  const cur = m.sl.currency;
  const cv = document.getElementById("page-canvas");
  const titles = {{
    overview: ["Overview — Performanță Generală", ` Perioada ${{m.sl.year==='(all)'?(BI.minYear+'–'+BI.maxYear):m.sl.year}} • ${{m.linesCnt.toLocaleString()}} linii tranzacții active`],
    time: ["Time & Trends — Inteligență Temporală", "YTD, Same Period Last Year, Rolling 3M și Waterfall Variație Lunară"],
    products: ["Products & Analiză Pareto ABC", "Clasificare ABC (80% / 95%), Price Tiers, Marjă vs. Preț & Drillthrough"],
    customers: ["Customers — Segmente RFM/VIP & Arbore de Descompunere", "Click pe nodurile arborelui pentru analiză ierarhică"],
    stores: ["Stores & Channels — Retail Fizic vs. Online", `Venit / m²: ${{fmtNum(m.revM2, cur)}}/m² • Magazine active: ${{m.activeStores}}`],
    online: ["Online Orders & Logistică Livrare", `Medie livrare: ${{m.avgDeliv.toFixed(1)}} zile • Maxim: ${{m.maxDeliv}} zile`],
    scenarios: ["Scenarios & Multi-Currency (What-If)", "Ajustează sliderele Growth Target % și Preț Δ % din panoul drept"]
  }};
  document.getElementById("page-heading").textContent = titles[currentPage][0];
  document.getElementById("page-subheading").textContent = titles[currentPage][1];

  if (currentPage === "overview") {{
    cv.innerHTML = `
      <div class="grid-3">
        <div class="visual-card"><div class="v-title">Evoluție Venit Lunar &amp; Profit (${{cur}})</div>
          ${{svgLineChart(m.monthly, [
            {{key:"rev", label:"Total Revenue", color:"#0f4c81", area:true}},
            {{key:"prof", label:"Total Profit", color:"#0d9488"}}
          ])}}
        </div>
        <div class="visual-card"><div class="v-title">Venit pe Categorie <span class="v-hint">(click pt. filtru)</span></div>
          ${{svgBarChart(m.byCat, cur, false, "category")}}
        </div>
      </div>
      <div class="grid-3">
        <div class="visual-card"><div class="v-title">Distribuție Geografică Vânzări <span class="v-hint">(click pe bulină = filtru)</span></div>
          <div id="map-host"></div>
        </div>
        <div class="visual-card"><div class="v-title">Structură Venit pe Segmente Clienți</div>
          ${{svgDonut(m.bySeg, cur)}}
        </div>
      </div>`;
    renderGeoMap(m, "map-host");
  }}
  else if (currentPage === "time") {{
    const wf = [];
    for (let i=1; i<m.monthly.length; i++) {{
      const d = m.monthly[i].rev - m.monthly[i-1].rev;
      wf.push([m.monthly[i].ym, d, d>=0 ? "#15803d" : "#b91c1c"]);
    }}
    let pivRows = "";
    const byYrQ = new Map();
    m.rows.forEach(r => {{
      const yr = r.ym.slice(0,4), q = "Q" + (Math.floor((parseInt(r.ym.slice(5,7),10)-1)/3)+1);
      const k = yr + "|" + q; byYrQ.set(k, (byYrQ.get(k)||0) + r.rev);
    }});
    const yrs = Array.from(new Set(m.rows.map(r=>r.ym.slice(0,4)))).sort();
    const maxCell = Math.max(...Array.from(byYrQ.values()), 1);
    yrs.forEach(yr => {{
      let totY = 0, tds = "";
      ["Q1","Q2","Q3","Q4"].forEach(q => {{
        const v = byYrQ.get(yr+"|"+q) || 0; totY += v;
        const alpha = (0.06 + 0.34 * (v / maxCell)).toFixed(2);
        tds += `<td style="background:rgba(13,148,136,${{v?alpha:0}});font-weight:600;">${{v?fmtNum(v,cur):"-"}}</td>`;
      }});
      pivRows += `<tr><td><b>${{yr}}</b></td>${{tds}}<td><b>${{fmtNum(totY,cur)}}</b></td></tr>`;
    }});
    cv.innerHTML = `
      <div class="visual-card full"><div class="v-title">Venit Lunar vs. Rolling 3M Sum &amp; Same Period Last Year (${{cur}})</div>
        ${{svgLineChart(m.monthly, [
          {{key:"rev", label:"Venit Lunar", color:"#0f4c81", area:true}},
          {{key:"r3", label:"Rolling 3M", color:"#d97706", dash:true}},
          {{key:"py", label:"Same Period PY", color:"#64748b", dash:true}}
        ], 235)}}
      </div>
      <div class="grid-2">
        <div class="visual-card"><div class="v-title">Waterfall Variație Lunară Δ Venit (MoM)</div>
          ${{svgBarChart(wf.slice(-10), cur)}}
        </div>
        <div class="visual-card"><div class="v-title">Matrice Pivot An × Trimestru (Heat Formatting)</div>
          <div class="tbl-scroll"><table class="bi-tbl">
            <thead><tr><th>An</th><th>Q1</th><th>Q2</th><th>Q3</th><th>Q4</th><th>Total An</th></tr></thead>
            <tbody>${{pivRows}}</tbody>
          </table></div>
        </div>
      </div>`;
  }}
  else if (currentPage === "products") {{
    // Pareto ABC SVG
    const subTot = m.bySub.reduce((a,b)=>a+b[1],0) || 1;
    let cum = 0;
    const abcItems = m.bySub.slice(0,12).map(([sc, rv]) => {{
      cum += rv; const cp = cum / subTot;
      return {{ sc, rv, cp, cls: cp<=0.80?"A":(cp<=0.95?"B":"C") }};
    }});
    const w=620, h=235, pL=52, pR=44, pT=18, pB=54;
    const maxR = Math.max(...abcItems.map(x=>x.rv), 1);
    const slot = (w-pL-pR)/Math.max(1,abcItems.length);
    let bars="", pts=[];
    abcItems.forEach((it,i) => {{
      const bh = (it.rv/maxR)*(h-pT-pB), x = pL+i*slot+slot*0.16, bw = slot*0.68, y = h-pB-bh;
      const col = it.cls==="A"?"#0f4c81":(it.cls==="B"?"#0d9488":"#d97706");
      bars += `<rect x="${{x}}" y="${{y}}" width="${{bw}}" height="${{bh}}" rx="3" fill="${{col}}"
        onmousemove="showTip(event,'<b>${{esc(it.sc)}}</b> [Clasa ${{it.cls}}]<br>Venit: ${{fmtNum(it.rv,cur)}}<br>Cumulat: ${{(it.cp*100).toFixed(1)}}%')" onmouseout="hideTip()"/>
        <text x="${{x+bw/2}}" y="${{h-pB+13}}" text-anchor="end" transform="rotate(-24 ${{x+bw/2}} ${{h-pB+13}})" font-size="9.5" fill="#334e68">${{esc(it.sc.slice(0,14))}}</text>`;
      pts.push(`${{(x+bw/2).toFixed(1)}},${{(pT+(h-pT-pB)*(1-it.cp)).toFixed(1)}}`);
    }});
    const y80 = pT + (h-pT-pB)*0.20;
    const paretoSvg = `<svg viewBox="0 0 ${{w}} ${{h}}" style="width:100%;height:auto;">
      <line x1="${{pL}}" y1="${{y80}}" x2="${{w-pR}}" y2="${{y80}}" stroke="#15803d" stroke-dasharray="4,3"/>
      <text x="${{w-pR+4}}" y="${{y80+3}}" font-size="9.5" fill="#15803d">80% (A)</text>
      ${{bars}}
      <polyline fill="none" stroke="#b91c1c" stroke-width="2.3" points="${{pts.join(' ')}}"/>
    </svg>`;

    const pTot = m.prods.reduce((a,b)=>a+b.rev,0) || 1;
    const isAvg = m.sl.aggMode === "AVERAGE";
    // OLAP Product Hierarchy: Category -> Subcategory -> Product with [+] / [-] expand/collapse
    const catTree = new Map();
    m.rows.forEach(r => {{
      const cN = catTree.get(r.p.cat) || {{ rev:0, prof:0, qty:0, lines:0, subs:new Map() }};
      cN.rev += r.rev; cN.prof += (r.rev - r.cost); cN.qty += r.s[6]; cN.lines++;
      const sN = cN.subs.get(r.p.subcat) || {{ rev:0, prof:0, qty:0, lines:0, prods:new Map() }};
      sN.rev += r.rev; sN.prof += (r.rev - r.cost); sN.qty += r.s[6]; sN.lines++;
      const pN = sN.prods.get(r.p.key) || {{ p:r.p, rev:0, prof:0, qty:0, lines:0 }};
      pN.rev += r.rev; pN.prof += (r.rev - r.cost); pN.qty += r.s[6]; pN.lines++;
      sN.prods.set(r.p.key, pN);
      cN.subs.set(r.p.subcat, sN);
      catTree.set(r.p.cat, cN);
    }});
    let prodHierRows = "";
    Array.from(catTree.entries()).sort((a,b)=>b[1].rev-a[1].rev).forEach(([catName, cN]) => {{
      const cOpen = prodExpanded.has(catName);
      const cVal = isAvg ? cN.rev/Math.max(1,cN.lines) : cN.rev;
      const cPrf = isAvg ? cN.prof/Math.max(1,cN.lines) : cN.prof;
      prodHierRows += `<tr style="background:#f8fafc;font-weight:700;" onclick="toggleHier('prod','${{esc(catName)}}')">
        <td><span style="display:inline-block;width:18px;text-align:center;border:1px solid #94a3b8;border-radius:3px;margin-right:6px;background:#fff;font-size:0.74rem;">${{cOpen?"−":"+"}}</span>${{esc(catName)}}</td>
        <td>Categorie</td><td>${{cN.qty.toLocaleString()}}</td><td>${{fmtNum(cVal,cur)}}</td>
        <td>${{fmtNum(cPrf,cur)}} (${{(cN.rev?cN.prof/cN.rev*100:0).toFixed(1)}}%)</td><td>${{(cN.rev/pTot*100).toFixed(1)}}%</td></tr>`;
      if (cOpen) {{
        Array.from(cN.subs.entries()).sort((a,b)=>b[1].rev-a[1].rev).forEach(([subName, sN]) => {{
          const sId = catName + "||" + subName;
          const sOpen = prodExpanded.has(sId);
          const sVal = isAvg ? sN.rev/Math.max(1,sN.lines) : sN.rev;
          const sPrf = isAvg ? sN.prof/Math.max(1,sN.lines) : sN.prof;
          prodHierRows += `<tr style="background:#ffffff;font-weight:600;" onclick="toggleHier('prod','${{esc(sId)}}')">
            <td style="padding-left:28px;"><span style="display:inline-block;width:17px;text-align:center;border:1px solid #cbd5e1;border-radius:3px;margin-right:6px;background:#f8fafc;font-size:0.73rem;">${{sOpen?"−":"+"}}</span>${{esc(subName)}}</td>
            <td>Subcategorie</td><td>${{sN.qty.toLocaleString()}}</td><td>${{fmtNum(sVal,cur)}}</td>
            <td>${{fmtNum(sPrf,cur)}} (${{(sN.rev?sN.prof/sN.rev*100:0).toFixed(1)}}%)</td><td>${{(sN.rev/Math.max(1e-6,cN.rev)*100).toFixed(1)}}% din cat.</td></tr>`;
          if (sOpen) {{
            Array.from(sN.prods.values()).sort((a,b)=>b.rev-a.rev).slice(0,25).forEach(pN => {{
              const pVal = isAvg ? pN.rev/Math.max(1,pN.lines) : pN.rev;
              const pPrf = isAvg ? pN.prof/Math.max(1,pN.lines) : pN.prof;
              prodHierRows += `<tr onclick="openDrillModal(${{pN.p.key}})" title="Click pt. Details Drillthrough">
                <td style="padding-left:54px;">🔹 ${{esc(pN.p.name.slice(0,38))}}</td>
                <td>${{esc(pN.p.tier)}}</td><td>${{pN.qty.toLocaleString()}}</td><td>${{fmtNum(pVal,cur)}}</td>
                <td>${{fmtNum(pPrf,cur)}} (${{(pN.rev?pN.prof/pN.rev*100:0).toFixed(1)}}%)</td><td>${{(pN.rev/Math.max(1e-6,sN.rev)*100).toFixed(1)}}% din subcat.</td></tr>`;
            }});
          }}
        }});
      }}
    }});

    let pCum = 0, pRows = "";
    const topPMax = m.prods.length ? m.prods[0].rev : 1;
    m.prods.slice(0, 30).forEach(pa => {{
      pCum += pa.rev; const cp = pCum / pTot;
      const cls = cp<=0.80?"A":(cp<=0.95?"B":"C");
      const bw = Math.round(pa.rev / topPMax * 100);
      pRows += `<tr onclick="openDrillModal(${{pa.p.key}})" title="Click pentru Details Drillthrough">
        <td><b>${{esc(pa.p.name.slice(0,34))}}</b></td>
        <td>${{esc(pa.p.cat)}}</td>
        <td>${{esc(pa.p.tier)}}</td>
        <td>${{pa.qty.toLocaleString()}}</td>
        <td class="bar-cell"><div class="bar-fill" style="width:${{bw}}%"></div><span class="bar-txt">${{fmtNum(pa.rev,cur)}}</span></td>
        <td>${{(pa.rev?pa.prof/pa.rev*100:0).toFixed(1)}}%</td>
        <td><span class="abc-pill abc-${{cls}}">${{cls}} (${{(cp*100).toFixed(0)}}%)</span></td>
      </tr>`;
    }});

    cv.innerHTML = `
      <div class="grid-2">
        <div class="visual-card"><div class="v-title">Pareto ABC pe Subcategorii / Branduri</div>${{paretoSvg}}</div>
        <div class="visual-card"><div class="v-title">Structură Venit pe Price Tiers</div>
          ${{svgDonut(["1-Budget","2-Mid","3-Premium","4-Luxury"].map(t => [
            t, m.prods.filter(x=>x.p.tier===t).reduce((a,b)=>a+b.rev,0)
          ]), cur)}}
        </div>
      </div>
      <div class="visual-card full">
        <div class="v-title">
          <span>Matrice OLAP Ierarhie Produse [+/−]: Categorie → Subcategorie → Produs (${{m.sl.aggMode}})</span>
          <span>
            <button class="reset-btn" onclick="expandAllHier('prod',true)">+ Expand All</button>
            <button class="reset-btn" onclick="expandAllHier('prod',false)">− Collapse All</button>
          </span>
        </div>
        <div class="tbl-scroll"><table class="bi-tbl">
          <thead><tr><th>Ierarhie Produs (Click +/−)</th><th>Nivel / Tier</th><th>Unități</th><th>Venit [${{m.sl.aggMode}}]</th><th>Profit [${{m.sl.aggMode}}] &amp; Marjă</th><th>% Părinte (1→*)</th></tr></thead>
          <tbody>${{prodHierRows}}</tbody>
        </table></div>
      </div>
      <div class="visual-card full"><div class="v-title">Tabel Produse ABC <span class="v-hint">💡 Click pe orice produs pentru fereastra Details Drillthrough</span></div>
        <div class="tbl-scroll"><table class="bi-tbl">
          <thead><tr><th>Produs</th><th>Categorie</th><th>Price Tier</th><th>Unități</th><th>Venit</th><th>Marjă %</th><th>Clasă ABC</th></tr></thead>
          <tbody>${{pRows}}</tbody>
        </table></div>
      </div>`;
  }}
  else if (currentPage === "customers") {{
    const isAvg = m.sl.aggMode === "AVERAGE";
    // OLAP Geographic Hierarchy (Continent -> Country -> State/Region -> City) with direct 1 -> * Fact_Sales link
    const geoTree = new Map();
    m.rows.forEach(r => {{
      const g1 = r.c.continent || "Global";
      const n1 = geoTree.get(g1) || {{ rev:0, prof:0, lines:0, kids:new Map() }};
      n1.rev += r.rev; n1.prof += (r.rev - r.cost); n1.lines++;
      const n2 = n1.kids.get(r.c.country) || {{ rev:0, prof:0, lines:0, kids:new Map() }};
      n2.rev += r.rev; n2.prof += (r.rev - r.cost); n2.lines++;
      const n3 = n2.kids.get(r.c.state) || {{ rev:0, prof:0, lines:0, kids:new Map() }};
      n3.rev += r.rev; n3.prof += (r.rev - r.cost); n3.lines++;
      const n4 = n3.kids.get(r.c.city) || {{ rev:0, prof:0, lines:0 }};
      n4.rev += r.rev; n4.prof += (r.rev - r.cost); n4.lines++;
      n3.kids.set(r.c.city, n4);
      n2.kids.set(r.c.state, n3);
      n1.kids.set(r.c.country, n2);
      geoTree.set(g1, n1);
    }});
    const gTot = Math.max(1e-6, m.totRev);
    let geoHierRows = "";
    Array.from(geoTree.entries()).sort((a,b)=>b[1].rev-a[1].rev).forEach(([cont, n1]) => {{
      const o1 = geoExpanded.has(cont);
      geoHierRows += `<tr style="background:#f1f5f9;font-weight:700;" onclick="toggleHier('geo','${{esc(cont)}}')">
        <td><span style="display:inline-block;width:18px;text-align:center;border:1px solid #94a3b8;border-radius:3px;margin-right:6px;background:#fff;font-size:0.74rem;">${{o1?"−":"+"}}</span>🌍 ${{esc(cont)}}</td>
        <td>1. Continent</td><td>${{n1.lines}}</td><td>${{fmtNum(isAvg?n1.rev/n1.lines:n1.rev, cur)}}</td>
        <td>${{fmtNum(isAvg?n1.prof/n1.lines:n1.prof, cur)}}</td><td>${{(n1.rev/gTot*100).toFixed(1)}}% din Total</td></tr>`;
      if (o1) {{
        Array.from(n1.kids.entries()).sort((a,b)=>b[1].rev-a[1].rev).forEach(([ctry, n2]) => {{
          const id2 = cont + "||" + ctry;
          const o2 = geoExpanded.has(id2);
          geoHierRows += `<tr style="background:#f8fafc;font-weight:600;" onclick="toggleHier('geo','${{esc(id2)}}')">
            <td style="padding-left:24px;"><span style="display:inline-block;width:17px;text-align:center;border:1px solid #cbd5e1;border-radius:3px;margin-right:6px;background:#fff;font-size:0.73rem;">${{o2?"−":"+"}}</span>🏳️ ${{esc(ctry)}}</td>
            <td>2. Țară</td><td>${{n2.lines}}</td><td>${{fmtNum(isAvg?n2.rev/n2.lines:n2.rev, cur)}}</td>
            <td>${{fmtNum(isAvg?n2.prof/n2.lines:n2.prof, cur)}}</td><td>${{(n2.rev/Math.max(1e-6,n1.rev)*100).toFixed(1)}}% din cont.</td></tr>`;
          if (o2) {{
            Array.from(n2.kids.entries()).sort((a,b)=>b[1].rev-a[1].rev).forEach(([st, n3]) => {{
              const id3 = id2 + "||" + st;
              const o3 = geoExpanded.has(id3);
              geoHierRows += `<tr onclick="toggleHier('geo','${{esc(id3)}}')">
                <td style="padding-left:48px;"><span style="display:inline-block;width:16px;text-align:center;border:1px solid #cbd5e1;border-radius:3px;margin-right:6px;background:#f8fafc;font-size:0.72rem;">${{o3?"−":"+"}}</span>📍 <b>${{esc(st)}}</b></td>
                <td>3. Regiune / Stat</td><td>${{n3.lines}}</td><td>${{fmtNum(isAvg?n3.rev/n3.lines:n3.rev, cur)}}</td>
                <td>${{fmtNum(isAvg?n3.prof/n3.lines:n3.prof, cur)}}</td><td>${{(n3.rev/Math.max(1e-6,n2.rev)*100).toFixed(1)}}% din țară</td></tr>`;
              if (o3) {{
                Array.from(n3.kids.entries()).sort((a,b)=>b[1].rev-a[1].rev).slice(0,20).forEach(([cty, n4]) => {{
                  geoHierRows += `<tr style="color:#334e68;" onclick="applyQuickFilter('state','${{esc(st)}}')">
                    <td style="padding-left:72px;">• ${{esc(cty)}}</td>
                    <td>4. Oraș</td><td>${{n4.lines}}</td><td>${{fmtNum(isAvg?n4.rev/n4.lines:n4.rev, cur)}}</td>
                    <td>${{fmtNum(isAvg?n4.prof/n4.lines:n4.prof, cur)}}</td><td>${{(n4.rev/Math.max(1e-6,n3.rev)*100).toFixed(1)}}% din stat</td></tr>`;
                }});
              }}
            }});
          }}
        }});
      }}
    }});

    // Interactive Decomposition Tree: Total -> State -> Segment -> Category
    const stList = m.byState.slice(0, 8);
    const activeSt = decompSel.state || (stList[0] ? stList[0][0] : null);
    const rSt = m.rows.filter(r => !activeSt || r.c.state === activeSt);
    const segMap = new Map(); rSt.forEach(r => segMap.set(r.c.seg, (segMap.get(r.c.seg)||0)+r.rev));
    const segList = Array.from(segMap.entries()).sort((a,b)=>b[1]-a[1]);
    const activeSeg = decompSel.segment || (segList[0] ? segList[0][0] : null);
    const rSeg = rSt.filter(r => !activeSeg || r.c.seg === activeSeg);
    const catM = new Map(); rSeg.forEach(r => catM.set(r.p.cat, (catM.get(r.p.cat)||0)+r.rev));
    const catList = Array.from(catM.entries()).sort((a,b)=>b[1]-a[1]);

    const mkNodes = (arr, maxV, sel, key) => arr.map(([k,v]) => `
      <div class="decomp-node ${{sel===k?'sel':''}}" onclick="decompSel.${{key}}='${{esc(k)}}';renderPage(computeModel())">
        <div style="display:flex;justify-content:space-between;"><b>${{esc(k)}}</b><span>${{fmtNum(v)}}</span></div>
        <div class="decomp-bar"><div style="width:${{Math.round(v/Math.max(1,maxV)*100)}}%"></div></div>
      </div>`).join("");

    let cRows = "";
    m.custs.slice(0, 20).forEach(ca => {{
      cRows += `<tr><td><b>${{esc(ca.c.name)}}</b></td><td>${{esc(ca.c.seg)}}</td><td>${{esc(ca.c.state)}}</td>
        <td>${{esc(ca.c.ageGroup)}} (${{esc(ca.c.gender)}})</td><td>${{ca.lines}}</td><td><b>${{fmtNum(ca.rev,cur)}}</b></td></tr>`;
    }});

    cv.innerHTML = `
      <div class="visual-card full">
        <div class="v-title">
          <span>Ierarhie Geografică OLAP [+/−]: Continent → Țară → Regiune/Stat → Oraș <span class="v-hint" style="color:#15803d;font-weight:700;">✔ Relație directă 1 → * către Fact_Sales (fără repetiție carteziană DimGeography)</span></span>
          <span>
            <button class="reset-btn" onclick="expandAllHier('geo',true)">+ Expand All</button>
            <button class="reset-btn" onclick="expandAllHier('geo',false)">− Collapse All</button>
          </span>
        </div>
        <div class="tbl-scroll"><table class="bi-tbl">
          <thead><tr><th>Ierarhie Geografică (Click +/−)</th><th>Nivel OLAP</th><th>Tranzacții</th><th>Venit [${{m.sl.aggMode}}]</th><th>Profit [${{m.sl.aggMode}}]</th><th>Roll-up Părinte</th></tr></thead>
          <tbody>${{geoHierRows}}</tbody>
        </table></div>
      </div>
      <div class="visual-card full"><div class="v-title">Decomposition Tree — Descompunere Ierarhică Venit (${{cur}})</div>
        <div class="decomp-wrap">
          <div class="decomp-col"><div class="decomp-col-hdr">1. Total Analizat</div>
            <div class="decomp-node sel"><b>Total Revenue</b><div>${{fmtNum(m.totRev,cur)}}</div></div>
          </div>
          <div class="decomp-col"><div class="decomp-col-hdr">2. Regiune / Stat</div>
            ${{mkNodes(stList, stList[0]?.[1]||1, activeSt, "state")}}
          </div>
          <div class="decomp-col"><div class="decomp-col-hdr">3. Segment (${{esc(activeSt||'-')}})</div>
            ${{mkNodes(segList, segList[0]?.[1]||1, activeSeg, "segment")}}
          </div>
          <div class="decomp-col"><div class="decomp-col-hdr">4. Categorie (${{esc(activeSeg||'-')}})</div>
            ${{mkNodes(catList, catList[0]?.[1]||1, null, "category")}}
          </div>
        </div>
      </div>
      <div class="grid-2">
        <div class="visual-card"><div class="v-title">Top Regiuni după Clienți &amp; Venit</div>${{svgBarChart(m.byState, cur, true, "state")}}</div>
        <div class="visual-card"><div class="v-title">Top 20 Clienți (Lifetime &amp; Segment VIP)</div>
          <div class="tbl-scroll"><table class="bi-tbl">
            <thead><tr><th>Client</th><th>Segment</th><th>Regiune</th><th>Profil</th><th>Linii</th><th>Venit</th></tr></thead>
            <tbody>${{cRows}}</tbody>
          </table></div>
        </div>
      </div>`;
  }}
  else if (currentPage === "stores") {{
    const phys = m.stores.filter(s => s.st && s.st.key !== 0);
    let sRows = "";
    m.stores.forEach(sa => {{
      if (!sa.st) return;
      const m2 = sa.st.sqm > 0 ? fmtNum(sa.rev / sa.st.sqm, cur) : "-";
      sRows += `<tr><td><b>${{esc(sa.st.label)}}</b></td><td>${{sa.st.sqm}} m²</td><td>${{sa.st.openYear}}</td>
        <td>${{sa.lines}}</td><td><b>${{fmtNum(sa.rev,cur)}}</b></td><td>${{m2}}</td></tr>`;
    }});
    cv.innerHTML = `
      <div class="grid-2">
        <div class="visual-card"><div class="v-title">Online vs. In-store — Evoluție Lunară (${{cur}})</div>
          ${{svgLineChart(m.monthly, [
            {{key:"instore", label:"In-store Revenue", color:"#0f4c81", area:true}},
            {{key:"online", label:"Online Revenue", color:"#0d9488"}}
          ])}}
        </div>
        <div class="visual-card"><div class="v-title">Top Magazine Fizice după Venit (${{cur}})</div>
          ${{svgBarChart(phys.map(s=>[s.st.state, s.rev]), cur, true, "state")}}
        </div>
      </div>
      <div class="visual-card full"><div class="v-title">Performanță Magazine &amp; Canale (Revenue per m²)</div>
        <div class="tbl-scroll"><table class="bi-tbl">
          <thead><tr><th>Magazin / Canal</th><th>Suprafață</th><th>An Deschidere</th><th>Linii</th><th>Venit</th><th>Venit / m²</th></tr></thead>
          <tbody>${{sRows}}</tbody>
        </table></div>
      </div>`;
  }}
  else if (currentPage === "online") {{
    const pct = Math.min(100, Math.max(0, m.onTimePct * 100));
    const ang = Math.PI * (1 - pct / 100);
    const gx = 120 + 82 * Math.cos(ang), gy = 115 - 82 * Math.sin(ang);
    const gaugeSvg = `<svg viewBox="0 0 240 140" style="width:260px;margin:0 auto;display:block;">
      <path d="M 38 115 A 82 82 0 0 1 202 115" fill="none" stroke="#e2e8f0" stroke-width="18" stroke-linecap="round"/>
      <path d="M 38 115 A 82 82 0 0 1 ${{gx.toFixed(1)}} ${{gy.toFixed(1)}}" fill="none" stroke="${{pct>=75?'#15803d':'#d97706'}}" stroke-width="18" stroke-linecap="round"/>
      <text x="120" y="102" text-anchor="middle" font-size="24" font-weight="800" fill="#0f2942">${{pct.toFixed(1)}}%</text>
      <text x="120" y="122" text-anchor="middle" font-size="10.5" fill="#627d98">Livrări la timp (&le; 7 zile)</text>
    </svg>`;
    cv.innerHTML = `
      <div class="grid-2">
        <div class="visual-card"><div class="v-title">Gauge KPI: On-Time Delivery %</div>${{gaugeSvg}}</div>
        <div class="visual-card"><div class="v-title">Comenzi pe Intervale de Livrare (Delivery Bucket)</div>
          ${{svgBarChart(Array.from(m.buckets.entries()), "linii")}}
        </div>
      </div>
      <div class="visual-card full"><div class="v-title">Venit după Order Date vs. Delivery Date (USERELATIONSHIP)</div>
        ${{svgLineChart(m.monthly, [
          {{key:"rev", label:"După Order Date", color:"#0f4c81", area:true}},
          {{key:"deliv", label:"După Delivery Date", color:"#6d28d9", dash:true}}
        ])}}
      </div>`;
  }}
  else {{
    const revInBase = m.totRev / (BI.fxPerUsd[cur] / BI.fxPerUsd[BI.baseCurrency]);
    const fxPairs = BI.currencies.map(c => [c, revInBase * (BI.fxPerUsd[c] / BI.fxPerUsd[BI.baseCurrency])]);
    const baseT = m.revTarget / (1 + m.sl.growth);
    const scenPairs = [0,10,20,30,40].map(g => [`Target +${{g}}%`, baseT*(1+g/100), m.totRev >= baseT*(1+g/100) ? "#15803d" : "#b91c1c"]);
    cv.innerHTML = `
      <div class="grid-2">
        <div class="visual-card"><div class="v-title">Simulare Praguri Growth Target vs. Venit Realizat (${{cur}})</div>
          ${{svgBarChart([["Realizat", m.totRev, "#0f4c81"], ...scenPairs], cur)}}
        </div>
        <div class="visual-card"><div class="v-title">Conversie Multi-Currency a Venitului Selectat</div>
          ${{svgBarChart(fxPairs, "")}}
        </div>
      </div>`;
  }}
}}

function switchPage(p) {{
  currentPage = p;
  document.querySelectorAll(".nav-btn").forEach(b => b.classList.toggle("active", b.dataset.page === p));
  onSlicerChange();
}}

function onSlicerChange() {{
  const m = computeModel();
  const sl = m.sl;
  const act = [];
  if (sl.year!=="(all)") act.push("An: "+sl.year);
  if (sl.quarter!=="(all)") act.push("Trim: "+sl.quarter);
  if (sl.category!=="(all)") act.push("Cat: "+sl.category);
  if (sl.state!=="(all)") act.push("Regiune: "+sl.state);
  if (sl.segment!=="(all)") act.push("Seg: "+sl.segment);
  if (sl.channel!=="(all)") act.push("Canal: "+sl.channel);
  act.push("Monedă: "+sl.currency);
  act.push("Agregare KPI: "+sl.aggMode);
  document.getElementById("active-filters").innerHTML = "<b>Context activ:</b><br>" + act.join(" • ");
  renderKPIStrip(m);
  renderPage(m);
}}

initControls();
onSlicerChange();
</script>
</body>
</html>"""

    os.makedirs(os.path.dirname(os.path.abspath(html_path)), exist_ok=True)
    with open(html_path, "w", encoding="utf-8") as fh:
        fh.write(html_doc)

    url = serve_and_open_html(html_path) if open_in_browser else ""
    return {
        "html_path": html_path,
        "url": url,
        "rows": len(star["fact_sales"]),
        "products": len(star["dim_products"]),
        "customers": len(star["dim_customers"]),
    }


# ---------------------------------------------------------------------------
# 7. Generator Power BI Template (.pbit) + CSV-uri Star Schema & Documentație DAX
# ---------------------------------------------------------------------------

def _make_branded_logo_png(title_text: str, width: int = 881, height: int = 250) -> bytes:
    """Generează un banner PNG 881x250 pentru colțul stânga-sus din Power BI Desktop.
    Folosește Pillow dacă este instalat; altfel generează un PNG valid cu gradient navy-teal pur Python (zlib/struct).
    """
    try:
        from PIL import Image, ImageDraw, ImageFont
        img = Image.new("RGBA", (width, height), (15, 41, 66, 255))
        drw = ImageDraw.Draw(img)
        for x in range(width):
            r = int(15 + (13 - 15) * (x / width))
            g = int(41 + (148 - 41) * (x / width))
            b = int(66 + (136 - 66) * (x / width))
            drw.line([(x, 0), (x, height)], fill=(r, g, b, 255))
        drw.rectangle([16, 16, width - 16, height - 16], outline=(255, 255, 255, 95), width=3)
        font_big = ImageFont.load_default()
        drw.text((44, 58), "PROIECT SAD  |  BI DASHBOARD", fill=(94, 234, 212, 255), font=font_big)
        drw.text((44, 118), title_text[:44], fill=(255, 255, 255, 255), font=font_big)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return buf.getvalue()
    except Exception:
        # Pure-Python valid RGBA PNG generator (zero external dependencies)
        raw_rows = bytearray()
        for y in range(height):
            raw_rows.append(0)  # Filter type 0
            border_y = y in (12, 13, height - 13, height - 14)
            accent_bar = 22 <= y <= height - 22
            for x in range(width):
                if accent_bar and 24 <= x <= 38:
                    raw_rows.extend((94, 234, 212, 255))
                elif border_y and 12 <= x <= width - 12:
                    raw_rows.extend((94, 234, 212, 210))
                else:
                    t = x / max(1, width - 1)
                    r = int(15 * (1 - t) + 15 * t)
                    g = int(41 * (1 - t) + 118 * t)
                    b = int(66 * (1 - t) + 128 * t)
                    raw_rows.extend((r, g, b, 255))

        def png_chunk(tag: bytes, payload: bytes) -> bytes:
            crc = zlib.crc32(tag + payload) & 0xFFFFFFFF
            return struct.pack(">I", len(payload)) + tag + payload + struct.pack(">I", crc)

        ihdr = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
        idat = zlib.compress(bytes(raw_rows), 6)
        return b"\x89PNG\r\n\x1a\n" + png_chunk(b"IHDR", ihdr) + png_chunk(b"IDAT", idat) + png_chunk(b"IEND", b"")


def _csv_bytes_and_m_binary(rows: list[dict], fieldnames: list[str]) -> tuple[bytes, str]:
    """Serializă un tabel Star Schema în CSV UTF-8 și construiește expresia Power Query M
    Binary.Decompress(Binary.FromText(Text.Combine({...}), BinaryEncoding.Base64), Compression.Deflate)
    cu chunking la 16.000 caractere ca să funcționeze instantaneu în Power BI Desktop fără erori de cale!
    """
    sio = io.StringIO(newline="")
    writer = csv.DictWriter(sio, fieldnames=fieldnames, extrasaction="ignore", lineterminator="\r\n")
    writer.writeheader()
    for r in rows:
        writer.writerow({k: r.get(k, "") for k in fieldnames})
    csv_bytes = sio.getvalue().encode("utf-8")

    comp = zlib.compressobj(level=9, wbits=-15)  # Raw Deflate cerut de Power Query Compression.Deflate
    deflated = comp.compress(csv_bytes) + comp.flush()
    b64 = base64.b64encode(deflated).decode("ascii")
    chunks = [b64[i:i + 16000] for i in range(0, len(b64), 16000)] or [""]
    if len(chunks) == 1:
        b64_expr = f'"{chunks[0]}"'
    else:
        joined = ",\n      ".join(f'"{c}"' for c in chunks)
        b64_expr = f"Text.Combine({{\n      {joined}\n    }})"
    return csv_bytes, b64_expr


def _build_m_csv_partition(file_name: str, b64_expr: str, col_Count: int, type_pairs_m: str) -> list[str]:
    """Generează interogarea Power Query M rezistentă la null/cale lipsă:
    - Încarcă implicit direct tabelul Star Schema comprimat în șablon (zero pierderi de date!);
    - Dacă DataFolder este completat manual cu un folder valid, citește CSV-ul extern și revine automat
      la datele încorporate dacă fișierul lipsește (try Binary.Buffer ... otherwise).
    """
    expr = (
        "let\n"
        f"  EmbeddedBin = Binary.Decompress(Binary.FromText({b64_expr}, BinaryEncoding.Base64), Compression.Deflate),\n"
        '  FolderRaw = if DataFolder = null then "" else Text.Trim(Text.From(DataFolder)),\n'
        '  CleanFolder = Text.TrimEnd(Text.Trim(FolderRaw, Character.FromNumber(34)), {"\\", "/"}),\n'
        f'  SursăBin = if CleanFolder <> "" then (try Binary.Buffer(File.Contents(CleanFolder & "\\{file_name}")) otherwise EmbeddedBin) else EmbeddedBin,\n'
        f'  Sursă = Csv.Document(SursăBin, [Delimiter = ",", Columns = {col_Count}, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),\n'
        '  #"Anteturi promovate" = Table.PromoteHeaders(Sursă, [PromoteAllScalars = true]),\n'
        f'  #"Tipuri setate" = Table.TransformColumnTypes(#"Anteturi promovate", {{{type_pairs_m}}}, "en-US")\n'
        "in\n"
        '  #"Tipuri setate"'
    )
    return expr.splitlines()


def export_powerbi_pbit(
    star: dict,
    pbit_path: str,
    title: str | None = None,
    base_template_path: str | None = None,
    export_star_csvs: bool = True,
) -> dict:
    """Generează un șablon nativ Power BI Desktop (.pbit) cu 9 pagini interactive,
    40 de măsuri DAX calibrate pe setul de date curent și folderul opțional cu CSV-urile Star Schema.
    """
    if base_template_path is None:
        here = os.path.dirname(os.path.abspath(__file__))
        base_template_path = os.path.join(here, "assets", "base_template.pbit")
    if not os.path.isfile(base_template_path):
        raise FileNotFoundError(
            f"Șablonul de bază Power BI nu a fost găsit la: {base_template_path}"
        )

    report_title = title or f"{star['dataset_name']} — BI Dashboard"
    abs_pbit = os.path.abspath(pbit_path)
    out_dir = os.path.dirname(abs_pbit)
    stem = os.path.splitext(os.path.basename(abs_pbit))[0]
    os.makedirs(out_dir, exist_ok=True)

    # 1. Pregătim cele 5 tabele CSV ale modelului Star Schema
    cust_cols = ["CustomerKey", "Gender", "Name", "City", "State Code", "State", "Zip Code", "Country", "Continent", "Birthday"]
    sales_cols = ["Order Number", "Line Item", "Order Date", "Delivery Date", "CustomerKey", "StoreKey", "ProductKey", "Quantity", "Currency Code", "Revenue USD", "Cost USD"]
    prod_cols = ["ProductKey", "Product Name", "Brand", "Color", "Unit Cost USD", "Unit Price USD", "SubcategoryKey", "Subcategory", "CategoryKey", "Category"]
    store_cols = ["StoreKey", "Country", "State", "Square Meters", "Open Date"]
    fx_cols = ["Date", "Currency", "Exchange"]

    cust_bytes, cust_b64 = _csv_bytes_and_m_binary(star["dim_customers"], cust_cols)
    sales_bytes, sales_b64 = _csv_bytes_and_m_binary(star["fact_sales"], sales_cols)
    prod_bytes, prod_b64 = _csv_bytes_and_m_binary(star["dim_products"], prod_cols)
    store_bytes, store_b64 = _csv_bytes_and_m_binary(star["dim_stores"], store_cols)
    fx_bytes, fx_b64 = _csv_bytes_and_m_binary(star["exchange_rates"], fx_cols)

    star_folder = os.path.join(out_dir, f"{stem}_star_schema")
    if export_star_csvs:
        os.makedirs(star_folder, exist_ok=True)
        for fn, bts in (
            ("Customers.csv", cust_bytes),
            ("Sales.csv", sales_bytes),
            ("Products.csv", prod_bytes),
            ("Stores.csv", store_bytes),
            ("Exchange_Rates.csv", fx_bytes),
        ):
            with open(os.path.join(star_folder, fn), "wb") as fh:
                fh.write(bts)

    # 2. Încărcăm și adaptăm DataModelSchema (TOM 1606)
    with zipfile.ZipFile(base_template_path, "r") as zin:
        dms_raw = zin.read("DataModelSchema").decode("utf-16-le").lstrip("\ufeff")
        dms = json.loads(dms_raw)

        model = dms["model"]
        # Înlocuim interogarea veche de eroare cu DataFolder neparametrizat (deschidere instantanee fără prompt!)
        model["expressions"] = [{
            "name": "DataFolder",
            "kind": "m",
            "expression": [
                '"" meta [IsParameterQuery=false, Type="Text", IsParameterQueryRequired=false]'
            ],
            "lineageTag": "771d7cd9-3c9a-41b5-9e4a-e98ec6d06ea4",
            "annotations": [{"name": "PBI_ResultType", "value": "Text"}],
        }]
        model["queryGroups"] = []
        query_order_val = json.dumps([
            "DataFolder", "Dim_Customers", "Fact_Sales", "Dim_Products",
            "Dim_Stores", "Exchange_Rates", "_Measures",
        ])
        ann_found = False
        for ann in model.get("annotations", []):
            if ann.get("name") == "PBI_QueryOrder":
                ann["value"] = query_order_val
                ann_found = True
        if not ann_found:
            model.setdefault("annotations", []).append({"name": "PBI_QueryOrder", "value": query_order_val})

        p_t1, p_t2, p_t3 = star["thresholds"]["price"]
        c_reg, c_loy, c_vip = star["thresholds"]["customer_rev"]
        ref_d = date.fromisoformat(star["ref_date"])
        base_cur = star["base_currency"]
        cur_fmt_map = {
            "RON": '#,0.00 "RON";-#,0.00 "RON";#,0.00 "RON"',
            "EUR": '€#,0.00;-€#,0.00;€#,0.00',
            "GBP": '£#,0.00;-£#,0.00;£#,0.00',
            "USD": '\\$#,0.00;(\\$#,0.00);\\$#,0.00',
        }
        cur_fmt = cur_fmt_map.get(base_cur, "#,0.00")

        for tbl in model["tables"]:
            tname = tbl["name"]
            if tname == "Dim_Customers":
                tbl["partitions"][0]["source"]["expression"] = _build_m_csv_partition(
                    "Customers.csv", cust_b64, 10,
                    '{"CustomerKey", Int64.Type}, {"Gender", type text}, {"Name", type text}, '
                    '{"City", type text}, {"State Code", type text}, {"State", type text}, '
                    '{"Zip Code", Int64.Type}, {"Country", type text}, {"Continent", type text}, {"Birthday", type date}'
                )
                for col in tbl["columns"]:
                    if col["name"] == "Continent":
                        col["dataCategory"] = "Continent"
                    elif col["name"] == "Age":
                        col["expression"] = f"INT(YEARFRAC(Dim_Customers[Birthday], DATE({ref_d.year}, {ref_d.month}, {ref_d.day})))"
                    elif col["name"] == "Customer Segment":
                        col["expression"] = [
                            "",
                            "VAR r = Dim_Customers[Lifetime Revenue]",
                            "RETURN SWITCH(",
                            "    TRUE(),",
                            f"    r >= {c_vip}, \"1-VIP\",",
                            f"    r >= {c_loy}, \"2-Loyal\",",
                            f"    r >= {c_reg}, \"3-Regular\",",
                            "    r > 0, \"4-Occasional\",",
                            "    \"5-No purchase\"",
                            ")",
                        ]

            elif tname == "Fact_Sales":
                tbl["partitions"][0]["source"]["expression"] = _build_m_csv_partition(
                    "Sales.csv", sales_b64, 11,
                    '{"Order Number", Int64.Type}, {"Line Item", Int64.Type}, {"Order Date", type date}, '
                    '{"Delivery Date", type date}, {"CustomerKey", Int64.Type}, {"StoreKey", Int64.Type}, '
                    '{"ProductKey", Int64.Type}, {"Quantity", Int64.Type}, {"Currency Code", type text}, '
                    '{"Revenue USD", type number}, {"Cost USD", type number}'
                )
                # Păstrăm exact lineageTag-urile pe Revenue USD și Cost USD, dar le legăm direct la coloanele exacte din Sales.csv
                for col in tbl["columns"]:
                    if col["name"] in ("Revenue USD", "Cost USD"):
                        col.pop("type", None)
                        col.pop("expression", None)
                        col.pop("isDataTypeInferred", None)
                        col["sourceColumn"] = col["name"]

            elif tname == "Dim_Products":
                tbl["partitions"][0]["source"]["expression"] = _build_m_csv_partition(
                    "Products.csv", prod_b64, 10,
                    '{"ProductKey", Int64.Type}, {"Product Name", type text}, {"Brand", type text}, '
                    '{"Color", type text}, {"Unit Cost USD", type number}, {"Unit Price USD", type number}, '
                    '{"SubcategoryKey", type text}, {"Subcategory", type text}, {"CategoryKey", type text}, {"Category", type text}'
                )
                for col in tbl["columns"]:
                    if col["name"] == "Price Tier":
                        col["expression"] = [
                            "SWITCH(",
                            "    TRUE(),",
                            f"    Dim_Products[Unit Price USD] < {p_t1}, \"1-Budget\",",
                            f"    Dim_Products[Unit Price USD] < {p_t2}, \"2-Mid\",",
                            f"    Dim_Products[Unit Price USD] < {p_t3}, \"3-Premium\",",
                            "    \"4-Luxury\"",
                            ")",
                        ]

            elif tname == "Dim_Stores":
                tbl["partitions"][0]["source"]["expression"] = _build_m_csv_partition(
                    "Stores.csv", store_b64, 5,
                    '{"StoreKey", Int64.Type}, {"Country", type text}, {"State", type text}, '
                    '{"Square Meters", Int64.Type}, {"Open Date", type date}'
                )
                for col in tbl["columns"]:
                    if col["name"] == "State":
                        col["dataCategory"] = "StateOrProvince"

            elif tname == "Exchange_Rates":
                tbl["partitions"][0]["source"]["expression"] = _build_m_csv_partition(
                    "Exchange_Rates.csv", fx_b64, 3,
                    '{"Date", type date}, {"Currency", type text}, {"Exchange", type number}'
                )

            elif tname == "Dim_Date":
                tbl["partitions"][0]["source"]["expression"] = [
                    "",
                    "VAR MinOrder = MIN(Fact_Sales[Order Date])",
                    "VAR MaxOrder = MAX(Fact_Sales[Order Date])",
                    "VAR MaxDeliv = MAX(Fact_Sales[Delivery Date])",
                    "VAR EffectiveMax = IF(ISBLANK(MaxDeliv), MaxOrder, IF(MaxDeliv > MaxOrder, MaxDeliv, MaxOrder))",
                    "VAR MinD = DATE(YEAR(MinOrder), 1, 1)",
                    "VAR MaxD = DATE(YEAR(EffectiveMax), 12, 31)",
                    "RETURN",
                    "ADDCOLUMNS(",
                    "    CALENDAR(MinD, MaxD),",
                    '    "Year", YEAR([Date]),',
                    '    "Quarter", "Q" & QUARTER([Date]),',
                    '    "Month No", MONTH([Date]),',
                    '    "Month", FORMAT([Date], "mmm"),',
                    '    "Year-Month", FORMAT([Date], "yyyy-MM"),',
                    '    "Weekday No", WEEKDAY([Date], 2),',
                    '    "Weekday", FORMAT([Date], "ddd")',
                    ")",
                ]
                for col in tbl["columns"]:
                    if col["name"] == "Date":
                        col.pop("sortByColumn", None)
                        col["formatString"] = "Short Date"

            elif tname == "Currency Selector":
                cur_tuples = ", ".join(f'{{"{c}"}}' for c in star["currencies"])
                tbl["partitions"][0]["source"]["expression"] = f'DATATABLE("Currency", STRING, {{{cur_tuples}}})'

            elif tname == "Growth Target":
                for ms in tbl.get("measures", []):
                    if ms["name"] == "Valoarea Growth Target":
                        ms["expression"] = "SELECTEDVALUE('Growth Target'[Growth Target], 0.10)"

            elif tname == "_Measures":
                yr_span = (
                    str(star["min_year"])
                    if star["min_year"] == star["max_year"]
                    else f"{star['min_year']}–{star['max_year']}"
                )
                cur_measures = {
                    "Total Revenue", "Total Cost", "Total Profit", "Avg Order Value",
                    "Avg Revenue per Customer", "Largest Order", "Smallest Order",
                    "Revenue YTD", "Revenue PY", "Revenue Delta vs PY", "Revenue Prev Month",
                    "Revenue Rolling 3M", "Revenue by Delivery Date", "Online Revenue",
                    "In-store Revenue", "Revenue per m2", "Revenue Target", "Target Gap",
                }
                pct_measures = {
                    "Profit Margin %", "Revenue YoY %", "Revenue MoM %",
                    "Online Share %", "On-time Delivery %", "Cumulative Revenue %",
                }
                int_measures = {
                    "Units", "Orders", "Order Lines", "Active Customers",
                    "Customers in Selection", "VIP Customers", "Active Stores", "Max Delivery Days",
                }
                dec_measures = {"Avg Units per Order", "Avg Delivery Days", "Revenue (Selected Currency)"}

                for ms in tbl.get("measures", []):
                    mname = ms["name"]
                    if mname in cur_measures:
                        ms["formatString"] = cur_fmt
                    elif mname in pct_measures:
                        ms["formatString"] = "0.00%;-0.00%;0.00%"
                    elif mname in int_measures:
                        ms["formatString"] = "#,0"
                    elif mname in dec_measures:
                        ms["formatString"] = "#,0.00"
                    else:
                        ms.pop("formatString", None)

                    if mname == "Selected Currency":
                        ms["expression"] = f'SELECTEDVALUE(\'Currency Selector\'[Currency], "{base_cur}")'
                    elif mname == "Revenue (Selected Currency)":
                        ms["expression"] = [
                            "VAR cur = [Selected Currency]",
                            "RETURN SUMX(",
                            "    Fact_Sales,",
                            "    Fact_Sales[Revenue USD] * COALESCE(",
                            "        LOOKUPVALUE(",
                            "            Exchange_Rates[Exchange],",
                            "            Exchange_Rates[Date], Fact_Sales[Order Date],",
                            "            Exchange_Rates[Currency], cur",
                            "        ),",
                            "        1",
                            "    )",
                            ")",
                        ]
                    elif mname == "Revenue Target":
                        # Fallback COALESCE ca KPI-ul de Target să funcționeze atât pe seturi multi-an (Superstore) cât și pe 1 an (Vânzări Vinuri)
                        ms["expression"] = [
                            "VAR py = [Revenue PY]",
                            "VAR pm = [Revenue Prev Month]",
                            "VAR base = COALESCE(py, pm, [Total Revenue] * 0.92)",
                            "RETURN base * (1 + [Valoarea Growth Target])",
                        ]
                    elif mname == "Overview Title":
                        ms["expression"] = [
                            f'"{star["dataset_name"]} • Performanță " & IF(',
                            "    ISFILTERED(Dim_Date[Year]),",
                            '    SELECTEDVALUE(Dim_Date[Year], "ani selectați"),',
                            f'    "{yr_span}"',
                            ")",
                        ]

                existing_mnames = {ms["name"] for ms in tbl.get("measures", [])}
                extra_lab6_measures = [
                    {
                        "name": "Avg Revenue per Line",
                        "expression": "AVERAGE(Fact_Sales[Revenue USD])",
                        "formatString": cur_fmt,
                        "lineageTag": "8d6e1001-6a2b-4c3d-9e1f-111111110001",
                    },
                    {
                        "name": "Avg Cost per Line",
                        "expression": "AVERAGE(Fact_Sales[Cost USD])",
                        "formatString": cur_fmt,
                        "lineageTag": "8d6e1001-6a2b-4c3d-9e1f-111111110002",
                    },
                    {
                        "name": "Avg Profit per Line",
                        "expression": "[Avg Revenue per Line] - [Avg Cost per Line]",
                        "formatString": cur_fmt,
                        "lineageTag": "8d6e1001-6a2b-4c3d-9e1f-111111110003",
                    },
                    {
                        "name": "Avg Revenue Target (AVG)",
                        "expression": [
                            "VAR base = [Avg Revenue per Line] * 0.92",
                            "RETURN base * (1 + [Valoarea Growth Target])",
                        ],
                        "formatString": cur_fmt,
                        "lineageTag": "8d6e1001-6a2b-4c3d-9e1f-111111110004",
                    },
                    {
                        "name": "KPI Status (AVG)",
                        "expression": 'IF([Avg Revenue per Line] >= [Avg Revenue Target (AVG)], "▲ Target atins (AVG)", "▼ Sub target (AVG)")',
                        "lineageTag": "8d6e1001-6a2b-4c3d-9e1f-111111110005",
                    },
                    {
                        "name": "Profit Verification Diff",
                        "expression": "[Total Profit] - SUM(Fact_Sales[Profit USD])",
                        "formatString": cur_fmt,
                        "lineageTag": "8d6e1001-6a2b-4c3d-9e1f-111111110006",
                    },
                ]
                for xm in extra_lab6_measures:
                    if xm["name"] not in existing_mnames:
                        tbl.setdefault("measures", []).append(xm)

        new_dms_bytes = json.dumps(dms, indent=2, ensure_ascii=False).replace("\n", "\r\n").encode("utf-16-le")
        logo_bytes = _make_branded_logo_png(report_title)
        safe_top_prod = star["top_product_name"].replace("'", "''")
        distinct_countries = {c["Country"] for c in star["dim_customers"] if c.get("Country")}

        # 3. Scriem arhiva .pbit respectând exact codificările OPC / PBIR v2.0 (fără SecurityBindings invalidat)
        with zipfile.ZipFile(abs_pbit, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                fn = item.filename
                if fn == "SecurityBindings":
                    continue
                raw = zin.read(fn)
                if fn == "[Content_Types].xml":
                    ct_txt = raw.decode("utf-8-sig")
                    ct_txt = ct_txt.replace('<Override PartName="/SecurityBindings" ContentType="" />', "")
                    raw = ct_txt.encode("utf-8-sig")
                elif fn == "DataModelSchema":
                    raw = new_dms_bytes
                elif fn.endswith("Global-Logo6409814743368585.png"):
                    raw = logo_bytes
                elif fn == "Report/definition/pages/pages.json":
                    pg_meta = json.loads(raw.decode("utf-8-sig"))
                    pg_meta["activePageName"] = "f189e985c57e563bf091"
                    raw = json.dumps(pg_meta, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
                elif fn == "Report/definition/pages/f189e985c57e563bf091/visuals/c672fb26a7e436f76290/visual.json":
                    vdata = json.loads(raw.decode("utf-8-sig"))
                    vis = vdata.get("visual", {})
                    qs = vis.setdefault("query", {}).setdefault("queryState", {})
                    cat_props = (
                        [("State", True), ("City", False)]
                        if len(distinct_countries) <= 1
                        else [("Country", True), ("State", False), ("City", False)]
                    )
                    qs["Category"] = {
                        "projections": [
                            {
                                "field": {"Column": {"Expression": {"SourceRef": {"Entity": "Dim_Customers"}}, "Property": prop}},
                                "queryRef": f"Dim_Customers.{prop}",
                                "nativeQueryRef": prop,
                                "active": is_act,
                            }
                            for prop, is_act in cat_props
                        ]
                    }
                    qs["Size"] = {
                        "projections": [
                            {
                                "field": {"Measure": {"Expression": {"SourceRef": {"Entity": "_Measures"}}, "Property": "Total Revenue"}},
                                "queryRef": "_Measures.Total Revenue",
                                "nativeQueryRef": "Total Revenue",
                            }
                        ]
                    }
                    for ms_entry in vis.get("objects", {}).get("mapStyles", []):
                        props = ms_entry.get("properties", {})
                        if "showLabels" in props:
                            props["showLabels"] = {"expr": {"Literal": {"Value": "true"}}}
                    for t_entry in vis.get("visualContainerObjects", {}).get("title", []):
                        txt_prop = t_entry.get("properties", {}).get("text", {}).get("expr", {}).get("Literal")
                        if isinstance(txt_prop, dict) and txt_prop.get("Value") == "'Global Revenue Distribution'":
                            txt_prop["Value"] = "'Geographic Revenue Distribution'"
                    raw = json.dumps(vdata, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
                elif fn.endswith("cf8d16e925723daaa131/page.json"):
                    # Actualizăm produsul implicit de pe pagina Drillthrough 'Details products'
                    pg_txt = raw.decode("utf-8")
                    pg_txt = pg_txt.replace("WWI Desktop PC2.33 X2330 Silver", safe_top_prod)
                    raw = pg_txt.encode("utf-8")
                zout.writestr(fn, raw)

    # 4. Scriem și un ghid Markdown cu schema stea + formulele DAX în folderul companion
    doc_path = ""
    if export_star_csvs:
        doc_path = os.path.join(star_folder, "README_PowerBI_StarSchema_DAX.md")
        kpis = compute_bi_measures(star)["kpis"]
        with open(doc_path, "w", encoding="utf-8") as fh:
            fh.write(f"""# {report_title} — Model Star Schema & Măsuri DAX

## 1. Deschidere în Power BI Desktop (Ready to Show — 0 erori de cale)
1. Dublu-click pe **`{os.path.basename(abs_pbit)}`**.
2. Datele Star Schema sunt încorporate comprimat direct în șablon (`DataFolder` nu mai solicită dialog de parametru): Power BI Desktop încarcă automat toate tabelele, relațiile, ierarhiile și cele 46 de măsuri DAX (inclusiv fallback automat dacă un folder extern nu există).
3. După deschidere în Power BI Desktop, puteți apăsa **`File -> Save As (.pbix)`** dacă doriți salvarea unui snapshot `.pbix` cu cache VertiPaq integrat.
4. *Opțional*: în `Home -> Transform data -> DataFolder` puteți indica manual calea unui folder cu CSV-uri externe (`./{os.path.basename(star_folder)}`).

## 2. Arhitectura Star Schema generată
- **`Fact_Sales` (`Sales.csv`)**: {len(star['fact_sales']):,} linii tranzacții (`Order Number`, `Order Date`, `Delivery Date`, `CustomerKey`, `StoreKey`, `ProductKey`, `Quantity`, `Revenue USD`, `Cost USD`, plus coloanele DAX `Profit USD`, `Channel`, `Delivery Days`, `Delivery Bucket`).
- **`Dim_Customers` (`Customers.csv`)**: {len(star['dim_customers']):,} clienți + coloane DAX `Age`, `Age Group`, `Lifetime Revenue`, `Customer Segment` (`1-VIP` &ge; {c_vip:,.2f}).
- **`Dim_Products` (`Products.csv`)**: {len(star['dim_products']):,} produse + coloane DAX `Price Tier` (`{p_t1}` / `{p_t2}` / `{p_t3}`), `Unit Margin %`, `Units Sold`.
- **`Dim_Stores` (`Stores.csv`)**: {len(star['dim_stores']):,} locații (`StoreKey = 0` Online + magazine regionale cu `Square Meters`).
- **`Dim_Date`**: Tabel calendaristic DAX (`CALENDAR`) pe ani calendaristici compleți (`1 Ian – 31 Dec`, acoperind atât `Order Date`, cât și `Delivery Date`) + 2 relații către `Fact_Sales` (`Order Date` activă, `Delivery Date` activată prin `USERELATIONSHIP`).
- **`Exchange_Rates` (`Exchange_Rates.csv`)** + **`Currency Selector`** (`{', '.join(star['currencies'])}`) + **`Growth Target`** (`GENERATESERIES(0, 0.5, 0.01)`).

## 3. Valori KPI de control (pentru verificare la prezentare)
- **Total Revenue ({base_cur}) [SUM]**: `{kpis['total_revenue']:,.2f} {base_cur}` | **[AVERAGE / Linie]**: `{kpis['avg_line_revenue']:,.2f} {base_cur}`
- **Total Profit ({base_cur}) [SUM]**: `{kpis['total_profit']:,.2f} {base_cur}` (`{kpis['profit_margin_pct']*100:.1f}%`) | **[AVERAGE / Linie]**: `{kpis['avg_line_profit']:,.2f} {base_cur}`
- **Profit Verification Diff (Lab 6 Tut. 11)**: `[Total Profit] - SUM(Fact_Sales[Profit USD]) = 0.00 {base_cur}`
- **Orders**: `{kpis['orders']:,}` | **Avg Order Value**: `{kpis['aov']:,.2f} {base_cur}`
- **Active Customers**: `{kpis['active_customers']:,}` (din care **VIP**: `{kpis['vip_customers']:,}`)
- **Online Share %**: `{kpis['online_share_pct']*100:.1f}%` | **On-time Delivery %**: `{kpis['ontime_delivery_pct']*100:.1f}%`

## 4. Note metodologice Lab 6 (OLAP, Ierarhii, DAX în cascadă & Power BI Web / Excel PowerPivot)
1. **Regula de proiectare a ierarhiilor geografice (evitarea erorii `DimGeography` din AdventureWorks)**:
   - Toate dimensiunile cu ierarhii (`Dim_Customers`: `Continent -> Country -> State -> City`, `Dim_Products`: `Category -> Subcategory -> Brand -> Product Name`, `Dim_Stores`: `State -> Store Label`, `Dim_Date`: `Year -> Quarter -> Month -> Date`) au **relație directă `1 -> *` către `Fact_Sales`**. Astfel, propagarea filtrului OLAP este exactă pe fiecare nivel expandat (`+` / `-`), evitând repetiția carteziană a totalului general pe fiecare rând.
2. **Măsuri DAX în cascadă & comutare agregare KPI `SUM` vs `AVERAGE` (Tutoriale 11–14)**:
   - Cascadă **`SUM`**: `[Total Revenue]` & `[Total Cost]` &rarr; `[Total Profit] = [Total Revenue] - [Total Cost]` &rarr; `[Profit Margin %] = DIVIDE([Total Profit], [Total Revenue])` &rarr; `[Revenue Target]` &rarr; `[KPI Status]`.
   - Verificare integritate (Tut. 11): `[Profit Verification Diff] = [Total Profit] - SUM(Fact_Sales[Profit USD])`.
   - Cascadă **`AVERAGE`** (Tut. 14): `[Avg Revenue per Line] = AVERAGE(Fact_Sales[Revenue USD])`, `[Avg Cost per Line] = AVERAGE(Fact_Sales[Cost USD])`, `[Avg Profit per Line]`, `[Avg Revenue Target (AVG)]`, `[KPI Status (AVG)]`.
3. **Deschidere în Power BI Web (`app.powerbi.com`) / Excel PowerPivot**:
   - Încărcați fișierul companion **`*_PowerBI_Web_StarSchema.xlsx`** în **`app.powerbi.com`** (`New -> Semantic model / Upload -> Excel`) sau deschideți-l direct în Excel / PowerPivot: cele 6 tabele OpenXML Star Schema au coloane de tip Date native și stiluri complete Excel.
""")

    return {
        "pbit_path": abs_pbit,
        "star_folder": star_folder if export_star_csvs else "",
        "doc_path": doc_path,
        "rows": len(star["fact_sales"]),
        "products": len(star["dim_products"]),
        "customers": len(star["dim_customers"]),
        "stores": len(star["dim_stores"]),
    }


# ---------------------------------------------------------------------------
# 8. Generator Power BI Service Web (.xlsx cu Tabele OpenXML Star Schema pt. app.powerbi.com)
# ---------------------------------------------------------------------------

_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_DATE_COL_NAMES = {"Order Date", "Delivery Date", "Birthday", "Open Date", "Date"}


def _excel_date_serial(iso_str: str) -> int:
    return (date.fromisoformat(iso_str) - date(1899, 12, 30)).days


def _xml_esc(val: object) -> str:
    s = _ILLEGAL_XML_RE.sub("", str(val if val is not None else ""))
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def _xlsx_col_letter(col_idx_1based: int) -> str:
    out = []
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


def _build_openxml_sheet_and_table(
    headers: list[str],
    rows: list[list[object]],
    table_id: int | None = None,
    table_name: str | None = None,
) -> tuple[bytes, bytes | None]:
    """Construiește XML-ul unei foi Excel + definiția formală OpenXML <tablePart> (dacă table_name este specificat),
    astfel încât Power BI Web (app.powerbi.com) și Excel PowerPivot să recunoască instantaneu tabelele Star Schema.
    """
    n_cols = max(1, len(headers))
    date_col_idxs = {i for i, h in enumerate(headers, start=1) if h in _DATE_COL_NAMES}
    safe_rows = rows if rows else [["" for _ in headers]]
    n_rows = 1 + len(safe_rows)
    last_ref = f"A1:{_xlsx_col_letter(n_cols)}{n_rows}"

    col_widths = []
    for c_i, h in enumerate(headers, start=1):
        max_len = len(str(h))
        for r in safe_rows[:200]:
            if c_i - 1 < len(r) and r[c_i - 1] is not None:
                max_len = max(max_len, len(str(r[c_i - 1])))
        w = min(44, max(11, max_len + 4))
        col_widths.append(f'<col min="{c_i}" max="{c_i}" width="{w}" customWidth="1"/>')

    out_lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
        f'<dimension ref="{last_ref}"/>',
        f'<cols>{"".join(col_widths)}</cols>',
        "<sheetData>",
    ]

    # Row 1: Header
    hdr_cells = []
    for c_i, h in enumerate(headers, start=1):
        cref = f"{_xlsx_col_letter(c_i)}1"
        hdr_cells.append(f'<c r="{cref}" s="1" t="inlineStr"><is><t>{_xml_esc(h)}</t></is></c>')
    out_lines.append(f'<row r="1">{"".join(hdr_cells)}</row>')

    # Data rows
    for r_offset, row_vals in enumerate(safe_rows, start=2):
        rcells = []
        for c_i in range(1, n_cols + 1):
            cref = f"{_xlsx_col_letter(c_i)}{r_offset}"
            v = row_vals[c_i - 1] if c_i - 1 < len(row_vals) else ""
            if v is None or v == "":
                continue
            if c_i in date_col_idxs and isinstance(v, str) and _ISO_DATE_RE.match(v):
                rcells.append(f'<c r="{cref}" s="4"><v>{_excel_date_serial(v)}</v></c>')
            elif isinstance(v, bool):
                rcells.append(f'<c r="{cref}" t="inlineStr"><is><t>{"TRUE" if v else "FALSE"}</t></is></c>')
            elif isinstance(v, int):
                rcells.append(f'<c r="{cref}" s="2"><v>{v}</v></c>')
            elif isinstance(v, float) and math.isfinite(v):
                rcells.append(f'<c r="{cref}" s="3"><v>{round(v, 6)}</v></c>')
            else:
                rcells.append(
                    f'<c r="{cref}" t="inlineStr"><is><t xml:space="preserve">{_xml_esc(v)}</t></is></c>'
                )
        out_lines.append(f'<row r="{r_offset}">{"".join(rcells)}</row>')

    out_lines.append("</sheetData>")
    tbl_bytes = None
    if table_id is not None and table_name:
        out_lines.append('<tableParts count="1"><tablePart r:id="rId1"/></tableParts>')
        tcols = "".join(
            f'<tableColumn id="{c_i}" name="{_xml_esc(h)}"/>'
            for c_i, h in enumerate(headers, start=1)
        )
        tbl_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f'id="{table_id}" name="{_xml_esc(table_name)}" displayName="{_xml_esc(table_name)}" '
            f'ref="{last_ref}" totalsRowShown="0">'
            f'<autoFilter ref="{last_ref}"/>'
            f'<tableColumns count="{n_cols}">{tcols}</tableColumns>'
            '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" '
            'showRowStripes="1" showColumnStripes="0"/>'
            "</table>"
        )
        tbl_bytes = tbl_xml.encode("utf-8")

    out_lines.append("</worksheet>")
    return "".join(out_lines).encode("utf-8"), tbl_bytes


def export_powerbi_web_xlsx(
    star: dict,
    xlsx_path: str,
    title: str | None = None,
) -> dict:
    """Generează un registru Excel (.xlsx) Star Schema nativ pentru Power BI Web (app.powerbi.com) & PowerPivot:
    conține 6 Tabele Excel formale OpenXML (Fact_Sales, Dim_Customers, Dim_Products, Dim_Stores, Dim_Date, Exchange_Rates)
    cu toate coloanele calculate DAX pre-evaluate + o foaie de ghid cu măsuri în cascadă și pași pentru app.powerbi.com pe Linux.
    Nu necesită openpyxl (funcționează 100% cu biblioteca standard Python).
    """
    abs_xlsx = os.path.abspath(xlsx_path)
    os.makedirs(os.path.dirname(abs_xlsx), exist_ok=True)
    report_title = title or f"{star['dataset_name']} — Power BI Web Star Schema"
    base_cur = star["base_currency"]
    kpis = compute_bi_measures(star)["kpis"]

    # 1. Fact_Sales (inclusiv coloanele calculate Tutorial 6: Profit, Channel, Delivery Days, Delivery Bucket)
    fact_headers = [
        "Order Number", "Line Item", "Order Date", "Delivery Date",
        "CustomerKey", "StoreKey", "ProductKey", "Quantity", "Currency Code",
        "Revenue", "Cost", "Profit", "Channel", "Delivery Days", "Delivery Bucket",
    ]
    fact_rows = [
        [
            int(f["Order Number"]), int(f["Line Item"]), f["Order Date"], f["Delivery Date"],
            int(f["CustomerKey"]), int(f["StoreKey"]), int(f["ProductKey"]), int(f["Quantity"]),
            f["Currency Code"], round(float(f["Revenue USD"]), 2), round(float(f["Cost USD"]), 2),
            round(float(f["Profit USD"]), 2), f["Channel"], int(f["Delivery Days"]), f["Delivery Bucket"],
        ]
        for f in star["fact_sales"]
    ]

    # 2. Dim_Customers (cu ierarhia geografică curată 1 -> * Continent -> Country -> State -> City + Segment RFM/VIP)
    cust_headers = [
        "CustomerKey", "Name", "Gender", "Birthday", "Age", "Age Group",
        "Continent", "Country", "State Code", "State", "City", "Zip Code",
        "Lifetime Revenue", "Customer Segment",
    ]
    cust_rows = [
        [
            int(c["CustomerKey"]), c["Name"], c["Gender"], c["Birthday"], int(c["Age"]), c["Age Group"],
            c["Continent"], c["Country"], c["State Code"], c["State"], c["City"], int(c["Zip Code"]),
            round(float(c["Lifetime Revenue"]), 2), c["Customer Segment"],
        ]
        for c in star["dim_customers"]
    ]

    # 3. Dim_Products (cu ierarhia Category -> Subcategory -> Product Name + Price Tier + Unit Margin %)
    prod_headers = [
        "ProductKey", "CategoryKey", "Category", "SubcategoryKey", "Subcategory",
        "Brand", "Product Name", "Color", "Unit Cost", "Unit Price",
        "Price Tier", "Unit Margin Pct", "Units Sold",
    ]
    prod_rows = [
        [
            int(p["ProductKey"]), p["CategoryKey"], p["Category"], p["SubcategoryKey"], p["Subcategory"],
            p["Brand"], p["Product Name"], p["Color"], round(float(p["Unit Cost USD"]), 2),
            round(float(p["Unit Price USD"]), 2), p["Price Tier"],
            round((p["Unit Price USD"] - p["Unit Cost USD"]) / p["Unit Price USD"], 4) if p["Unit Price USD"] else 0.0,
            int(p["Units Sold"]),
        ]
        for p in star["dim_products"]
    ]

    # 4. Dim_Stores
    store_headers = ["StoreKey", "Store Label", "Country", "State", "Square Meters", "Open Date", "Open Year"]
    store_rows = [
        [
            int(s["StoreKey"]), s["Store Label"], s["Country"], s["State"],
            int(s["Square Meters"]), s["Open Date"], int(s["Open Year"]),
        ]
        for s in star["dim_stores"]
    ]

    # 5. Dim_Date
    date_headers = ["Date", "Year", "Quarter", "Month No", "Month", "Year-Month", "Weekday"]
    date_rows = [
        [
            d["Date"], int(d["Year"]), d["Quarter"], int(d["Month No"]),
            d["Month"], d["Year-Month"], d["Weekday"],
        ]
        for d in star["dim_date"]
    ]

    # 6. Exchange_Rates
    fx_headers = ["Date", "Currency", "Exchange"]
    fx_rows = [
        [e["Date"], e["Currency"], round(float(e["Exchange"]), 6)]
        for e in star["exchange_rates"]
    ]

    # 7. Ghid Power BI Web (app.powerbi.com) / PowerPivot + Măsuri DAX în cascadă & KPI SUM vs AVERAGE (Lab 6)
    guide_headers = ["Secțiune", "Element / Măsură DAX", "Formulă / Instrucțiuni Power BI Web & PowerPivot"]
    guide_rows = [
        ["1. Upload Power BI Web / PowerPivot", "Pasul 1 — Deschide app.powerbi.com sau Excel", "Încărcați acest fișier .xlsx în https://app.powerbi.com (+ New item -> Semantic model -> Excel) sau deschideți-l direct în Excel PowerPivot."],
        ["1. Upload Power BI Web / PowerPivot", "Pasul 2 — Selectare Tabele Star Schema", "Bifează toate cele 6 tabele Excel detectate automat: Fact_Sales, Dim_Customers, Dim_Products, Dim_Stores, Dim_Date, Exchange_Rates."],
        ["1. Upload Power BI Web / PowerPivot", "Pasul 3 — Relații 1 -> * (Model View)", "Verifică relațiile directe 1 -> * către Fact_Sales: Dim_Customers[CustomerKey], Dim_Products[ProductKey], Dim_Stores[StoreKey], Dim_Date[Date] -> Fact_Sales[Order Date]."],
        ["2. Design OLAP (Lab 6)", "Ierarhie Geografică Corectă (1 -> *)", "Dim_Customers: Continent -> Country -> State -> City (legată direct de Fact_Sales prin CustomerKey — evită repetiția carteziană tip DimGeography din AdventureWorks!)."],
        ["2. Design OLAP (Lab 6)", "Ierarhie Produse (Expand/Collapse +/-)", "Dim_Products: Category -> Subcategory -> Product Name (cu drill-down +/- în Matrix Visual)."],
        ["3. Măsuri DAX de bază", "Total Revenue [SUM]", "Total Revenue = SUM(Fact_Sales[Revenue])"],
        ["3. Măsuri DAX de bază", "Avg Revenue [AVERAGE - Lab 6 Tut. 14]", "Avg Line Revenue = AVERAGE(Fact_Sales[Revenue])"],
        ["3. Măsuri DAX de bază", "Total Cost", "Total Cost = SUM(Fact_Sales[Cost])"],
        ["3. Măsuri DAX de bază", "Verificare Total Profit (Tut. 11)", "Profit Verification Diff = [Total Profit] - SUM(Fact_Sales[Profit])"],
        ["4. Măsuri DAX în cascadă", "Total Profit (Cascadă nivel 1)", "Total Profit = [Total Revenue] - [Total Cost]"],
        ["4. Măsuri DAX în cascadă", "Profit Margin % (Cascadă nivel 2)", "Profit Margin % = DIVIDE([Total Profit], [Total Revenue], 0)"],
        ["4. Măsuri DAX în cascadă", "Orders & AOV (Cascadă nivel 3)", "Orders = DISTINCTCOUNT(Fact_Sales[Order Number])  |  Avg Order Value = DIVIDE([Total Revenue], [Orders], 0)"],
        ["4. Măsuri DAX în cascadă", "Revenue Target & Gap KPI", "Revenue Target = [Total Revenue] * 1.10  |  Target Gap = [Total Revenue] - [Revenue Target]"],
        ["5. Totaluri de Control", f"Set: {report_title}", f"Total Revenue ({base_cur}) = {kpis['total_revenue']:,.2f} | Avg/Linie = {kpis['avg_line_revenue']:,.2f} | Profit = {kpis['total_profit']:,.2f} | Orders = {kpis['orders']:,}"],
    ]

    sheet_specs = [
        ("Fact_Sales", "Fact_Sales", fact_headers, fact_rows),
        ("Dim_Customers", "Dim_Customers", cust_headers, cust_rows),
        ("Dim_Products", "Dim_Products", prod_headers, prod_rows),
        ("Dim_Stores", "Dim_Stores", store_headers, store_rows),
        ("Dim_Date", "Dim_Date", date_headers, date_rows),
        ("Exchange_Rates", "Exchange_Rates", fx_headers, fx_rows),
        ("PowerBI_Web_Guide", None, guide_headers, guide_rows),
    ]

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="2">'
        '<numFmt numFmtId="164" formatCode="#,##0.00"/>'
        '<numFmt numFmtId="165" formatCode="yyyy-mm-dd"/>'
        "</numFmts>"
        '<fonts count="2">'
        '<font><sz val="10"/><color rgb="FF102A43"/><name val="Calibri"/></font>'
        '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF0F2942"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="5">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        "</cellXfs>"
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    ).encode("utf-8")

    wb_sheets = []
    wb_rels = []
    ct_overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]

    with zipfile.ZipFile(abs_xlsx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        tbl_counter = 0
        for idx, (sh_name, tbl_name, hdrs, rws) in enumerate(sheet_specs, start=1):
            t_id = None
            if tbl_name:
                tbl_counter += 1
                t_id = tbl_counter
            sh_bytes, tbl_bytes = _build_openxml_sheet_and_table(hdrs, rws, table_id=t_id, table_name=tbl_name)
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", sh_bytes)
            ct_overrides.append(
                f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
            wb_sheets.append(f'<sheet name="{_xml_esc(sh_name)}" sheetId="{idx}" r:id="rId{idx}"/>')
            wb_rels.append(
                f'<Relationship Id="rId{idx}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{idx}.xml"/>'
            )
            if tbl_bytes is not None and t_id is not None:
                zf.writestr(f"xl/tables/table{t_id}.xml", tbl_bytes)
                sh_rel = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" '
                    f'Target="../tables/table{t_id}.xml"/>'
                    "</Relationships>"
                )
                zf.writestr(f"xl/worksheets/_rels/sheet{idx}.xml.rels", sh_rel.encode("utf-8"))
                ct_overrides.append(
                    f'<Override PartName="/xl/tables/table{t_id}.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'
                )

        styles_rid = len(sheet_specs) + 1
        wb_rels.append(
            f'<Relationship Id="rId{styles_rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
        )

        wb_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<sheets>{"".join(wb_sheets)}</sheets>'
            "</workbook>"
        )
        wb_rels_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'{"".join(wb_rels)}'
            "</Relationships>"
        )
        root_rels_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/>'
            "</Relationships>"
        )
        ct_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'{"".join(ct_overrides)}'
            "</Types>"
        )

        zf.writestr("[Content_Types].xml", ct_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", wb_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml.encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml)

    return {
        "xlsx_path": abs_xlsx,
        "tables": ["Fact_Sales", "Dim_Customers", "Dim_Products", "Dim_Stores", "Dim_Date", "Exchange_Rates"],
        "rows": len(fact_rows),
        "products": len(prod_rows),
        "customers": len(cust_rows),
    }
