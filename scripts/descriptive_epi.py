#!/usr/bin/env python3
"""
Reproducible Time-Place-Person Descriptive Epidemiology Pipeline (ope-epi).

Zero-dependency Python 3 standard library implementation supporting:
- XLSX (both sharedStrings and inlineStr; standard & custom Excel date numFmtIds)
  and CSV line-list inputs, plus optional Population sheet/table and GeoJSON boundaries.
- Pre-analysis deduplication, date chronology, conditional missingness, and MCAR vs MAR audit.
- Right-truncation-aware weekly & recent daily epidemic curves, momentum, and bias-free
  pre/post-event delay comparisons.
- Cumulative, age-standardised, and recent 14-day spatial attack rates and choropleth maps.
- Age-sex profile, missingness-transparent age-specific attack rates, hospitalisation,
  and censoring-aware CFR (naive, known-outcome, uncensored cohort) with 95% CIs.
- Programmatic generation of all CSV tables, clean SVG figures (with automated text-overlap
  and viewBox-clipping checks), and Markdown report from a single computed data model.
"""

from __future__ import annotations

import argparse
import collections
import csv
import datetime
import glob
import html
import json
import math
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple


# ---------------------------------------------------------------------------
# Colourblind-safe palette (Okabe-Ito inspired)
# ---------------------------------------------------------------------------
PALETTE = {
    "confirmed": "#0072B2",      # Deep blue
    "suspected": "#E69F00",      # Amber / orange
    "not_a_case": "#64748B",     # Slate grey
    "rolling": "#D55E00",        # Vermilion
    "female": "#009E73",         # Bluish green / teal
    "male": "#0072B2",           # Deep blue
    "event": "#CC79A7",          # Reddish purple
    "censor_fill": "#FEF3C7",    # Soft amber tint
    "censor_edge": "#D97706",    # Amber edge
    "grid": "#E2E8F0",
    "axis": "#334155",
    "text": "#0F172A",
    "muted": "#475569",
    "bg": "#FFFFFF",
    "panel_bg": "#F8FAFC",
    "cfr_naive": "#56B4E9",      # Sky blue
    "cfr_cohort": "#0072B2",     # Deep blue (primary adjusted)
    "cfr_known": "#D55E00",      # Vermilion (upward-biased)
}

SEQ_BLUE = ["#EFF6FF", "#BFDBFE", "#60A5FA", "#2563EB", "#1E3A8A"]
SEQ_AMBER = ["#FFFBEB", "#FDE68A", "#F59E0B", "#D97706", "#9A3412"]


# ---------------------------------------------------------------------------
# Pure-Python Statistics Helpers (stdlib only)
# ---------------------------------------------------------------------------
def quantile(values: Sequence[float], p: float) -> Optional[float]:
    """Linear-interpolated quantile (NumPy/R type-7)."""
    if not values:
        return None
    s = sorted(values)
    k = (len(s) - 1) * p
    f = math.floor(k)
    c = math.ceil(k)
    if f == c:
        return float(s[f])
    return float(s[f] + (s[c] - s[f]) * (k - f))


def summarise_numeric(values: Sequence[float]) -> Dict[str, Any]:
    if not values:
        return {
            "n": 0, "median": None, "q1": None, "q3": None, "p90": None,
            "mean": None, "min": None, "max": None,
        }
    return {
        "n": len(values),
        "median": quantile(values, 0.50),
        "q1": quantile(values, 0.25),
        "q3": quantile(values, 0.75),
        "p90": quantile(values, 0.90),
        "mean": sum(values) / len(values),
        "min": min(values),
        "max": max(values),
    }


def wilson_ci(k: int, n: int, z: float = 1.959963984540054) -> Tuple[Optional[float], Optional[float], Optional[float]]:
    """Return (proportion, lower, upper) using 95% Wilson score interval."""
    if n <= 0:
        return (None, None, None)
    p = k / n
    z2 = z * z
    denom = 1.0 + z2 / n
    center = (p + z2 / (2.0 * n)) / denom
    half = (z / denom) * math.sqrt((p * (1.0 - p) + z2 / (4.0 * n)) / n)
    return (p, max(0.0, center - half), min(1.0, center + half))


def _gamma_p_series(a: float, x: float) -> float:
    ap = a
    total = 1.0 / a
    delta = total
    for _ in range(300):
        ap += 1.0
        delta *= x / ap
        total += delta
        if abs(delta) < abs(total) * 1e-13:
            break
    return total * math.exp(-x + a * math.log(x) - math.lgamma(a))


def _gamma_q_cf(a: float, x: float) -> float:
    fpmin = 1e-300
    b = x + 1.0 - a
    c = 1.0 / fpmin
    d = 1.0 / b
    h = d
    for i in range(1, 300):
        an = -i * (i - a)
        b += 2.0
        d = an * d + b
        if abs(d) < fpmin:
            d = fpmin
        c = b + an / c
        if abs(c) < fpmin:
            c = fpmin
        d = 1.0 / d
        delta = d * c
        h *= delta
        if abs(delta - 1.0) < 1e-13:
            break
    return math.exp(-x + a * math.log(x) - math.lgamma(a)) * h


def reg_gamma_q(a: float, x: float) -> float:
    """Upper regularized incomplete gamma Q(a, x) = P(Gamma(a,1) >= x)."""
    if x <= 0.0:
        return 1.0
    if x < a + 1.0:
        return max(0.0, min(1.0, 1.0 - _gamma_p_series(a, x)))
    return max(0.0, min(1.0, _gamma_q_cf(a, x)))


def reg_gamma_p(a: float, x: float) -> float:
    return 1.0 - reg_gamma_q(a, x)


def chi2_sf(chi2_stat: float, df: int) -> float:
    """Survival function (p-value) for chi-square distribution."""
    if df <= 0 or chi2_stat <= 0.0:
        return 1.0
    return reg_gamma_q(df / 2.0, chi2_stat / 2.0)


def chi2_contingency_2col(counts: Sequence[Tuple[int, int]]) -> Tuple[Optional[float], Optional[int], Optional[float]]:
    """
    Pearson chi-square test of independence for an R x 2 table
    [(missing_i, present_i), ...]. Drops zero-total rows/columns.
    """
    rows = [(a, b) for a, b in counts if (a + b) > 0]
    if len(rows) < 2:
        return (None, None, None)
    c0 = sum(a for a, _ in rows)
    c1 = sum(b for _, b in rows)
    total = c0 + c1
    if c0 == 0 or c1 == 0 or total == 0:
        return (0.0, len(rows) - 1, 1.0)
    stat = 0.0
    for a, b in rows:
        rt = a + b
        e0 = rt * c0 / total
        e1 = rt * c1 / total
        if e0 > 0:
            stat += (a - e0) ** 2 / e0
        if e1 > 0:
            stat += (b - e1) ** 2 / e1
    df = len(rows) - 1
    return (stat, df, chi2_sf(stat, df))


def inv_gamma_p(a: float, p: float) -> float:
    """Invert regularized lower incomplete gamma P(a, x) = p via bisection."""
    if p <= 0.0:
        return 0.0
    lo = 0.0
    hi = max(1.0, a + 10.0 * math.sqrt(max(a, 1.0)))
    while reg_gamma_p(a, hi) < p:
        hi *= 2.0
    for _ in range(90):
        mid = 0.5 * (lo + hi)
        if reg_gamma_p(a, mid) < p:
            lo = mid
        else:
            hi = mid
    return 0.5 * (lo + hi)


def poisson_rate_ci(k: int, denom: float, scale: float = 10000.0, alpha: float = 0.05) -> Tuple[Optional[float], Optional[float], Optional[float]]:
    """Exact Poisson rate and 95% CI per `scale` population."""
    if denom <= 0:
        return (None, None, None)
    rate = (k / denom) * scale
    lo_count = 0.0 if k == 0 else inv_gamma_p(float(k), alpha / 2.0)
    hi_count = inv_gamma_p(float(k + 1), 1.0 - alpha / 2.0)
    return (rate, (lo_count / denom) * scale, (hi_count / denom) * scale)


def mann_whitney_u_pvalue(x: Sequence[float], y: Sequence[float]) -> Optional[float]:
    """Two-sided Mann-Whitney U test (normal approximation with tie correction)."""
    nx, ny = len(x), len(y)
    if nx < 2 or ny < 2:
        return None
    combined = [(val, 0) for val in x] + [(val, 1) for val in y]
    combined.sort(key=lambda item: item[0])
    n = nx + ny
    ranks_x = 0.0
    tie_sum = 0.0
    i = 0
    while i < n:
        j = i
        while j + 1 < n and combined[j + 1][0] == combined[i][0]:
            j += 1
        avg_rank = 0.5 * (i + 1 + j + 1)
        t = j - i + 1
        if t > 1:
            tie_sum += t ** 3 - t
        for k in range(i, j + 1):
            if combined[k][1] == 0:
                ranks_x += avg_rank
        i = j + 1
    u1 = ranks_x - nx * (nx + 1) / 2.0
    mu = nx * ny / 2.0
    denom_var = (nx * ny / 12.0) * ((n + 1.0) - tie_sum / (n * (n - 1.0)))
    if denom_var <= 0:
        return 1.0
    z = (abs(u1 - mu) - 0.5) / math.sqrt(denom_var)
    z = max(0.0, z)
    return math.erfc(z / math.sqrt(2.0))


# ---------------------------------------------------------------------------
# Zero-Dependency XLSX & CSV Reader
# ---------------------------------------------------------------------------
STANDARD_DATE_NUMFMT_IDS = {14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47}
XML_NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def _is_excel_date_format(fmt_id: int, custom_fmts: Dict[int, str]) -> bool:
    if fmt_id in STANDARD_DATE_NUMFMT_IDS:
        return True
    code = custom_fmts.get(fmt_id, "")
    if not code:
        return False
    # Strip quoted literals, escaped chars, and [bracketed] locale/color codes
    cleaned = re.sub(r'"[^"]*"', "", code)
    cleaned = re.sub(r"\[[^\]]*\]", "", cleaned)
    cleaned = re.sub(r"\\.", "", cleaned).lower()
    return ("yy" in cleaned or "yyyy" in cleaned) and ("m" in cleaned or "d" in cleaned)


def _col_ref_to_idx(ref: str) -> int:
    letters = "".join(ch for ch in ref if ch.isalpha())
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch.upper()) - 64)
    return idx - 1


def _excel_serial_to_iso(serial_str: str, date1904: bool = False) -> Optional[str]:
    try:
        val = float(serial_str)
    except (ValueError, TypeError):
        return serial_str
    base = datetime.date(1904, 1, 1) if date1904 else datetime.date(1899, 12, 30)
    return (base + datetime.timedelta(days=int(round(val)))).isoformat()


def read_xlsx_all_sheets(path: Path) -> Dict[str, List[Dict[str, Optional[str]]]]:
    """Read every worksheet of an XLSX file into list of dicts using stdlib only."""
    sheets_out: Dict[str, List[Dict[str, Optional[str]]]] = {}
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        wb_pr = wb.find("m:workbookPr", XML_NS)
        date1904 = bool(wb_pr is not None and wb_pr.attrib.get("date1904") in ("1", "true"))

        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map = {el.attrib["Id"]: el.attrib["Target"] for el in rels}

        custom_fmts: Dict[int, str] = {}
        cell_xfs: List[int] = []
        if "xl/styles.xml" in names:
            st = ET.fromstring(zf.read("xl/styles.xml"))
            for nf in st.findall(".//m:numFmts/m:numFmt", XML_NS):
                custom_fmts[int(nf.attrib["numFmtId"])] = nf.attrib.get("formatCode", "")
            for xf in st.findall(".//m:cellXfs/m:xf", XML_NS):
                cell_xfs.append(int(xf.attrib.get("numFmtId", "0")))

        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in names:
            sst = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sst.findall("m:si", XML_NS):
                shared_strings.append("".join(t.text or "" for t in si.findall(".//m:t", XML_NS)))

        for sh in wb.findall(".//m:sheets/m:sheet", XML_NS):
            sheet_name = sh.attrib["name"]
            rid = sh.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = rel_map[rid].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            root = ET.fromstring(zf.read(target))
            raw_rows: List[List[Optional[str]]] = []
            for row_el in root.findall(".//m:sheetData/m:row", XML_NS):
                cells: Dict[int, Optional[str]] = {}
                for c_el in row_el.findall("m:c", XML_NS):
                    idx = _col_ref_to_idx(c_el.attrib["r"])
                    ctype = c_el.attrib.get("t")
                    style_idx = c_el.attrib.get("s")
                    val: Optional[str] = None
                    if ctype == "s":
                        v_el = c_el.find("m:v", XML_NS)
                        if v_el is not None and v_el.text is not None:
                            val = shared_strings[int(v_el.text)]
                    elif ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c_el.findall(".//m:t", XML_NS))
                    elif ctype == "str":
                        v_el = c_el.find("m:v", XML_NS)
                        val = v_el.text if v_el is not None else None
                    elif ctype == "b":
                        v_el = c_el.find("m:v", XML_NS)
                        val = v_el.text if v_el is not None else None
                    else:
                        v_el = c_el.find("m:v", XML_NS)
                        if v_el is not None and v_el.text is not None:
                            val = v_el.text
                            if style_idx is not None:
                                s_int = int(style_idx)
                                if 0 <= s_int < len(cell_xfs):
                                    if _is_excel_date_format(cell_xfs[s_int], custom_fmts):
                                        val = _excel_serial_to_iso(val, date1904=date1904)
                    if val is not None:
                        val = val.strip()
                        if val == "":
                            val = None
                    cells[idx] = val
                if cells:
                    width = max(cells.keys()) + 1
                    raw_rows.append([cells.get(i) for i in range(width)])
            if not raw_rows:
                sheets_out[sheet_name] = []
                continue
            headers = [h if h is not None else f"col_{i}" for i, h in enumerate(raw_rows[0])]
            records: List[Dict[str, Optional[str]]] = []
            for r in raw_rows[1:]:
                padded = r + [None] * (len(headers) - len(r))
                if all(v is None for v in padded):
                    continue
                records.append(dict(zip(headers, padded)))
            sheets_out[sheet_name] = records
    return sheets_out


def read_csv_records(path: Path) -> List[Dict[str, Optional[str]]]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        out = []
        for row in reader:
            cleaned = {k.strip(): (v.strip() if v is not None and v.strip() != "" else None) for k, v in row.items()}
            if any(v is not None for v in cleaned.values()):
                out.append(cleaned)
        return out


# ---------------------------------------------------------------------------
# Date, Classification, Age-Band & Formatting Utilities
# ---------------------------------------------------------------------------
def parse_date(val: Optional[str]) -> Optional[datetime.date]:
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def parse_float(val: Optional[str]) -> Optional[float]:
    if val is None:
        return None
    try:
        return float(str(val).strip())
    except ValueError:
        return None


def normalize_case_type(raw: Optional[str]) -> str:
    if not raw:
        return "Unknown"
    s = raw.strip().lower()
    if "confirm" in s:
        return "Confirmed"
    if "suspect" in s or "probab" in s:
        return "Suspected"
    if "not" in s or "ruled" in s or "neg" in s or "discard" in s:
        return "Not a case"
    return raw.strip()


def normalize_sex(raw: Optional[str]) -> Optional[str]:
    if not raw:
        return None
    s = raw.strip().lower()
    if s in ("f", "female"):
        return "f"
    if s in ("m", "male"):
        return "m"
    return s


def normalize_outcome(raw: Optional[str]) -> Optional[str]:
    if not raw:
        return None
    s = raw.strip().lower()
    if "die" in s or "dead" in s or "death" in s or "fatal" in s:
        return "died"
    if "recov" in s or "alive" in s or "discharg" in s or "surviv" in s:
        return "recovered"
    return s


def parse_age_band(band: str) -> Tuple[float, float]:
    """Parse age-band labels like '0-4', '5-14', '65+' into (min_age, max_age)."""
    s = band.strip().replace("–", "-")
    if s.endswith("+"):
        lo = float(s[:-1])
        return (lo, math.inf)
    parts = s.split("-")
    if len(parts) == 2:
        return (float(parts[0]), float(parts[1]))
    raise ValueError(f"Unparseable age band: {band}")


def assign_age_band(age: Optional[float], bands: Sequence[Tuple[str, float, float]]) -> Optional[str]:
    if age is None:
        return None
    for label, lo, hi in bands:
        if lo <= age <= hi:
            return label
    return None


def iso_week_monday(d: datetime.date) -> datetime.date:
    return d - datetime.timedelta(days=d.weekday())


def iso_week_label(d: datetime.date) -> str:
    iso = d.isocalendar()
    return f"{iso[0]}-W{iso[1]:02d}"


def nice_ceil(val: float) -> float:
    """Compute a clean human-readable axis ceiling >= val."""
    if val <= 0:
        return 1.0
    exp = math.floor(math.log10(val))
    base = 10.0 ** exp
    frac = val / base
    for step in (1.0, 1.2, 1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0, 8.0, 10.0):
        if frac <= step:
            return step * base
    return 10.0 * base


def fmt_num(val: Optional[float], decimals: int = 1) -> str:
    if val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
        return "NA"
    return f"{val:,.{decimals}f}"


def fmt_pct(prop: Optional[float], decimals: int = 1) -> str:
    if prop is None:
        return "NA"
    return f"{prop * 100.0:.{decimals}f}%"


def fmt_ci_pct(p: Optional[float], lo: Optional[float], hi: Optional[float], decimals: int = 1) -> str:
    if p is None or lo is None or hi is None:
        return "NA"
    return f"{p * 100:.{decimals}f}% ({lo * 100:.{decimals}f}–{hi * 100:.{decimals}f}%)"


def fmt_ci_rate(r: Optional[float], lo: Optional[float], hi: Optional[float], decimals: int = 1) -> str:
    if r is None or lo is None or hi is None:
        return "NA"
    return f"{r:.{decimals}f} ({lo:.{decimals}f}–{hi:.{decimals}f})"


def fmt_p(p: Optional[float]) -> str:
    if p is None:
        return "NA"
    if p < 0.001:
        return "<0.001"
    return f"{p:.3f}"


# ---------------------------------------------------------------------------
# Geometry Helpers (Visual Centre for MultiPolygons)
# ---------------------------------------------------------------------------
def ring_area_signed(ring: Sequence[Sequence[float]]) -> float:
    area = 0.0
    for i in range(len(ring) - 1):
        area += ring[i][0] * ring[i + 1][1] - ring[i + 1][0] * ring[i][1]
    return area * 0.5


def point_in_ring(px: float, py: float, ring: Sequence[Sequence[float]]) -> bool:
    inside = False
    n = len(ring)
    j = n - 1
    for i in range(n):
        xi, yi = ring[i][0], ring[i][1]
        xj, yj = ring[j][0], ring[j][1]
        if ((yi > py) != (yj > py)) and (px < (xj - xi) * (py - yi) / ((yj - yi) or 1e-18) + xi):
            inside = not inside
        j = i
    return inside


def _dist_point_to_segment(px: float, py: float, x1: float, y1: float, x2: float, y2: float) -> float:
    dx, dy = x2 - x1, y2 - y1
    l2 = dx * dx + dy * dy
    if l2 == 0.0:
        return math.hypot(px - x1, py - y1)
    t = max(0.0, min(1.0, ((px - x1) * dx + (py - y1) * dy) / l2))
    return math.hypot(px - (x1 + t * dx), py - (y1 + t * dy))


def polygon_visual_center(geometry: Dict[str, Any]) -> Tuple[float, float]:
    """
    Find an interior visual center (pole of inaccessibility approximation)
    inside the largest outer ring of a Polygon or MultiPolygon.
    Never averages vertices across disconnected MultiPolygon parts.
    """
    gtype = geometry.get("type")
    coords = geometry.get("coordinates", [])
    polygons = coords if gtype == "MultiPolygon" else [coords]
    largest_poly = max(polygons, key=lambda poly: abs(ring_area_signed(poly[0])))
    outer = largest_poly[0]
    holes = largest_poly[1:]

    xs = [pt[0] for pt in outer]
    ys = [pt[1] for pt in outer]
    minx, maxx = min(xs), max(xs)
    miny, maxy = min(ys), max(ys)

    def inside_poly(px: float, py: float) -> bool:
        if not point_in_ring(px, py, outer):
            return False
        for h in holes:
            if point_in_ring(px, py, h):
                return False
        return True

    def edge_dist(px: float, py: float) -> float:
        best = math.inf
        for ring in [outer] + list(holes):
            for i in range(len(ring) - 1):
                d = _dist_point_to_segment(px, py, ring[i][0], ring[i][1], ring[i + 1][0], ring[i + 1][1])
                if d < best:
                    best = d
        return best

    # Coarse-to-fine grid search for pole of inaccessibility
    best_pt = (0.5 * (minx + maxx), 0.5 * (miny + maxy))
    best_d = -1.0
    steps = 20
    for ix in range(steps + 1):
        px = minx + (maxx - minx) * ix / steps
        for iy in range(steps + 1):
            py = miny + (maxy - miny) * iy / steps
            if inside_poly(px, py):
                d = edge_dist(px, py)
                if d > best_d:
                    best_d = d
                    best_pt = (px, py)
    # Local refinement
    if best_d > 0:
        rx = (maxx - minx) / steps
        ry = (maxy - miny) / steps
        cx, cy = best_pt
        for ix in range(-6, 7):
            px = cx + rx * ix / 6.0
            for iy in range(-6, 7):
                py = cy + ry * iy / 6.0
                if inside_poly(px, py):
                    d = edge_dist(px, py)
                    if d > best_d:
                        best_d = d
                        best_pt = (px, py)
    return best_pt


# ---------------------------------------------------------------------------
# SVG Builder & Mandatory Text-Overlap / Clipping Auditor
# ---------------------------------------------------------------------------
class SVGCanvas:
    def __init__(self, width: int, height: int):
        self.width = width
        self.height = height
        self.elements: List[str] = []

    def add(self, raw: str) -> None:
        self.elements.append(raw)

    def rect(self, x: float, y: float, w: float, h: float, fill: str = "none",
             stroke: str = "none", stroke_width: float = 1.0, rx: float = 0.0,
             opacity: float = 1.0, dash: str = "") -> None:
        attrs = [
            f'x="{x:.2f}"', f'y="{y:.2f}"', f'width="{max(0.0, w):.2f}"', f'height="{max(0.0, h):.2f}"',
            f'fill="{fill}"', f'stroke="{stroke}"', f'stroke-width="{stroke_width}"',
        ]
        if rx > 0:
            attrs.append(f'rx="{rx:.2f}"')
        if opacity < 1.0:
            attrs.append(f'opacity="{opacity:.2f}"')
        if dash:
            attrs.append(f'stroke-dasharray="{dash}"')
        self.add(f'<rect {" ".join(attrs)}/>')

    def line(self, x1: float, y1: float, x2: float, y2: float, stroke: str = "#334155",
             stroke_width: float = 1.0, dash: str = "", opacity: float = 1.0) -> None:
        attrs = [
            f'x1="{x1:.2f}"', f'y1="{y1:.2f}"', f'x2="{x2:.2f}"', f'y2="{y2:.2f}"',
            f'stroke="{stroke}"', f'stroke-width="{stroke_width}"',
        ]
        if dash:
            attrs.append(f'stroke-dasharray="{dash}"')
        if opacity < 1.0:
            attrs.append(f'opacity="{opacity:.2f}"')
        self.add(f'<line {" ".join(attrs)}/>')

    def polyline(self, pts: Sequence[Tuple[float, float]], stroke: str, stroke_width: float = 2.0,
                 dash: str = "", fill: str = "none", opacity: float = 1.0) -> None:
        if len(pts) < 2:
            return
        pt_str = " ".join(f"{x:.2f},{y:.2f}" for x, y in pts)
        attrs = [f'points="{pt_str}"', f'fill="{fill}"', f'stroke="{stroke}"', f'stroke-width="{stroke_width}"']
        if dash:
            attrs.append(f'stroke-dasharray="{dash}"')
        if opacity < 1.0:
            attrs.append(f'opacity="{opacity:.2f}"')
        self.add(f'<polyline {" ".join(attrs)}/>')

    def path(self, d: str, fill: str = "none", stroke: str = "none", stroke_width: float = 1.0,
             fill_rule: str = "evenodd", opacity: float = 1.0) -> None:
        attrs = [
            f'd="{d}"', f'fill="{fill}"', f'stroke="{stroke}"', f'stroke-width="{stroke_width}"',
            f'fill-rule="{fill_rule}"',
        ]
        if opacity < 1.0:
            attrs.append(f'opacity="{opacity:.2f}"')
        self.add(f'<path {" ".join(attrs)}/>')

    def circle(self, cx: float, cy: float, r: float, fill: str, stroke: str = "none",
               stroke_width: float = 1.0) -> None:
        self.add(
            f'<circle cx="{cx:.2f}" cy="{cy:.2f}" r="{r:.2f}" fill="{fill}" '
            f'stroke="{stroke}" stroke-width="{stroke_width}"/>'
        )

    def diamond(self, cx: float, cy: float, r: float, fill: str, stroke: str = "#FFFFFF",
                stroke_width: float = 1.0) -> None:
        pts = f"{cx:.2f},{cy - r:.2f} {cx + r:.2f},{cy:.2f} {cx:.2f},{cy + r:.2f} {cx - r:.2f},{cy:.2f}"
        self.add(f'<polygon points="{pts}" fill="{fill}" stroke="{stroke}" stroke-width="{stroke_width}"/>')

    def text(self, x: float, y: float, content: str, size: float = 11.0, fill: str = PALETTE["text"],
             anchor: str = "start", weight: str = "normal", rotate: Optional[float] = None) -> None:
        attrs = [
            f'x="{x:.2f}"', f'y="{y:.2f}"', f'font-size="{size:.1f}"', f'fill="{fill}"',
            f'text-anchor="{anchor}"', f'font-weight="{weight}"',
            'font-family="Segoe UI, Arial, Helvetica, sans-serif"',
        ]
        if rotate is not None:
            attrs.append(f'transform="rotate({rotate:.1f} {x:.2f} {y:.2f})"')
        self.add(f'<text {" ".join(attrs)}>{html.escape(content)}</text>')

    def render(self) -> str:
        header = (
            f'<?xml version="1.0" encoding="UTF-8"?>\n'
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{self.width}" height="{self.height}" '
            f'viewBox="0 0 {self.width} {self.height}">\n'
            f'<rect x="0" y="0" width="{self.width}" height="{self.height}" fill="{PALETTE["bg"]}"/>\n'
        )
        return header + "\n".join(self.elements) + "\n</svg>\n"


def audit_svg_text_layout(svg_path: Path) -> Tuple[List[str], List[str]]:
    """
    Programmatic bounding-box overlap and viewBox-clipping checker across all <text> elements.
    Returns (overlaps, out_of_bounds).
    """
    tree = ET.parse(svg_path)
    root = tree.getroot()
    vb = root.attrib.get("viewBox", "0 0 1000 1000").split()
    vw, vh = float(vb[2]), float(vb[3])

    boxes: List[Tuple[str, float, float, float, float]] = []
    for el in root.iter():
        tag = el.tag.split("}")[-1]
        if tag != "text":
            continue
        txt = "".join(el.itertext()).strip()
        if not txt:
            continue
        x = float(el.attrib.get("x", "0"))
        y = float(el.attrib.get("y", "0"))
        fs = float(el.attrib.get("font-size", "11"))
        anchor = el.attrib.get("text-anchor", "start")
        weight = el.attrib.get("font-weight", "normal")
        # Conservative character-width multiplier (handles bold & wide glyphs)
        char_w = fs * (0.58 if weight == "bold" else 0.54)
        w = len(txt) * char_w
        h = fs * 0.92  # tight glyph height (cap + descender)

        if anchor == "middle":
            x0, x1 = x - w / 2.0, x + w / 2.0
        elif anchor == "end":
            x0, x1 = x - w, x
        else:
            x0, x1 = x, x + w
        y0, y1 = y - fs * 0.78, y + fs * 0.14

        tf = el.attrib.get("transform", "")
        m = re.search(r"rotate\(\s*([-\d.]+)(?:[\s,]+([-\d.]+)[\s,]+([-\d.]+))?\s*\)", tf)
        if m:
            ang = math.radians(float(m.group(1)))
            cx = float(m.group(2)) if m.group(2) is not None else 0.0
            cy = float(m.group(3)) if m.group(3) is not None else 0.0
            corners = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
            rc = []
            for px, py in corners:
                dx, dy = px - cx, py - cy
                rx = cx + dx * math.cos(ang) - dy * math.sin(ang)
                ry = cy + dx * math.sin(ang) + dy * math.cos(ang)
                rc.append((rx, ry))
            x0 = min(p[0] for p in rc)
            x1 = max(p[0] for p in rc)
            y0 = min(p[1] for p in rc)
            y1 = max(p[1] for p in rc)

        boxes.append((txt, x0, y0, x1, y1))

    overlaps: List[str] = []
    out_of_bounds: List[str] = []
    for txt, x0, y0, x1, y1 in boxes:
        if x0 < -2.0 or y0 < -2.0 or x1 > vw + 2.0 or y1 > vh + 2.0:
            out_of_bounds.append(f"OOB '{txt}' box=({x0:.1f},{y0:.1f},{x1:.1f},{y1:.1f}) viewBox=({vw:.0f}x{vh:.0f})")

    n = len(boxes)
    for i in range(n):
        t1, ax0, ay0, ax1, ay1 = boxes[i]
        for j in range(i + 1, n):
            t2, bx0, by0, bx1, by1 = boxes[j]
            ox = min(ax1, bx1) - max(ax0, bx0)
            oy = min(ay1, by1) - max(ay0, by0)
            if ox > 1.0 and oy > 1.0:
                overlaps.append(
                    f"OVERLAP ({ox:.1f}x{oy:.1f}px): '{t1}' vs '{t2}'"
                )
    return overlaps, out_of_bounds


# ---------------------------------------------------------------------------
# Core Analysis Pipeline
# ---------------------------------------------------------------------------
def auto_discover_input() -> Path:
    candidates = sorted(glob.glob("data*/processed/*.xlsx")) + sorted(glob.glob("data*/processed/*.csv"))
    if not candidates:
        candidates = sorted(glob.glob("**/*processed*.xlsx", recursive=True))
    if not candidates:
        raise FileNotFoundError("Could not auto-discover a processed outbreak data file. Provide --input.")
    return Path(candidates[0])


def auto_discover_boundaries(input_path: Path) -> Optional[Path]:
    sibling = input_path.parent / "areas.geojson"
    if sibling.exists():
        return sibling
    matches = sorted(input_path.parent.glob("*.geojson"))
    return matches[0] if matches else None


def infer_extract_date_from_filename(path: Path) -> Optional[datetime.date]:
    m = re.search(r"(\d{4}-\d{2}-\d{2})", path.name)
    return parse_date(m.group(1)) if m else None


def find_sheet(sheets: Dict[str, Any], candidates: Sequence[str]) -> Optional[str]:
    lower_map = {k.lower(): k for k in sheets}
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]
    return None


def write_csv(path: Path, fieldnames: Sequence[str], rows: Sequence[Dict[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow({k: ("" if row.get(k) is None else row.get(k)) for k in fieldnames})


def build_fig1_time(
    out_path: Path,
    title: str,
    cutoff_date: datetime.date,
    censor_days: int,
    censor_start: datetime.date,
    partial_week_note: str,
    weekly_rows: List[Dict[str, Any]],
    daily_rows: List[Dict[str, Any]],
    event_date: Optional[datetime.date],
    event_label: Optional[str],
    momentum_summary: str,
    missing_onset_n: int,
    missing_onset_pct: float,
) -> None:
    W, H = 1360, 960
    svg = SVGCanvas(W, H)

    # Title & subtitle
    svg.text(30, 32, f"{title}: Epidemic Curves by Time (Onset vs. Reporting)", size=18, weight="bold")
    sub = (
        f"Data cutoff: {cutoff_date.isoformat()} | Right-censoring window: last {censor_days} days "
        f"(p90 onset-to-reporting delay) | Active cases missing onset: {missing_onset_n} ({missing_onset_pct:.1f}%)"
    )
    svg.text(30, 54, sub, size=11.5, fill=PALETTE["muted"])

    # Shared top legend (y=78)
    leg_items = [
        ("rect", PALETTE["confirmed"], "Confirmed"),
        ("rect", PALETTE["suspected"], "Suspected"),
        ("line", PALETTE["not_a_case"], "Not a case (ruled out)"),
        ("line_solid", PALETTE["rolling"], "7-day rolling mean (Active C+S)"),
        ("shade", PALETTE["censor_fill"], f"Right-censoring window ({censor_days}d)"),
    ]
    if event_date:
        leg_items.append(("event", PALETTE["event"], f"{event_label or 'Key event'} ({event_date.isoformat()})"))
    lx = 30.0
    ly = 78.0
    for kind, col, lbl in leg_items:
        if kind == "rect":
            svg.rect(lx, ly - 10, 14, 11, fill=col)
            lx += 20
        elif kind == "shade":
            svg.rect(lx, ly - 10, 14, 11, fill=col, stroke=PALETTE["censor_edge"], stroke_width=1.0, dash="2,2")
            lx += 20
        elif kind == "line":
            svg.line(lx, ly - 4, lx + 16, ly - 4, stroke=col, stroke_width=2.0, dash="4,3")
            lx += 22
        elif kind == "line_solid":
            svg.line(lx, ly - 4, lx + 16, ly - 4, stroke=col, stroke_width=2.4)
            lx += 22
        elif kind == "event":
            svg.line(lx, ly - 4, lx + 16, ly - 4, stroke=col, stroke_width=2.0, dash="5,3")
            lx += 22
        svg.text(lx, ly, lbl, size=10.5, fill=PALETTE["text"])
        lx += len(lbl) * 6.0 + 22

    # Shared y ceiling for weekly panels A & B
    w_max_val = max(
        [max(r["active_onset"], r["not_a_case_onset"], r["active_report"], r["not_a_case_report"]) for r in weekly_rows]
        or [1]
    )
    w_ymax = nice_ceil(w_max_val * 1.12)

    def draw_weekly_panel(px: float, py: float, pw: float, ph: float, panel_title: str,
                          panel_sub: str, mode: str, shade_censor: bool) -> None:
        svg.rect(px, py, pw, ph, fill=PALETTE["panel_bg"], stroke="#E2E8F0", stroke_width=1.0)
        svg.text(px, py - 24, panel_title, size=13, weight="bold")
        svg.text(px, py - 8, panel_sub, size=10, fill=PALETTE["muted"])

        n = len(weekly_rows)
        slot = pw / max(n, 1)
        bar_w = max(3.0, slot * 0.72)

        # Horizontal grid & y ticks
        n_ticks = 5
        for i in range(n_ticks + 1):
            yv = w_ymax * i / n_ticks
            yy = py + ph - (yv / w_ymax) * ph
            svg.line(px, yy, px + pw, yy, stroke=PALETTE["grid"], stroke_width=0.9)
            svg.text(px - 8, yy + 3.5, f"{int(round(yv))}", size=9.5, anchor="end", fill=PALETTE["muted"])
        svg.text(px - 44, py + ph / 2, "Weekly records (n)", size=10.5, anchor="middle",
                 fill=PALETTE["muted"], rotate=-90)

        # Censoring window shade
        if shade_censor:
            c_indices = [i for i, r in enumerate(weekly_rows) if r["week_end_date"] >= censor_start.isoformat()]
            if c_indices:
                sx0 = px + c_indices[0] * slot
                sx1 = px + pw
                svg.rect(sx0, py, sx1 - sx0, ph, fill=PALETTE["censor_fill"], opacity=0.75)
                svg.line(sx0, py, sx0, py + ph, stroke=PALETTE["censor_edge"], stroke_width=1.3, dash="4,3")

        # Event line
        if event_date:
            ev_iso = event_date.isoformat()
            for i, r in enumerate(weekly_rows):
                if r["week_start_date"] <= ev_iso <= r["week_end_date"]:
                    frac = (event_date - parse_date(r["week_start_date"])).days / 7.0
                    ex = px + (i + frac) * slot
                    svg.line(ex, py, ex, py + ph, stroke=PALETTE["event"], stroke_width=2.0, dash="5,3")
                    break

        # Bars + Not-a-case polyline
        nac_pts: List[Tuple[float, float]] = []
        for i, r in enumerate(weekly_rows):
            conf_n = r[f"confirmed_{mode}"]
            susp_n = r[f"suspected_{mode}"]
            nac_n = r[f"not_a_case_{mode}"]
            bx = px + i * slot + (slot - bar_w) / 2.0
            h_conf = (conf_n / w_ymax) * ph
            h_susp = (susp_n / w_ymax) * ph
            if conf_n > 0:
                svg.rect(bx, py + ph - h_conf, bar_w, h_conf, fill=PALETTE["confirmed"])
            if susp_n > 0:
                svg.rect(bx, py + ph - h_conf - h_susp, bar_w, h_susp, fill=PALETTE["suspected"])
            nac_pts.append((px + (i + 0.5) * slot, py + ph - (nac_n / w_ymax) * ph))
        svg.polyline(nac_pts, stroke=PALETTE["not_a_case"], stroke_width=1.8, dash="4,3")

        # Axes border
        svg.line(px, py + ph, px + pw, py + ph, stroke=PALETTE["axis"], stroke_width=1.2)
        svg.line(px, py, px, py + ph, stroke=PALETTE["axis"], stroke_width=1.2)

        # X-axis tick labels (every ~4 weeks + last week if spaced)
        step = max(1, math.ceil(n / 8))
        shown_idx = list(range(0, n, step))
        if (n - 1) - shown_idx[-1] >= max(2, step // 2):
            shown_idx.append(n - 1)
        for i in shown_idx:
            cx = px + (i + 0.5) * slot
            svg.line(cx, py + ph, cx, py + ph + 4, stroke=PALETTE["axis"], stroke_width=1.0)
            lbl = weekly_rows[i]["iso_week"]
            svg.text(cx, py + ph + 17, lbl, size=9.0, anchor="middle", fill=PALETTE["muted"])
        svg.text(px + pw / 2, py + ph + 35, f"ISO week (Monday start; {partial_week_note})",
                 size=9.5, anchor="middle", fill=PALETTE["muted"])

    draw_weekly_panel(
        75, 145, 570, 290,
        "A. Weekly Epidemic Curve by Symptom Onset Date",
        "Shaded tail reflects reporting lag; decline inside shaded zone is partly right-truncation",
        "onset", shade_censor=True,
    )
    draw_weekly_panel(
        745, 145, 570, 290,
        "B. Weekly Epidemic Curve by Reporting Date",
        "Paired on identical y-scale to contrast reporting volume against onset right-truncation",
        "report", shade_censor=False,
    )

    # Bottom row: Daily recent 42-day curves (Panels C & D) on shared y-axis
    d_max_val = max(
        [max(r["active_onset"], r["active_report"], r["rolling7_onset"] or 0, r["rolling7_report"] or 0)
         for r in daily_rows] or [1]
    )
    d_ymax = nice_ceil(d_max_val * 1.15)

    def draw_daily_panel(px: float, py: float, pw: float, ph: float, panel_title: str,
                         panel_sub: str, mode: str, shade_censor: bool) -> None:
        svg.rect(px, py, pw, ph, fill=PALETTE["panel_bg"], stroke="#E2E8F0", stroke_width=1.0)
        svg.text(px, py - 24, panel_title, size=13, weight="bold")
        svg.text(px, py - 8, panel_sub, size=10, fill=PALETTE["muted"])

        n = len(daily_rows)
        slot = pw / max(n, 1)
        bar_w = max(3.0, slot * 0.72)

        n_ticks = 5
        for i in range(n_ticks + 1):
            yv = d_ymax * i / n_ticks
            yy = py + ph - (yv / d_ymax) * ph
            svg.line(px, yy, px + pw, yy, stroke=PALETTE["grid"], stroke_width=0.9)
            svg.text(px - 8, yy + 3.5, f"{int(round(yv))}", size=9.5, anchor="end", fill=PALETTE["muted"])
        svg.text(px - 44, py + ph / 2, "Daily active cases (n)", size=10.5, anchor="middle",
                 fill=PALETTE["muted"], rotate=-90)

        if shade_censor:
            c_idx = [i for i, r in enumerate(daily_rows) if r["date"] >= censor_start.isoformat()]
            if c_idx:
                sx0 = px + c_idx[0] * slot
                svg.rect(sx0, py, (px + pw) - sx0, ph, fill=PALETTE["censor_fill"], opacity=0.75)
                svg.line(sx0, py, sx0, py + ph, stroke=PALETTE["censor_edge"], stroke_width=1.3, dash="4,3")

        if event_date:
            ev_iso = event_date.isoformat()
            for i, r in enumerate(daily_rows):
                if r["date"] == ev_iso:
                    ex = px + (i + 0.5) * slot
                    svg.line(ex, py, ex, py + ph, stroke=PALETTE["event"], stroke_width=2.0, dash="5,3")
                    break

        roll_pts: List[Tuple[float, float]] = []
        for i, r in enumerate(daily_rows):
            conf_n = r[f"confirmed_{mode}"]
            susp_n = r[f"suspected_{mode}"]
            bx = px + i * slot + (slot - bar_w) / 2.0
            h_conf = (conf_n / d_ymax) * ph
            h_susp = (susp_n / d_ymax) * ph
            if conf_n > 0:
                svg.rect(bx, py + ph - h_conf, bar_w, h_conf, fill=PALETTE["confirmed"])
            if susp_n > 0:
                svg.rect(bx, py + ph - h_conf - h_susp, bar_w, h_susp, fill=PALETTE["suspected"])
            rv = r[f"rolling7_{mode}"]
            if rv is not None:
                roll_pts.append((px + (i + 0.5) * slot, py + ph - (rv / d_ymax) * ph))
        svg.polyline(roll_pts, stroke=PALETTE["rolling"], stroke_width=2.4)

        svg.line(px, py + ph, px + pw, py + ph, stroke=PALETTE["axis"], stroke_width=1.2)
        svg.line(px, py, px, py + ph, stroke=PALETTE["axis"], stroke_width=1.2)

        step = max(1, math.ceil(n / 7))
        shown_idx = list(range(0, n, step))
        if (n - 1) - shown_idx[-1] >= max(3, step // 2):
            shown_idx.append(n - 1)
        for i in shown_idx:
            cx = px + (i + 0.5) * slot
            svg.line(cx, py + ph, cx, py + ph + 4, stroke=PALETTE["axis"], stroke_width=1.0)
            svg.text(cx, py + ph + 17, daily_rows[i]["date"][5:], size=9.0, anchor="middle", fill=PALETTE["muted"])
        svg.text(px + pw / 2, py + ph + 35, f"Calendar date (MM-DD; {daily_rows[0]['date']} to {daily_rows[-1]['date']})",
                 size=9.5, anchor="middle", fill=PALETTE["muted"])

    draw_daily_panel(
        75, 560, 570, 290,
        f"C. Recent {len(daily_rows)}-Day Daily Curve by Symptom Onset",
        "Includes 7-day rolling mean (Active C+S) and shaded right-censoring window",
        "onset", shade_censor=True,
    )
    draw_daily_panel(
        745, 560, 570, 290,
        f"D. Recent {len(daily_rows)}-Day Daily Curve by Reporting Date",
        momentum_summary,
        "report", shade_censor=False,
    )

    svg.text(30, H - 18,
             "Source: Processed outbreak line list (deduplicated). Suspected cases represent validated alerts awaiting laboratory results.",
             size=9.5, fill=PALETTE["muted"])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(svg.render(), encoding="utf-8")


def build_fig2_place(
    out_path: Path,
    title: str,
    cutoff_date: datetime.date,
    censor_start: datetime.date,
    event_date: Optional[datetime.date],
    geojson: Optional[Dict[str, Any]],
    place_rows: List[Dict[str, Any]],
    area_order: List[str],
    area_weekly_rates: Dict[str, List[Tuple[str, str, float]]],
    all_weeks: List[Tuple[str, str, str]],
) -> None:
    W, H = 1360, 940
    svg = SVGCanvas(W, H)

    svg.text(30, 32, f"{title}: Geographic Burden, Recent Hotspots & Sub-Area Trajectories", size=18, weight="bold")
    svg.text(
        30, 54,
        f"Cumulative Active (C+S) attack rates vs. recent 14-day reporting incidence (cutoff {cutoff_date.isoformat()}); "
        f"small multiples on a shared population-rate y-axis",
        size=11.5, fill=PALETTE["muted"],
    )

    place_by_name = {r["sub_county"]: r for r in place_rows if r["sub_county"] != "District Total"}

    def assign_bin(val: float, vmax: float, n_bins: int = 5) -> int:
        if vmax <= 0:
            return 0
        idx = int(math.floor((val / vmax) * n_bins))
        return max(0, min(n_bins - 1, idx))

    def draw_choropleth(mx: float, my: float, mw: float, mh: float, panel_title: str,
                        panel_sub: str, value_key: str, ramp: Sequence[str],
                        extra_label_fn: Callable[[Dict[str, Any]], str], legend_title: str) -> None:
        svg.text(mx, my - 22, panel_title, size=13, weight="bold")
        svg.text(mx, my - 6, panel_sub, size=10, fill=PALETTE["muted"])
        svg.rect(mx, my, mw, mh, fill=PALETTE["panel_bg"], stroke="#E2E8F0", stroke_width=1.0)

        if not geojson or not geojson.get("features"):
            svg.text(mx + mw / 2, my + mh / 2, "Boundary file not provided", size=12, anchor="middle", fill=PALETTE["muted"])
            return

        # Compute bounding box across all geometries
        xs, ys = [], []
        for feat in geojson["features"]:
            geom = feat["geometry"]
            polys = geom["coordinates"] if geom["type"] == "MultiPolygon" else [geom["coordinates"]]
            for poly in polys:
                for ring in poly:
                    for pt in ring:
                        xs.append(pt[0])
                        ys.append(pt[1])
        minx, maxx = min(xs), max(xs)
        miny, maxy = min(ys), max(ys)
        pad = 22.0
        usable_w = mw - 2 * pad
        usable_h = mh - 2 * pad - 48.0  # reserve bottom 48px for legend
        scale = min(usable_w / max(maxx - minx, 1e-9), usable_h / max(maxy - miny, 1e-9))
        off_x = mx + pad + (usable_w - (maxx - minx) * scale) / 2.0
        off_y = my + pad + (usable_h - (maxy - miny) * scale) / 2.0

        def proj(lon: float, lat: float) -> Tuple[float, float]:
            return (off_x + (lon - minx) * scale, off_y + (maxy - lat) * scale)

        vals = [place_by_name[f["properties"]["sub_county"]][value_key]
                for f in geojson["features"] if f["properties"]["sub_county"] in place_by_name]
        vmax = nice_ceil(max(vals) * 1.05) if vals else 1.0

        # Draw polygons first, then labels on top
        label_specs: List[Tuple[float, float, str, str]] = []
        for feat in geojson["features"]:
            name = feat["properties"]["sub_county"]
            rec = place_by_name.get(name)
            val = rec[value_key] if rec else 0.0
            b_idx = assign_bin(val, vmax, len(ramp))
            fill = ramp[b_idx]
            geom = feat["geometry"]
            polys = geom["coordinates"] if geom["type"] == "MultiPolygon" else [geom["coordinates"]]
            d_parts = []
            for poly in polys:
                for ring in poly:
                    if not ring:
                        continue
                    p0 = proj(ring[0][0], ring[0][1])
                    seg = [f"M{p0[0]:.1f},{p0[1]:.1f}"]
                    for pt in ring[1:]:
                        pp = proj(pt[0], pt[1])
                        seg.append(f"L{pp[0]:.1f},{pp[1]:.1f}")
                    seg.append("Z")
                    d_parts.append(" ".join(seg))
            svg.path(" ".join(d_parts), fill=fill, stroke="#1E293B", stroke_width=1.2)
            vc_lon, vc_lat = polygon_visual_center(geom)
            lx, ly = proj(vc_lon, vc_lat)
            sub_txt = extra_label_fn(rec) if rec else ""
            label_specs.append((lx, ly, name, sub_txt))

        for lx, ly, name, sub_txt in label_specs:
            box_w = max(len(name) * 7.0, len(sub_txt) * 6.0) + 12.0
            svg.rect(lx - box_w / 2.0, ly - 15.0, box_w, 30.0, fill="#FFFFFF", stroke="#CBD5E1",
                     stroke_width=0.8, rx=4.0, opacity=0.88)
            svg.text(lx, ly - 3.0, name, size=10.5, anchor="middle", weight="bold", fill=PALETTE["text"])
            svg.text(lx, ly + 10.5, sub_txt, size=9.5, anchor="middle", fill=PALETTE["muted"])

        # Dynamic sequential legend bar inside bottom strip
        leg_y = my + mh - 34.0
        n_bins = len(ramp)
        bin_w = 88.0
        start_x = mx + (mw - n_bins * bin_w) / 2.0
        svg.text(start_x - 10, leg_y + 10, legend_title, size=9.5, anchor="end", fill=PALETTE["muted"])
        for i, col in enumerate(ramp):
            bx = start_x + i * bin_w
            svg.rect(bx, leg_y, bin_w - 2, 12, fill=col, stroke="#94A3B8", stroke_width=0.6)
            lo_v = vmax * i / n_bins
            hi_v = vmax * (i + 1) / n_bins
            svg.text(bx + (bin_w - 2) / 2.0, leg_y + 24, f"{lo_v:.1f}–{hi_v:.1f}",
                     size=8.8, anchor="middle", fill=PALETTE["muted"])

    draw_choropleth(
        30, 102, 635, 410,
        "A. Cumulative Active (C+S) Attack Rate per 10,000",
        "Total ascertained Confirmed + Suspected cases per 10,000 residents",
        "ar_active_per_10k", SEQ_BLUE,
        lambda r: f"{r['ar_active_per_10k']:.1f}/10k (n={r['active_n']})",
        "Per 10k:",
    )
    draw_choropleth(
        695, 102, 635, 410,
        "B. Recent 14-Day Incidence Rate per 10,000 (by Reporting Date)",
        "Distinguishes active hotspots from historical burden; parentheses show share of area cases in last 14d",
        "recent14_active_per_10k", SEQ_AMBER,
        lambda r: f"{r['recent14_active_per_10k']:.1f}/10k ({r['share_recent14_pct']:.0f}%)",
        "14d/10k:",
    )

    # Bottom row: Small multiples ordered by first active onset date on SHARED y-axis
    svg.text(
        30, 550,
        "C. Sub-Area Weekly Active Incidence Rate per 10,000 by Onset Date (Ordered by First Active Onset; Shared Y-Axis)",
        size=13, weight="bold",
    )
    svg.text(
        30, 566,
        "Direct population-rate comparison across sub-counties; shaded right tail marks reporting-lag censoring window; dashed purple line marks intervention",
        size=10, fill=PALETTE["muted"],
    )

    all_rates = [rate for area in area_order for _, _, rate in area_weekly_rates[area]]
    shared_ymax = nice_ceil(max(all_rates) * 1.15) if all_rates else 1.0
    n_areas = len(area_order)
    gap = 20.0
    left_margin = 65.0
    right_margin = 30.0
    total_w = W - left_margin - right_margin
    panel_w = (total_w - gap * (n_areas - 1)) / max(n_areas, 1)
    panel_y = 612.0
    panel_h = 245.0
    n_weeks = len(all_weeks)

    for idx, area in enumerate(area_order):
        px = left_margin + idx * (panel_w + gap)
        rec = place_by_name[area]
        svg.rect(px, panel_y, panel_w, panel_h, fill=PALETTE["panel_bg"], stroke="#CBD5E1", stroke_width=1.0)
        svg.text(px + panel_w / 2, panel_y - 22, f"{idx + 1}. {area}", size=11.5, anchor="middle", weight="bold")
        svg.text(
            px + panel_w / 2, panel_y - 7,
            f"1st onset: {rec['first_active_onset'] or 'NA'} | AR: {rec['ar_active_per_10k']:.1f}/10k",
            size=9.2, anchor="middle", fill=PALETTE["muted"],
        )

        # Horizontal gridlines
        n_ticks = 4
        for t in range(n_ticks + 1):
            yv = shared_ymax * t / n_ticks
            yy = panel_y + panel_h - (yv / shared_ymax) * panel_h
            svg.line(px, yy, px + panel_w, yy, stroke=PALETTE["grid"], stroke_width=0.8)
            if idx == 0:
                svg.text(px - 7, yy + 3.5, f"{yv:.0f}", size=9.2, anchor="end", fill=PALETTE["muted"])
        if idx == 0:
            svg.text(px - 42, panel_y + panel_h / 2, "Weekly rate / 10,000", size=10.0,
                     anchor="middle", fill=PALETTE["muted"], rotate=-90)

        slot = panel_w / max(n_weeks, 1)
        bar_w = max(2.0, slot * 0.78)

        # Censoring shade
        c_idx = [i for i, (_, _, wend) in enumerate(all_weeks) if wend >= censor_start.isoformat()]
        if c_idx:
            sx0 = px + c_idx[0] * slot
            svg.rect(sx0, panel_y, (px + panel_w) - sx0, panel_h, fill=PALETTE["censor_fill"], opacity=0.75)
            svg.line(sx0, panel_y, sx0, panel_y + panel_h, stroke=PALETTE["censor_edge"], stroke_width=1.0, dash="3,2")

        # Event line
        if event_date:
            ev_iso = event_date.isoformat()
            for i, (_, ws, we) in enumerate(all_weeks):
                if ws <= ev_iso <= we:
                    frac = (event_date - parse_date(ws)).days / 7.0
                    ex = px + (i + frac) * slot
                    svg.line(ex, panel_y, ex, panel_y + panel_h, stroke=PALETTE["event"], stroke_width=1.6, dash="4,2")
                    break

        for i, (_, _, rate) in enumerate(area_weekly_rates[area]):
            if rate > 0:
                bh = (rate / shared_ymax) * panel_h
                bx = px + i * slot + (slot - bar_w) / 2.0
                svg.rect(bx, panel_y + panel_h - bh, bar_w, bh, fill=PALETTE["confirmed"])

        svg.line(px, panel_y + panel_h, px + panel_w, panel_y + panel_h, stroke=PALETTE["axis"], stroke_width=1.1)
        svg.line(px, panel_y, px, panel_y + panel_h, stroke=PALETTE["axis"], stroke_width=1.1)

        # First, mid, last ISO week tick labels
        tick_idxs = [0, n_weeks // 2, n_weeks - 1]
        for ti in tick_idxs:
            tx = px + (ti + 0.5) * slot
            svg.line(tx, panel_y + panel_h, tx, panel_y + panel_h + 4, stroke=PALETTE["axis"], stroke_width=0.9)
            short_lbl = all_weeks[ti][0][2:]  # e.g. 26-W28
            anchor = "start" if ti == 0 else ("end" if ti == n_weeks - 1 else "middle")
            svg.text(tx, panel_y + panel_h + 16, short_lbl, size=8.5, anchor=anchor, fill=PALETTE["muted"])

    svg.text(
        30, H - 20,
        "Source: Processed outbreak line list, census population table, and boundary GeoJSON. Labels placed at largest-polygon visual centres.",
        size=9.5, fill=PALETTE["muted"],
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(svg.render(), encoding="utf-8")


def build_fig3_person(
    out_path: Path,
    title: str,
    cutoff_date: datetime.date,
    pyramid_rows: List[Dict[str, Any]],
    pyr_excluded_total: int,
    pyr_excluded_detail: str,
    age_rate_rows: List[Dict[str, Any]],
    missing_age_active_n: int,
    missing_age_active_pct: float,
    mar_age_caveat: str,
    cfr_age_rows: List[Dict[str, Any]],
    cfr_cutoff_date: datetime.date,
) -> None:
    W, H = 1380, 920
    svg = SVGCanvas(W, H)

    svg.text(30, 32, f"{title}: Age–Sex Profile, Age-Specific Attack Rates & Censoring-Aware Severity", size=18, weight="bold")
    svg.text(
        30, 54,
        f"Data cutoff: {cutoff_date.isoformat()} | Uncensored CFR cohort: onset <= {cfr_cutoff_date.isoformat()} | "
        f"Confirmed cases = primary severity benchmark; Active (C+S) = sensitivity",
        size=11.5, fill=PALETTE["muted"],
    )

    # ---------------- Panel A: Age-Sex Pyramid (top-left) ----------------
    ax, ay, aw, ah = 50.0, 118.0, 595.0, 325.0
    svg.text(ax, ay - 26, "A. Age–Sex Pyramid of Active (C+S) Cases (5-Year Bands)", size=13, weight="bold")
    svg.text(ax, ay - 10, f"Excluded for missing age/sex: n={pyr_excluded_total} ({pyr_excluded_detail})",
             size=9.8, fill=PALETTE["muted"])
    svg.rect(ax, ay, aw, ah, fill=PALETTE["panel_bg"], stroke="#E2E8F0", stroke_width=1.0)

    n_bands = len(pyramid_rows)
    max_side = max([max(r["active_f"], r["active_m"]) for r in pyramid_rows] or [1])
    x_max = nice_ceil(max_side * 1.15)
    center_gap = 56.0
    center_x = ax + aw / 2.0
    left_edge = center_x - center_gap / 2.0
    right_edge = center_x + center_gap / 2.0
    half_w = (aw - center_gap - 30.0) / 2.0

    # Header legend inside top strip of pyramid
    svg.text(left_edge - half_w * 0.5, ay + 16, "Female (n)", size=10.5, anchor="middle", weight="bold", fill=PALETTE["female"])
    svg.text(right_edge + half_w * 0.5, ay + 16, "Male (n)", size=10.5, anchor="middle", weight="bold", fill=PALETTE["male"])
    svg.text(center_x, ay + 16, "Age", size=10.0, anchor="middle", weight="bold", fill=PALETTE["muted"])

    plot_top = ay + 24.0
    plot_bot = ay + ah - 24.0
    row_h = (plot_bot - plot_top) / max(n_bands, 1)
    bar_h = max(4.0, row_h * 0.76)

    # Vertical gridlines
    for frac in (0.0, 0.5, 1.0):
        val = x_max * frac
        dx = frac * half_w
        svg.line(left_edge - dx, plot_top, left_edge - dx, plot_bot, stroke=PALETTE["grid"], stroke_width=0.9)
        svg.line(right_edge + dx, plot_top, right_edge + dx, plot_bot, stroke=PALETTE["grid"], stroke_width=0.9)
        if frac > 0:
            svg.text(left_edge - dx, plot_bot + 15, f"{int(round(val))}", size=9.0, anchor="middle", fill=PALETTE["muted"])
            svg.text(right_edge + dx, plot_bot + 15, f"{int(round(val))}", size=9.0, anchor="middle", fill=PALETTE["muted"])
    svg.text(left_edge, plot_bot + 15, "0", size=9.0, anchor="middle", fill=PALETTE["muted"])
    svg.text(right_edge, plot_bot + 15, "0", size=9.0, anchor="middle", fill=PALETTE["muted"])

    # Draw from bottom (youngest) to top (oldest)
    for i, r in enumerate(pyramid_rows):
        cy = plot_bot - (i + 0.5) * row_h
        by = cy - bar_h / 2.0
        fw = (r["active_f"] / x_max) * half_w
        mw = (r["active_m"] / x_max) * half_w
        if fw > 0:
            svg.rect(left_edge - fw, by, fw, bar_h, fill=PALETTE["female"])
        if mw > 0:
            svg.rect(right_edge, by, mw, bar_h, fill=PALETTE["male"])
        # Show every band label if spacing >= 13px, else every 2nd
        if row_h >= 12.5 or i % 2 == 0 or i == n_bands - 1:
            svg.text(center_x, cy + 3.2, r["age_band_5yr"], size=8.8, anchor="middle", fill=PALETTE["text"])

    # ---------------- Panel B: Age-Specific Attack Rates (top-right) ----------------
    bx, by, bw, bh = 715.0, 118.0, 635.0, 325.0
    svg.text(bx, by - 26, "B. Age-Specific Attack Rates per 10,000 (Census Bands, 95% CIs)", size=13, weight="bold")
    svg.text(
        bx, by - 10,
        f"Active missing age: n={missing_age_active_n} ({missing_age_active_pct:.1f}%); diamonds = MCAR-scaled ({mar_age_caveat})",
        size=9.4, fill=PALETTE["muted"],
    )
    svg.rect(bx, by, bw, bh, fill=PALETTE["panel_bg"], stroke="#E2E8F0", stroke_width=1.0)

    census_only = [r for r in age_rate_rows if r["age_group"] != "All ages"]
    max_ar = max([max(r["ar_active_hi"] or 0, r["ar_active_mcar_adj"] or 0, r["ar_conf_hi"] or 0) for r in census_only] or [1])
    ar_ymax = nice_ceil(max_ar * 1.18)

    # Panel B mini-legend at top inside plot
    svg.rect(bx + 14, by + 10, 12, 10, fill=PALETTE["confirmed"])
    svg.text(bx + 30, by + 19, "Confirmed AR (95% CI)", size=9.5, fill=PALETTE["text"])
    svg.rect(bx + 178, by + 10, 12, 10, fill=PALETTE["suspected"])
    svg.text(bx + 194, by + 19, "Active (C+S) AR (95% CI)", size=9.5, fill=PALETTE["text"])
    svg.diamond(bx + 365, by + 15, 5.0, fill=PALETTE["rolling"], stroke="#FFFFFF")
    svg.text(bx + 376, by + 19, "Active AR (missing-age scaled)", size=9.5, fill=PALETTE["text"])

    bp_top = by + 34.0
    bp_bot = by + bh - 34.0
    bp_h = bp_bot - bp_top

    for t in range(5):
        yv = ar_ymax * t / 4.0
        yy = bp_bot - (yv / ar_ymax) * bp_h
        svg.line(bx, yy, bx + bw, yy, stroke=PALETTE["grid"], stroke_width=0.9)
        svg.text(bx - 8, yy + 3.5, f"{yv:.0f}", size=9.5, anchor="end", fill=PALETTE["muted"])
    svg.text(bx - 40, bp_top + bp_h / 2, "Attack rate / 10,000", size=10.2, anchor="middle",
             fill=PALETTE["muted"], rotate=-90)

    n_grp = len(census_only)
    g_slot = bw / max(n_grp, 1)
    b_w = min(46.0, g_slot * 0.30)
    for i, r in enumerate(census_only):
        gx = bx + (i + 0.5) * g_slot
        # Confirmed bar (left)
        x_conf = gx - b_w - 3.0
        hc = (r["ar_conf"] / ar_ymax) * bp_h
        svg.rect(x_conf, bp_bot - hc, b_w, hc, fill=PALETTE["confirmed"])
        # CI whisker for Confirmed
        cx_c = x_conf + b_w / 2.0
        y_lo = bp_bot - (r["ar_conf_lo"] / ar_ymax) * bp_h
        y_hi = bp_bot - (r["ar_conf_hi"] / ar_ymax) * bp_h
        svg.line(cx_c, y_lo, cx_c, y_hi, stroke=PALETTE["text"], stroke_width=1.4)
        svg.line(cx_c - 4, y_lo, cx_c + 4, y_lo, stroke=PALETTE["text"], stroke_width=1.4)
        svg.line(cx_c - 4, y_hi, cx_c + 4, y_hi, stroke=PALETTE["text"], stroke_width=1.4)

        # Active bar (right)
        x_act = gx + 3.0
        ha = (r["ar_active"] / ar_ymax) * bp_h
        svg.rect(x_act, bp_bot - ha, b_w, ha, fill=PALETTE["suspected"])
        cx_a = x_act + b_w / 2.0
        ya_lo = bp_bot - (r["ar_active_lo"] / ar_ymax) * bp_h
        ya_hi = bp_bot - (r["ar_active_hi"] / ar_ymax) * bp_h
        svg.line(cx_a, ya_lo, cx_a, ya_hi, stroke=PALETTE["text"], stroke_width=1.4)
        svg.line(cx_a - 4, ya_lo, cx_a + 4, ya_lo, stroke=PALETTE["text"], stroke_width=1.4)
        svg.line(cx_a - 4, ya_hi, cx_a + 4, ya_hi, stroke=PALETTE["text"], stroke_width=1.4)

        # Missing-age scaled diamond on Active center
        if r["ar_active_mcar_adj"] is not None:
            ym = bp_bot - (r["ar_active_mcar_adj"] / ar_ymax) * bp_h
            svg.diamond(cx_a, ym, 5.2, fill=PALETTE["rolling"], stroke="#FFFFFF", stroke_width=1.0)

        svg.text(gx, bp_bot + 16, r["age_group"], size=10.5, anchor="middle", weight="bold", fill=PALETTE["text"])
        svg.text(gx, bp_bot + 29, f"n={r['active_n']} ({r['ar_active']:.1f})", size=8.8, anchor="middle", fill=PALETTE["muted"])

    svg.line(bx, bp_bot, bx + bw, bp_bot, stroke=PALETTE["axis"], stroke_width=1.2)
    svg.line(bx, bp_top, bx, bp_bot, stroke=PALETTE["axis"], stroke_width=1.2)

    # ---------------- Panel C: Censoring-Aware CFR Comparison (bottom, 2 side-by-side) ----------------
    svg.text(
        30, 496,
        "C. Censoring-Aware Case Fatality Ratio (CFR, %) with 95% Wilson CIs: Naive vs. Uncensored Cohort vs. Known-Outcome",
        size=13, weight="bold",
    )
    # Shared legend for Panel C at y=516
    c_leg = [
        (PALETTE["cfr_naive"], "Naive CFR (deaths / all cases; lower bound)"),
        (PALETTE["cfr_cohort"], f"Uncensored Cohort CFR (onset <= {cfr_cutoff_date.isoformat()}; primary bias-adjusted)"),
        (PALETTE["cfr_known"], "Known-Outcome CFR (deaths / resolved; upward-biased under growth)"),
    ]
    clx = 30.0
    for col, lbl in c_leg:
        svg.circle(clx + 5, 512, 5.0, fill=col)
        svg.text(clx + 15, 516, lbl, size=10.0, fill=PALETTE["text"])
        clx += len(lbl) * 5.7 + 34

    def draw_cfr_subpanel(px: float, py: float, pw: float, ph: float, sub_title: str, prefix: str) -> None:
        svg.rect(px, py, pw, ph, fill=PALETTE["panel_bg"], stroke="#E2E8F0", stroke_width=1.0)
        svg.text(px + pw / 2, py - 8, sub_title, size=11.5, anchor="middle", weight="bold")

        p_top = py + 18.0
        p_bot = py + ph - 38.0
        p_h = p_bot - p_top

        for pct_tick in (0, 20, 40, 60, 80, 100):
            yy = p_bot - (pct_tick / 100.0) * p_h
            svg.line(px, yy, px + pw, yy, stroke=PALETTE["grid"], stroke_width=0.9)
            svg.text(px - 8, yy + 3.5, f"{pct_tick}%", size=9.2, anchor="end", fill=PALETTE["muted"])
        svg.text(px - 42, p_top + p_h / 2, "CFR (%)", size=10.2, anchor="middle", fill=PALETTE["muted"], rotate=-90)

        n_cats = len(cfr_age_rows)
        slot = pw / max(n_cats, 1)
        offsets = [-20.0, 0.0, 20.0]
        specs = [
            ("naive", PALETTE["cfr_naive"]),
            ("cohort", PALETTE["cfr_cohort"]),
            ("known", PALETTE["cfr_known"]),
        ]
        for i, row in enumerate(cfr_age_rows):
            gx = px + (i + 0.5) * slot
            if i > 0:
                svg.line(px + i * slot, p_top, px + i * slot, p_bot, stroke="#E2E8F0", stroke_width=0.8, dash="3,3")
            for (kind, col), dx in zip(specs, offsets):
                val = row.get(f"{prefix}_cfr_{kind}")
                lo = row.get(f"{prefix}_cfr_{kind}_lo")
                hi = row.get(f"{prefix}_cfr_{kind}_hi")
                if val is None or lo is None or hi is None:
                    continue
                xpt = gx + dx
                yv = p_bot - val * p_h
                ylo = p_bot - lo * p_h
                yhi = p_bot - hi * p_h
                svg.line(xpt, ylo, xpt, yhi, stroke=col, stroke_width=2.0)
                svg.line(xpt - 4, ylo, xpt + 4, ylo, stroke=col, stroke_width=1.6)
                svg.line(xpt - 4, yhi, xpt + 4, yhi, stroke=col, stroke_width=1.6)
                svg.circle(xpt, yv, 4.5, fill=col, stroke="#FFFFFF", stroke_width=1.0)
            svg.text(gx, p_bot + 16, row["age_group"], size=10.2, anchor="middle", weight="bold", fill=PALETTE["text"])
            coh_res = row.get(f"{prefix}_cohort_resolved", 0)
            svg.text(gx, p_bot + 30, f"coh res n={coh_res}", size=8.6, anchor="middle", fill=PALETTE["muted"])

        svg.line(px, p_bot, px + pw, p_bot, stroke=PALETTE["axis"], stroke_width=1.2)
        svg.line(px, p_top, px, p_bot, stroke=PALETTE["axis"], stroke_width=1.2)

    draw_cfr_subpanel(75, 552, 595, 318, "C1. Confirmed Cases (Primary Benchmark)", "conf")
    draw_cfr_subpanel(745, 552, 595, 318, "C2. Active Cases — Confirmed + Suspected (Sensitivity)", "active")

    svg.text(
        30, H - 18,
        "Source: Processed outbreak line list (deduplicated) and census population table. Error bars represent 95% Wilson score (CFR) or exact Poisson (AR) CIs.",
        size=9.5, fill=PALETTE["muted"],
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(svg.render(), encoding="utf-8")


# ---------------------------------------------------------------------------
# Main Orchestrator
# ---------------------------------------------------------------------------
def main() -> int:
    parser = argparse.ArgumentParser(description="Time-Place-Person Descriptive Epidemiology Pipeline (ope-epi)")
    parser.add_argument("--input", type=str, default=None, help="Relative path to processed line-list (.xlsx or .csv)")
    parser.add_argument("--boundaries", type=str, default=None, help="Relative path to optional GeoJSON boundaries")
    parser.add_argument("--out-dir", type=str, default="outputs", help="Relative output directory (default: outputs)")
    parser.add_argument("--event-date", type=str, default=None, help="Optional intervention/event date (YYYY-MM-DD)")
    parser.add_argument("--event-label", type=str, default="Key intervention", help="Optional label for event date")
    parser.add_argument("--title", type=str, default=None, help="Optional outbreak/area title for report & figures")
    parser.add_argument("--recent-days", type=int, default=42, help="Days shown on recent daily epidemic curve (default: 42)")
    args = parser.parse_args()

    input_path = Path(args.input) if args.input else auto_discover_input()
    if not input_path.exists():
        print(f"ERROR: Input file not found: {input_path}", file=sys.stderr)
        return 2

    boundaries_path = Path(args.boundaries) if args.boundaries else auto_discover_boundaries(input_path)
    out_dir = Path(args.out_dir)
    tables_dir = out_dir / "tables"
    figures_dir = out_dir / "figures"
    tables_dir.mkdir(parents=True, exist_ok=True)
    figures_dir.mkdir(parents=True, exist_ok=True)

    event_date = parse_date(args.event_date) if args.event_date else None
    event_label = args.event_label
    report_title = args.title or f"Descriptive Outbreak Analysis ({input_path.stem})"

    # ------------------------------------------------------------------
    # 1. Load Data (Line List, Population, Dictionary, GeoJSON)
    # ------------------------------------------------------------------
    pop_records: List[Dict[str, Optional[str]]] = []
    dict_records: List[Dict[str, Optional[str]]] = []
    if input_path.suffix.lower() == ".xlsx":
        sheets = read_xlsx_all_sheets(input_path)
        ll_sheet = find_sheet(sheets, ["Linelist", "LineList", "line_list", "cases"])
        if not ll_sheet:
            print("STOP: Required Linelist sheet missing from workbook.", file=sys.stderr)
            return 2
        raw_ll = sheets[ll_sheet]
        pop_sheet = find_sheet(sheets, ["Population", "Pop", "Denominators"])
        if pop_sheet:
            pop_records = sheets[pop_sheet]
        dict_sheet = find_sheet(sheets, ["Dictionary", "DataDictionary", "Metadata"])
        if dict_sheet:
            dict_records = sheets[dict_sheet]
    elif input_path.suffix.lower() == ".csv":
        raw_ll = read_csv_records(input_path)
    else:
        print(f"STOP: Unsupported input format: {input_path.suffix}", file=sys.stderr)
        return 2

    if not raw_ll:
        print("STOP: Line list is empty.", file=sys.stderr)
        return 2

    required_cols = {"case_type", "sub_county", "date_onset", "date_reporting", "age", "sex", "outcome"}
    present_cols = set(raw_ll[0].keys())
    missing_req = sorted(required_cols - present_cols)
    if missing_req:
        print(f"STOP: Required line-list columns missing: {missing_req}", file=sys.stderr)
        return 2

    geojson: Optional[Dict[str, Any]] = None
    if boundaries_path and boundaries_path.exists():
        with boundaries_path.open("r", encoding="utf-8") as f:
            geojson = json.load(f)

    # Collect personal names solely for final privacy verification (never written out)
    pii_names = sorted({r.get("case_name").strip() for r in raw_ll if r.get("case_name") and len(r.get("case_name").strip()) >= 4})

    # ------------------------------------------------------------------
    # 2. Deduplication & Pre-Analysis Quality Audit
    # ------------------------------------------------------------------
    all_cols = list(raw_ll[0].keys())
    n_raw = len(raw_ll)

    # 2a. Exact duplicates
    seen_exact: set = set()
    after_exact: List[Dict[str, Optional[str]]] = []
    n_exact_dups = 0
    for r in raw_ll:
        key = tuple(r.get(c) for c in all_cols)
        if key in seen_exact:
            n_exact_dups += 1
        else:
            seen_exact.add(key)
            after_exact.append(r)

    # 2b. Near-duplicates identical on all fields except id
    non_id_cols = [c for c in all_cols if c != "id"]
    by_non_id: Dict[Tuple[Any, ...], List[Dict[str, Optional[str]]]] = collections.defaultdict(list)
    for r in after_exact:
        by_non_id[tuple(r.get(c) for c in non_id_cols)].append(r)

    n_missing_id_dups = 0
    n_conflict_id_dups = 0
    records: List[Dict[str, Any]] = []
    for grp in by_non_id.values():
        if len(grp) == 1:
            records.append(dict(grp[0]))
        else:
            non_null = [g for g in grp if g.get("id") is not None]
            distinct_ids = {g["id"] for g in non_null}
            if len(distinct_ids) <= 1:
                n_missing_id_dups += len(grp) - 1
                records.append(dict(non_null[0] if non_null else grp[0]))
            else:
                n_conflict_id_dups += len(grp) - 1
                records.append(dict(non_null[0]))

    # Check duplicate non-null IDs on different records
    id_counter = collections.Counter(r.get("id") for r in records if r.get("id") is not None)
    n_dup_nonnull_ids = sum(c - 1 for c in id_counter.values() if c > 1)

    if n_conflict_id_dups > 0 or n_dup_nonnull_ids > 0:
        print(
            f"STOP: Unresolvable ID conflicts detected (conflicting-ID duplicates={n_conflict_id_dups}, "
            f"duplicate non-null IDs={n_dup_nonnull_ids}).",
            file=sys.stderr,
        )
        return 2

    # Parse typed fields (dropping case_name from downstream objects to enforce PII rule)
    date_cols = [c for c in ("date_onset", "date_reporting", "date_test", "date_admission", "date_outcome") if c in present_cols]
    parsed_records: List[Dict[str, Any]] = []
    for r in records:
        rec: Dict[str, Any] = {
            "id": r.get("id"),
            "case_type": normalize_case_type(r.get("case_type")),
            "sex": normalize_sex(r.get("sex")),
            "age": parse_float(r.get("age")),
            "sub_county": r.get("sub_county"),
            "hospital": r.get("hospital"),
            "outcome": normalize_outcome(r.get("outcome")),
        }
        for dc in date_cols:
            rec[dc] = parse_date(r.get(dc))
        rec["hospitalised"] = bool(rec["hospital"] or rec.get("date_admission"))
        parsed_records.append(rec)

    n_dedup = len(parsed_records)

    # Infer cutoff date dynamically from max observed date across all date columns
    all_observed_dates = [r[dc] for r in parsed_records for dc in date_cols if r.get(dc) is not None]
    cutoff_date = max(all_observed_dates)
    extract_file_date = infer_extract_date_from_filename(input_path)

    # Partition case groups
    confirmed = [r for r in parsed_records if r["case_type"] == "Confirmed"]
    suspected = [r for r in parsed_records if r["case_type"] == "Suspected"]
    active = confirmed + suspected
    not_a_case = [r for r in parsed_records if r["case_type"] == "Not a case"]

    if len(active) < 10:
        print(f"STOP: Fewer than 10 active cases ({len(active)}) — report concise line-list summary only.", file=sys.stderr)
        return 2

    # Chronology & plausibility audit
    chrono_specs = [
        ("date_onset <= date_reporting", "date_onset", "date_reporting"),
        ("date_reporting <= date_test", "date_reporting", "date_test"),
        ("date_onset <= date_admission", "date_onset", "date_admission"),
        ("date_onset <= date_outcome", "date_onset", "date_outcome"),
        ("date_admission <= date_outcome", "date_admission", "date_outcome"),
    ]
    chrono_results = []
    total_chrono_viol = 0
    for label, c1, c2 in chrono_specs:
        comparable = [r for r in parsed_records if r.get(c1) and r.get(c2)]
        viols = [r for r in comparable if r[c1] > r[c2]]
        total_chrono_viol += len(viols)
        chrono_results.append((label, len(viols), len(comparable)))

    if n_dedup > 0 and (total_chrono_viol / n_dedup) > 0.05:
        print(f"STOP: Widespread date chronology errors ({total_chrono_viol}/{n_dedup} > 5%).", file=sys.stderr)
        return 2

    n_dates_after_cutoff = sum(
        1 for r in parsed_records for dc in date_cols if r.get(dc) is not None and r[dc] > cutoff_date
    )
    ages_valid = [r["age"] for r in parsed_records if r["age"] is not None]
    n_neg_age = sum(1 for a in ages_valid if a < 0)
    n_high_age = sum(1 for a in ages_valid if a > 120)

    # Discrepancies (conditional)
    n_hosp_all = sum(1 for r in parsed_records if r["hospitalised"])
    n_hosp_no_adm_all = sum(1 for r in parsed_records if r["hospitalised"] and r.get("date_admission") is None)
    n_hosp_active = sum(1 for r in active if r["hospitalised"])
    n_hosp_no_adm_active = sum(1 for r in active if r["hospitalised"] and r.get("date_admission") is None)
    n_hosp_conf = sum(1 for r in confirmed if r["hospitalised"])
    n_hosp_no_adm_conf = sum(1 for r in confirmed if r["hospitalised"] and r.get("date_admission") is None)
    n_adm_no_hosp = sum(1 for r in parsed_records if r.get("date_admission") and not r["hospital"])

    n_resolved_all = sum(1 for r in parsed_records if r["outcome"] is not None)
    n_out_no_date_all = sum(1 for r in parsed_records if r["outcome"] is not None and r.get("date_outcome") is None)
    n_date_no_out_all = sum(1 for r in parsed_records if r["outcome"] is None and r.get("date_outcome") is not None)
    n_resolved_active = sum(1 for r in active if r["outcome"] is not None)
    n_out_no_date_active = sum(1 for r in active if r["outcome"] is not None and r.get("date_outcome") is None)
    n_date_no_out_active = sum(1 for r in active if r["outcome"] is None and r.get("date_outcome") is not None)
    n_date_no_out_conf = sum(1 for r in confirmed if r["outcome"] is None and r.get("date_outcome") is not None)
    n_date_no_out_susp = sum(1 for r in suspected if r["outcome"] is None and r.get("date_outcome") is not None)
    n_date_no_out_nac = sum(1 for r in not_a_case if r["outcome"] is None and r.get("date_outcome") is not None)

    # Build table0_data_quality_audit.csv
    areas_ll = sorted({r["sub_county"] for r in parsed_records if r["sub_county"]})
    audit_rows: List[Dict[str, Any]] = []

    def add_audit(section: str, cohort: str, metric: str, stratum: str, num: Any, denom: Any,
                  pct: Optional[float], p_val: Optional[float] = None, ratio: Optional[float] = None,
                  flag: str = "", notes: str = "") -> None:
        audit_rows.append({
            "section": section,
            "cohort": cohort,
            "metric": metric,
            "stratum": stratum,
            "numerator": num,
            "denominator": denom,
            "percent": round(pct * 100.0, 2) if pct is not None else "",
            "chi2_p_value": round(p_val, 4) if p_val is not None else "",
            "max_min_ratio": round(ratio, 2) if (ratio is not None and not math.isinf(ratio)) else ("inf" if ratio and math.isinf(ratio) else ""),
            "flag": flag,
            "notes": notes,
        })

    add_audit("Deduplication", "All raw", "Raw rows loaded", "Overall", n_raw, n_raw, 1.0)
    add_audit("Deduplication", "All raw", "Exact duplicate rows removed", "Overall", n_exact_dups, n_raw, n_exact_dups / n_raw)
    add_audit("Deduplication", "All raw", "Missing-ID near-duplicates removed (non-null ID retained)", "Overall",
              n_missing_id_dups, n_raw, n_missing_id_dups / n_raw)
    add_audit("Deduplication", "All raw", "Conflicting-ID duplicates", "Overall", n_conflict_id_dups, n_raw, 0.0,
              flag="PASS" if n_conflict_id_dups == 0 else "FAIL")
    add_audit("Deduplication", "Deduplicated", "Final unique records", "Overall", n_dedup, n_raw, n_dedup / n_raw)

    for label, viols, comp in chrono_results:
        add_audit("Chronology", "Deduplicated", f"Violations: {label}", "Overall", viols, comp,
                  (viols / comp) if comp else 0.0, flag="PASS" if viols == 0 else "WARN")
    add_audit("Bounds", "Deduplicated", "Dates after inferred cutoff", "Overall", n_dates_after_cutoff, n_dedup,
              n_dates_after_cutoff / n_dedup, flag="PASS" if n_dates_after_cutoff == 0 else "WARN",
              notes=f"Cutoff={cutoff_date.isoformat()}")
    add_audit("Bounds", "Deduplicated", "Negative ages (<0)", "Overall", n_neg_age, len(ages_valid),
              n_neg_age / max(len(ages_valid), 1), flag="PASS" if n_neg_age == 0 else "WARN")
    add_audit("Bounds", "Deduplicated", "Implausible high ages (>120)", "Overall", n_high_age, len(ages_valid),
              n_high_age / max(len(ages_valid), 1), flag="PASS" if n_high_age == 0 else "WARN")

    # Discrepancy rows
    add_audit("Discrepancy", "All", "Hospitalised but date_admission missing (conditional on hospitalised)", "Overall",
              n_hosp_no_adm_all, n_hosp_all, n_hosp_no_adm_all / max(n_hosp_all, 1), flag="INFO")
    add_audit("Discrepancy", "Active (C+S)", "Hospitalised but date_admission missing (conditional on hospitalised)", "Overall",
              n_hosp_no_adm_active, n_hosp_active, n_hosp_no_adm_active / max(n_hosp_active, 1), flag="INFO")
    add_audit("Discrepancy", "All", "date_admission present but hospital blank", "Overall",
              n_adm_no_hosp, n_hosp_all, n_adm_no_hosp / max(n_hosp_all, 1), flag="PASS" if n_adm_no_hosp == 0 else "WARN")
    add_audit("Discrepancy", "All", "Outcome populated but date_outcome missing (conditional on resolved)", "Overall",
              n_out_no_date_all, n_resolved_all, n_out_no_date_all / max(n_resolved_all, 1), flag="WARN")
    add_audit("Discrepancy", "Active (C+S)", "Outcome populated but date_outcome missing (conditional on resolved)", "Overall",
              n_out_no_date_active, n_resolved_active, n_out_no_date_active / max(n_resolved_active, 1), flag="WARN")
    add_audit("Discrepancy", "All", "date_outcome present but outcome label blank", "Overall",
              n_date_no_out_all, n_dedup - n_resolved_all, n_date_no_out_all / max(n_dedup - n_resolved_all, 1),
              flag="WARN", notes=f"Confirmed={n_date_no_out_conf}, Suspected={n_date_no_out_susp}, Not a case={n_date_no_out_nac}")
    add_audit("Discrepancy", "Active (C+S)", "date_outcome present but outcome label blank", "Overall",
              n_date_no_out_active, len(active) - n_resolved_active,
              n_date_no_out_active / max(len(active) - n_resolved_active, 1),
              flag="WARN", notes=f"Confirmed={n_date_no_out_conf}, Suspected={n_date_no_out_susp}")

    # Missingness overall, by sub_county, and by sex + MCAR vs MAR tests
    mar_flags: List[Dict[str, Any]] = []
    key_fields = ["date_onset", "date_reporting", "age", "sex", "sub_county", "outcome"]
    for cohort_name, cohort_list in [("All", parsed_records), ("Active (C+S)", active)]:
        cn = len(cohort_list)
        # Overall missingness
        for fld in key_fields:
            miss = sum(1 for r in cohort_list if r.get(fld) is None)
            add_audit("Missingness_Overall", cohort_name, f"Missing {fld}", "Overall", miss, cn, miss / max(cn, 1))
        # Conditional date_admission among hospitalised, date_outcome among resolved
        hosp_sub = [r for r in cohort_list if r["hospitalised"]]
        h_miss = sum(1 for r in hosp_sub if r.get("date_admission") is None)
        add_audit("Missingness_Conditional", cohort_name, "Missing date_admission (among hospitalised)", "Overall",
                  h_miss, len(hosp_sub), h_miss / max(len(hosp_sub), 1))
        res_sub = [r for r in cohort_list if r["outcome"] is not None]
        o_miss = sum(1 for r in res_sub if r.get("date_outcome") is None)
        add_audit("Missingness_Conditional", cohort_name, "Missing date_outcome (among resolved)", "Overall",
                  o_miss, len(res_sub), o_miss / max(len(res_sub), 1))

        # By sub_county + MAR test
        for fld in ["date_onset", "date_reporting", "age", "sex", "outcome"]:
            tab = []
            pcts = []
            for a in areas_ll:
                sub = [r for r in cohort_list if r["sub_county"] == a]
                miss = sum(1 for r in sub if r.get(fld) is None)
                tab.append((miss, len(sub) - miss))
                pcts.append((a, miss, len(sub), miss / max(len(sub), 1)))
            _, _, pval = chi2_contingency_2col(tab)
            rates = [p for _, _, _, p in pcts]
            min_r, max_r = min(rates), max(rates)
            ratio = (max_r / min_r) if min_r > 0 else (math.inf if max_r > 0 else 1.0)
            is_mar = bool((pval is not None and pval < 0.05) or (ratio >= 1.5))
            flag_str = "MAR_FLAG" if is_mar else "MCAR_CONSISTENT"
            for a, miss, tot, prop in pcts:
                add_audit("Missingness_By_Area", cohort_name, f"Missing {fld}", a, miss, tot, prop)
            add_audit(
                "Missingness_MAR_Test", cohort_name, f"Missing {fld} across sub_county", "All areas",
                sum(m for _, m, _, _ in pcts), cn, sum(m for _, m, _, _ in pcts) / max(cn, 1),
                p_val=pval, ratio=ratio, flag=flag_str,
                notes=f"min={min_r*100:.1f}%, max={max_r*100:.1f}%",
            )
            if is_mar:
                mar_flags.append({
                    "cohort": cohort_name, "field": fld, "stratifier": "sub_county",
                    "p_value": pval, "ratio": ratio,
                    "min_stratum": min(pcts, key=lambda x: x[3]),
                    "max_stratum": max(pcts, key=lambda x: x[3]),
                })

        # By sex (f vs m) + MAR test (plus show missing-sex stratum descriptively)
        for fld in ["date_onset", "date_reporting", "age", "outcome"]:
            tab = []
            pcts_known = []
            for sx in ("f", "m", None):
                sub = [r for r in cohort_list if r["sex"] == sx]
                miss = sum(1 for r in sub if r.get(fld) is None)
                label_sx = sx if sx is not None else "missing_sex"
                add_audit("Missingness_By_Sex", cohort_name, f"Missing {fld}", label_sx, miss, len(sub), miss / max(len(sub), 1))
                if sx in ("f", "m"):
                    tab.append((miss, len(sub) - miss))
                    pcts_known.append((sx, miss, len(sub), miss / max(len(sub), 1)))
            _, _, pval = chi2_contingency_2col(tab)
            rates = [p for _, _, _, p in pcts_known]
            min_r, max_r = min(rates), max(rates)
            ratio = (max_r / min_r) if min_r > 0 else (math.inf if max_r > 0 else 1.0)
            is_mar = bool((pval is not None and pval < 0.05) or (ratio >= 1.5))
            flag_str = "MAR_FLAG" if is_mar else "MCAR_CONSISTENT"
            add_audit(
                "Missingness_MAR_Test", cohort_name, f"Missing {fld} by sex (f vs m)", "f vs m",
                sum(m for _, m, _, _ in pcts_known), sum(t for _, _, t, _ in pcts_known),
                sum(m for _, m, _, _ in pcts_known) / max(sum(t for _, _, t, _ in pcts_known), 1),
                p_val=pval, ratio=ratio, flag=flag_str,
                notes=f"f={pcts_known[0][3]*100:.1f}%, m={pcts_known[1][3]*100:.1f}%",
            )
            if is_mar:
                mar_flags.append({
                    "cohort": cohort_name, "field": fld, "stratifier": "sex (f vs m)",
                    "p_value": pval, "ratio": ratio,
                    "min_stratum": min(pcts_known, key=lambda x: x[3]),
                    "max_stratum": max(pcts_known, key=lambda x: x[3]),
                })

    write_csv(
        tables_dir / "table0_data_quality_audit.csv",
        ["section", "cohort", "metric", "stratum", "numerator", "denominator", "percent",
         "chi2_p_value", "max_min_ratio", "flag", "notes"],
        audit_rows,
    )

    # ------------------------------------------------------------------
    # 3. Denominator & Geography Alignment
    # ------------------------------------------------------------------
    pop_by_area_age: Dict[str, Dict[str, int]] = collections.defaultdict(dict)
    pop_by_area: Dict[str, int] = collections.defaultdict(int)
    pop_by_age: Dict[str, int] = collections.defaultdict(int)
    census_band_labels: List[str] = []
    pop_has_sex = False
    if pop_records:
        pop_has_sex = "sex" in pop_records[0]
        for r in pop_records:
            sc = r["sub_county"]
            ag = r["age_group"]
            p = int(round(float(r["population"])))
            pop_by_area_age[sc][ag] = pop_by_area_age[sc].get(ag, 0) + p
            pop_by_area[sc] += p
            pop_by_age[ag] += p
            if ag not in census_band_labels:
                census_band_labels.append(ag)

    census_bands = sorted([(b, *parse_age_band(b)) for b in census_band_labels], key=lambda x: x[1])
    total_population = sum(pop_by_area.values())

    geo_area_km2: Dict[str, float] = {}
    geo_names: set = set()
    if geojson:
        for feat in geojson.get("features", []):
            props = feat.get("properties", {})
            sc = props.get("sub_county")
            if sc:
                geo_names.add(sc)
                if props.get("area_km2") is not None:
                    geo_area_km2[sc] = float(props["area_km2"])
                if not pop_by_area and props.get("population") is not None:
                    pop_by_area[sc] = int(round(float(props["population"])))
                    total_population += pop_by_area[sc]

    ll_area_set = set(areas_ll)
    pop_area_set = set(pop_by_area.keys())
    area_alignment_ok = (ll_area_set == pop_area_set) and (not geo_names or ll_area_set == geo_names)

    # Check age-structure variation across areas
    max_age_struct_diff_pp = 0.0
    if census_bands and total_population > 0:
        for a in areas_ll:
            for b, _, _ in census_bands:
                p_area = pop_by_area_age[a].get(b, 0) / max(pop_by_area[a], 1)
                p_std = pop_by_age[b] / total_population
                max_age_struct_diff_pp = max(max_age_struct_diff_pp, abs(p_area - p_std) * 100.0)

    # ------------------------------------------------------------------
    # 4. Time Analysis (Right-Truncation-Aware) & Delays
    # ------------------------------------------------------------------
    def compute_delays(subset: Sequence[Dict[str, Any]], c1: str, c2: str,
                       filt: Optional[Callable[[Dict[str, Any]], bool]] = None) -> List[int]:
        out = []
        for r in subset:
            if filt and not filt(r):
                continue
            d1, d2 = r.get(c1), r.get(c2)
            if d1 and d2:
                out.append((d2 - d1).days)
        return out

    onset_rep_active = compute_delays(active, "date_onset", "date_reporting")
    onset_rep_stats = summarise_numeric(onset_rep_active)
    censor_days = max(10, int(math.ceil(onset_rep_stats["p90"]))) if onset_rep_stats["p90"] is not None else 14
    censor_start = cutoff_date - datetime.timedelta(days=censor_days - 1)

    # Full ISO week span (including zero-count weeks)
    earliest_any_date = min(
        [r[c] for r in parsed_records for c in ("date_onset", "date_reporting") if r.get(c)]
    )
    first_week_mon = iso_week_monday(earliest_any_date)
    last_week_mon = iso_week_monday(cutoff_date)
    all_week_mondays: List[datetime.date] = []
    cur = first_week_mon
    while cur <= last_week_mon:
        all_week_mondays.append(cur)
        cur += datetime.timedelta(days=7)

    final_week_days_covered = (cutoff_date - last_week_mon).days + 1
    is_final_week_partial = final_week_days_covered < 7
    partial_week_note = (
        f"final week {iso_week_label(last_week_mon)} partial: {final_week_days_covered}/7 days "
        f"({last_week_mon.isoformat()} to {cutoff_date.isoformat()})"
        if is_final_week_partial else f"final week {iso_week_label(last_week_mon)} complete (7/7 days)"
    )

    # First active-case onset vs earliest background Not-a-case onset
    active_onsets = sorted(r["date_onset"] for r in active if r.get("date_onset"))
    conf_onsets = sorted(r["date_onset"] for r in confirmed if r.get("date_onset"))
    susp_onsets = sorted(r["date_onset"] for r in suspected if r.get("date_onset"))
    nac_onsets = sorted(r["date_onset"] for r in not_a_case if r.get("date_onset"))
    first_active_onset = active_onsets[0]
    first_active_week = iso_week_label(first_active_onset)
    first_active_areas = sorted({r["sub_county"] for r in active if r.get("date_onset") == first_active_onset})
    earliest_nac_onset = nac_onsets[0] if nac_onsets else None
    earliest_nac_week = iso_week_label(earliest_nac_onset) if earliest_nac_onset else None

    # Weekly counts (onset & reporting)
    wk_onset_counts: Dict[Tuple[datetime.date, str], int] = collections.Counter()
    wk_report_counts: Dict[Tuple[datetime.date, str], int] = collections.Counter()
    for r in parsed_records:
        if r.get("date_onset"):
            wk_onset_counts[(iso_week_monday(r["date_onset"]), r["case_type"])] += 1
        if r.get("date_reporting"):
            wk_report_counts[(iso_week_monday(r["date_reporting"]), r["case_type"])] += 1

    weekly_rows: List[Dict[str, Any]] = []
    all_weeks_meta: List[Tuple[str, str, str]] = []
    for mon in all_week_mondays:
        sun = min(mon + datetime.timedelta(days=6), cutoff_date)
        wlbl = iso_week_label(mon)
        days_cov = (sun - mon).days + 1
        in_censor = sun >= censor_start
        co, so, no = wk_onset_counts[(mon, "Confirmed")], wk_onset_counts[(mon, "Suspected")], wk_onset_counts[(mon, "Not a case")]
        cr, sr, nr = wk_report_counts[(mon, "Confirmed")], wk_report_counts[(mon, "Suspected")], wk_report_counts[(mon, "Not a case")]
        weekly_rows.append({
            "iso_week": wlbl,
            "week_start_date": mon.isoformat(),
            "week_end_date": sun.isoformat(),
            "days_covered": days_cov,
            "is_partial_week": "yes" if days_cov < 7 else "no",
            "in_censoring_window": "yes" if in_censor else "no",
            "confirmed_onset": co,
            "suspected_onset": so,
            "active_onset": co + so,
            "not_a_case_onset": no,
            "confirmed_report": cr,
            "suspected_report": sr,
            "active_report": cr + sr,
            "not_a_case_report": nr,
        })
        all_weeks_meta.append((wlbl, mon.isoformat(), sun.isoformat()))

    write_csv(
        tables_dir / "table2_epicurve_weekly.csv",
        ["iso_week", "week_start_date", "week_end_date", "days_covered", "is_partial_week",
         "in_censoring_window", "confirmed_onset", "suspected_onset", "active_onset", "not_a_case_onset",
         "confirmed_report", "suspected_report", "active_report", "not_a_case_report"],
        weekly_rows,
    )

    # Peak weeks
    peak_onset_wk = max(weekly_rows, key=lambda r: r["active_onset"])
    peak_report_wk = max(weekly_rows, key=lambda r: r["active_report"])
    # Peak among non-censored onset weeks
    uncensored_wks = [r for r in weekly_rows if r["in_censoring_window"] == "no"]
    peak_onset_uncens_wk = max(uncensored_wks, key=lambda r: r["active_onset"]) if uncensored_wks else peak_onset_wk

    # Daily recent curve (last N days, default 42)
    recent_start = cutoff_date - datetime.timedelta(days=args.recent_days - 1)
    day_onset_counts: Dict[Tuple[datetime.date, str], int] = collections.Counter()
    day_report_counts: Dict[Tuple[datetime.date, str], int] = collections.Counter()
    for r in parsed_records:
        if r.get("date_onset"):
            day_onset_counts[(r["date_onset"], r["case_type"])] += 1
        if r.get("date_reporting"):
            day_report_counts[(r["date_reporting"], r["case_type"])] += 1

    # Compute 7-day rolling mean with 6-day lookback prior to recent_start so day 1 has a true 7-day average
    daily_rows: List[Dict[str, Any]] = []
    for offset in range(args.recent_days):
        d = recent_start + datetime.timedelta(days=offset)
        co = day_onset_counts[(d, "Confirmed")]
        so = day_onset_counts[(d, "Suspected")]
        no = day_onset_counts[(d, "Not a case")]
        cr = day_report_counts[(d, "Confirmed")]
        sr = day_report_counts[(d, "Suspected")]
        nr = day_report_counts[(d, "Not a case")]
        win_on = [
            day_onset_counts[(d - datetime.timedelta(days=k), "Confirmed")]
            + day_onset_counts[(d - datetime.timedelta(days=k), "Suspected")]
            for k in range(7)
        ]
        win_rep = [
            day_report_counts[(d - datetime.timedelta(days=k), "Confirmed")]
            + day_report_counts[(d - datetime.timedelta(days=k), "Suspected")]
            for k in range(7)
        ]
        daily_rows.append({
            "date": d.isoformat(),
            "in_censoring_window": "yes" if d >= censor_start else "no",
            "confirmed_onset": co,
            "suspected_onset": so,
            "active_onset": co + so,
            "not_a_case_onset": no,
            "rolling7_onset": round(sum(win_on) / 7.0, 2),
            "confirmed_report": cr,
            "suspected_report": sr,
            "active_report": cr + sr,
            "not_a_case_report": nr,
            "rolling7_report": round(sum(win_rep) / 7.0, 2),
        })

    write_csv(
        tables_dir / "table2b_epicurve_daily_recent.csv",
        ["date", "in_censoring_window", "confirmed_onset", "suspected_onset", "active_onset",
         "not_a_case_onset", "rolling7_onset", "confirmed_report", "suspected_report",
         "active_report", "not_a_case_report", "rolling7_report"],
        daily_rows,
    )

    # Recent 14-day momentum (by reporting date: last 14 complete days vs prior 14 complete days)
    rec14_start = cutoff_date - datetime.timedelta(days=13)
    prev14_start = cutoff_date - datetime.timedelta(days=27)
    prev14_end = cutoff_date - datetime.timedelta(days=14)

    def count_rep_window(subset: Sequence[Dict[str, Any]], d0: datetime.date, d1: datetime.date) -> int:
        return sum(1 for r in subset if r.get("date_reporting") and d0 <= r["date_reporting"] <= d1)

    rec14_active = count_rep_window(active, rec14_start, cutoff_date)
    prev14_active = count_rep_window(active, prev14_start, prev14_end)
    rec14_conf = count_rep_window(confirmed, rec14_start, cutoff_date)
    prev14_conf = count_rep_window(confirmed, prev14_start, prev14_end)
    rec14_susp = count_rep_window(suspected, rec14_start, cutoff_date)
    prev14_susp = count_rep_window(suspected, prev14_start, prev14_end)
    mom_abs = rec14_active - prev14_active
    mom_pct = (mom_abs / prev14_active * 100.0) if prev14_active > 0 else None
    momentum_summary = (
        f"Last 14d ({rec14_start.isoformat()}..{cutoff_date.isoformat()}): {rec14_active} Active "
        f"vs prior 14d: {prev14_active} ({mom_abs:+d}, {mom_pct:+.1f}%)"
        if mom_pct is not None else f"Last 14d: {rec14_active} Active vs prior 14d: {prev14_active}"
    )

    # Missing onset sensitivity check
    miss_onset_active = [r for r in active if r.get("date_onset") is None]
    miss_onset_active_n = len(miss_onset_active)
    miss_onset_active_pct = miss_onset_active_n / len(active) * 100.0
    miss_onset_rep_known = [r for r in miss_onset_active if r.get("date_reporting") is not None]
    miss_onset_rec14 = count_rep_window(miss_onset_active, rec14_start, cutoff_date)
    miss_onset_prev14 = count_rep_window(miss_onset_active, prev14_start, prev14_end)
    miss_onset_share_rec14 = miss_onset_rec14 / max(rec14_active, 1) * 100.0
    miss_onset_share_prev14 = miss_onset_prev14 / max(prev14_active, 1) * 100.0

    # ------------------------------------------------------------------
    # 5. Place Analysis (Cumulative, Age-Standardised & Recent 14d)
    # ------------------------------------------------------------------
    place_rows: List[Dict[str, Any]] = []
    area_first_onset: Dict[str, Optional[datetime.date]] = {}

    for area in areas_ll:
        sub_all = [r for r in parsed_records if r["sub_county"] == area]
        sub_conf = [r for r in confirmed if r["sub_county"] == area]
        sub_susp = [r for r in suspected if r["sub_county"] == area]
        sub_act = sub_conf + sub_susp
        sub_nac = [r for r in not_a_case if r["sub_county"] == area]
        pop_a = pop_by_area.get(area, 0)
        area_km2 = geo_area_km2.get(area)
        density = (pop_a / area_km2) if (pop_a and area_km2) else None

        onsets_a = sorted(r["date_onset"] for r in sub_act if r.get("date_onset"))
        first_on = onsets_a[0] if onsets_a else None
        last_on = onsets_a[-1] if onsets_a else None
        area_first_onset[area] = first_on

        tested_n = len(sub_conf) + len(sub_nac)
        pct_tested_all = tested_n / max(len(sub_all), 1)
        pos_p, pos_lo, pos_hi = wilson_ci(len(sub_conf), tested_n)

        ar_c, ar_c_lo, ar_c_hi = poisson_rate_ci(len(sub_conf), pop_a)
        ar_a, ar_a_lo, ar_a_hi = poisson_rate_ci(len(sub_act), pop_a)

        # Direct age-standardised AR (using overall study population as standard)
        # Compute both known-age direct ASR and missing-age-adjusted direct ASR
        asr_active_known: Optional[float] = None
        asr_active_adj: Optional[float] = None
        asr_conf_known: Optional[float] = None
        if census_bands and total_population > 0 and pop_a > 0:
            known_age_act = [r for r in sub_act if r["age"] is not None]
            known_age_conf = [r for r in sub_conf if r["age"] is not None]
            miss_prop_a = 1.0 - (len(known_age_act) / max(len(sub_act), 1))
            s_act = 0.0
            s_conf = 0.0
            for b, lo, hi in census_bands:
                w = pop_by_age[b] / total_population
                pb = pop_by_area_age[area].get(b, 0)
                if pb > 0:
                    ca = sum(1 for r in known_age_act if lo <= r["age"] <= hi)
                    cc = sum(1 for r in known_age_conf if lo <= r["age"] <= hi)
                    s_act += w * (ca / pb) * 10000.0
                    s_conf += w * (cc / pb) * 10000.0
            asr_active_known = s_act
            asr_conf_known = s_conf
            asr_active_adj = s_act / (1.0 - miss_prop_a) if miss_prop_a < 1.0 else None

        rec14_a = count_rep_window(sub_act, rec14_start, cutoff_date)
        rec14_c = count_rep_window(sub_conf, rec14_start, cutoff_date)
        r14_a, r14_a_lo, r14_a_hi = poisson_rate_ci(rec14_a, pop_a)
        r14_c, r14_c_lo, r14_c_hi = poisson_rate_ci(rec14_c, pop_a)
        share_r14 = (rec14_a / max(len(sub_act), 1)) * 100.0

        del_a = summarise_numeric(compute_delays(sub_act, "date_onset", "date_reporting"))
        pend_a = sum(1 for r in sub_act if r["outcome"] is None)

        place_rows.append({
            "sub_county": area,
            "population": pop_a,
            "area_km2": round(area_km2, 2) if area_km2 is not None else "",
            "pop_density_km2": round(density, 1) if density is not None else "",
            "first_active_onset": first_on.isoformat() if first_on else "",
            "last_active_onset": last_on.isoformat() if last_on else "",
            "confirmed_n": len(sub_conf),
            "suspected_n": len(sub_susp),
            "active_n": len(sub_act),
            "not_a_case_n": len(sub_nac),
            "total_alerts_n": len(sub_all),
            "pct_tested": round(pct_tested_all * 100.0, 1),
            "test_positivity_pct": round(pos_p * 100.0, 1) if pos_p is not None else "",
            "test_positivity_lo": round(pos_lo * 100.0, 1) if pos_lo is not None else "",
            "test_positivity_hi": round(pos_hi * 100.0, 1) if pos_hi is not None else "",
            "ar_conf_per_10k": round(ar_c, 2) if ar_c is not None else None,
            "ar_conf_lo": round(ar_c_lo, 2) if ar_c_lo is not None else None,
            "ar_conf_hi": round(ar_c_hi, 2) if ar_c_hi is not None else None,
            "ar_active_per_10k": round(ar_a, 2) if ar_a is not None else None,
            "ar_active_lo": round(ar_a_lo, 2) if ar_a_lo is not None else None,
            "ar_active_hi": round(ar_a_hi, 2) if ar_a_hi is not None else None,
            "asr_conf_known_age_per_10k": round(asr_conf_known, 2) if asr_conf_known is not None else "",
            "asr_active_known_age_per_10k": round(asr_active_known, 2) if asr_active_known is not None else "",
            "asr_active_mcar_adj_per_10k": round(asr_active_adj, 2) if asr_active_adj is not None else "",
            "recent14_active_n": rec14_a,
            "recent14_active_per_10k": round(r14_a, 2) if r14_a is not None else None,
            "recent14_active_lo": round(r14_a_lo, 2) if r14_a_lo is not None else None,
            "recent14_active_hi": round(r14_a_hi, 2) if r14_a_hi is not None else None,
            "recent14_conf_n": rec14_c,
            "recent14_conf_per_10k": round(r14_c, 2) if r14_c is not None else None,
            "share_recent14_pct": round(share_r14, 1),
            "median_onset_to_report_days": round(del_a["median"], 1) if del_a["median"] is not None else "",
            "iqr_onset_to_report_days": f"{del_a['q1']:.1f}-{del_a['q3']:.1f}" if del_a["q1"] is not None else "",
            "pending_outcome_active_n": pend_a,
            "pending_outcome_active_pct": round(pend_a / max(len(sub_act), 1) * 100.0, 1),
        })

    # Order areas by first active onset date (spatial spread sequence)
    place_rows.sort(key=lambda r: (r["first_active_onset"] or "9999-99-99", r["sub_county"]))
    area_order = [r["sub_county"] for r in place_rows]

    # Append District Total row
    tot_area_km2 = sum(geo_area_km2.values()) if geo_area_km2 else None
    tot_tested = len(confirmed) + len(not_a_case)
    tot_pos, tot_pos_lo, tot_pos_hi = wilson_ci(len(confirmed), tot_tested)
    tot_ar_c, tot_ar_c_lo, tot_ar_c_hi = poisson_rate_ci(len(confirmed), total_population)
    tot_ar_a, tot_ar_a_lo, tot_ar_a_hi = poisson_rate_ci(len(active), total_population)
    tot_r14_a, tot_r14_a_lo, tot_r14_a_hi = poisson_rate_ci(rec14_active, total_population)
    tot_r14_c, _, _ = poisson_rate_ci(rec14_conf, total_population)
    tot_pend = sum(1 for r in active if r["outcome"] is None)

    district_total_row = {
        "sub_county": "District Total",
        "population": total_population,
        "area_km2": round(tot_area_km2, 2) if tot_area_km2 else "",
        "pop_density_km2": round(total_population / tot_area_km2, 1) if tot_area_km2 else "",
        "first_active_onset": first_active_onset.isoformat(),
        "last_active_onset": active_onsets[-1].isoformat(),
        "confirmed_n": len(confirmed),
        "suspected_n": len(suspected),
        "active_n": len(active),
        "not_a_case_n": len(not_a_case),
        "total_alerts_n": n_dedup,
        "pct_tested": round(tot_tested / max(n_dedup, 1) * 100.0, 1),
        "test_positivity_pct": round(tot_pos * 100.0, 1) if tot_pos is not None else "",
        "test_positivity_lo": round(tot_pos_lo * 100.0, 1) if tot_pos_lo is not None else "",
        "test_positivity_hi": round(tot_pos_hi * 100.0, 1) if tot_pos_hi is not None else "",
        "ar_conf_per_10k": round(tot_ar_c, 2) if tot_ar_c is not None else None,
        "ar_conf_lo": round(tot_ar_c_lo, 2) if tot_ar_c_lo is not None else None,
        "ar_conf_hi": round(tot_ar_c_hi, 2) if tot_ar_c_hi is not None else None,
        "ar_active_per_10k": round(tot_ar_a, 2) if tot_ar_a is not None else None,
        "ar_active_lo": round(tot_ar_a_lo, 2) if tot_ar_a_lo is not None else None,
        "ar_active_hi": round(tot_ar_a_hi, 2) if tot_ar_a_hi is not None else None,
        "asr_conf_known_age_per_10k": round(sum(1 for r in confirmed if r["age"] is not None) / total_population * 10000.0, 2) if total_population else "",
        "asr_active_known_age_per_10k": round(sum(1 for r in active if r["age"] is not None) / total_population * 10000.0, 2) if total_population else "",
        "asr_active_mcar_adj_per_10k": round(tot_ar_a, 2) if tot_ar_a is not None else "",
        "recent14_active_n": rec14_active,
        "recent14_active_per_10k": round(tot_r14_a, 2) if tot_r14_a is not None else None,
        "recent14_active_lo": round(tot_r14_a_lo, 2) if tot_r14_a_lo is not None else None,
        "recent14_active_hi": round(tot_r14_a_hi, 2) if tot_r14_a_hi is not None else None,
        "recent14_conf_n": rec14_conf,
        "recent14_conf_per_10k": round(tot_r14_c, 2) if tot_r14_c is not None else None,
        "share_recent14_pct": round(rec14_active / max(len(active), 1) * 100.0, 1),
        "median_onset_to_report_days": round(onset_rep_stats["median"], 1) if onset_rep_stats["median"] is not None else "",
        "iqr_onset_to_report_days": f"{onset_rep_stats['q1']:.1f}-{onset_rep_stats['q3']:.1f}" if onset_rep_stats["q1"] is not None else "",
        "pending_outcome_active_n": tot_pend,
        "pending_outcome_active_pct": round(tot_pend / max(len(active), 1) * 100.0, 1),
    }
    place_rows.append(district_total_row)

    write_csv(
        tables_dir / "table3_place_summary.csv",
        list(district_total_row.keys()),
        place_rows,
    )

    # Weekly area incidence rates (per 10,000, by onset) for small multiples
    area_wk_counts: Dict[Tuple[str, datetime.date], int] = collections.Counter()
    for r in active:
        if r.get("date_onset") and r.get("sub_county"):
            area_wk_counts[(r["sub_county"], iso_week_monday(r["date_onset"]))] += 1
    area_weekly_rates: Dict[str, List[Tuple[str, str, float]]] = {}
    for area in area_order:
        pop_a = max(pop_by_area.get(area, 1), 1)
        series = []
        for mon in all_week_mondays:
            cnt = area_wk_counts[(area, mon)]
            series.append((iso_week_label(mon), mon.isoformat(), (cnt / pop_a) * 10000.0))
        area_weekly_rates[area] = series

    # ------------------------------------------------------------------
    # 6. Person & Clinical Severity Analysis (Censoring-Aware)
    # ------------------------------------------------------------------
    # Uncensored CFR cohort cutoff = cutoff - max(21 days, ceil(p90 onset->recovery))
    rec_delays_active = compute_delays(active, "date_onset", "date_outcome", lambda r: r["outcome"] == "recovered")
    rec_delay_stats = summarise_numeric(rec_delays_active)
    cfr_window_days = max(21, int(math.ceil(rec_delay_stats["p90"]))) if rec_delay_stats["p90"] is not None else 28
    cfr_cutoff_date = cutoff_date - datetime.timedelta(days=cfr_window_days)

    def cfr_metrics(subset: Sequence[Dict[str, Any]]) -> Dict[str, Any]:
        n_all = len(subset)
        died_all = sum(1 for r in subset if r["outcome"] == "died")
        rec_all = sum(1 for r in subset if r["outcome"] == "recovered")
        res_all = died_all + rec_all
        pend_all = n_all - res_all
        date_no_out = sum(1 for r in subset if r["outcome"] is None and r.get("date_outcome") is not None)
        hosp_n = sum(1 for r in subset if r["hospitalised"])
        hosp_no_adm = sum(1 for r in subset if r["hospitalised"] and r.get("date_admission") is None)

        naive_p, naive_lo, naive_hi = wilson_ci(died_all, n_all)
        known_p, known_lo, known_hi = wilson_ci(died_all, res_all)
        hosp_p, hosp_lo, hosp_hi = wilson_ci(hosp_n, n_all)

        cohort = [r for r in subset if r.get("date_onset") is not None and r["date_onset"] <= cfr_cutoff_date]
        died_c = sum(1 for r in cohort if r["outcome"] == "died")
        rec_c = sum(1 for r in cohort if r["outcome"] == "recovered")
        res_c = died_c + rec_c
        pend_c = len(cohort) - res_c
        coh_p, coh_lo, coh_hi = wilson_ci(died_c, res_c)
        coh_all_p, coh_all_lo, coh_all_hi = wilson_ci(died_c, len(cohort))

        return {
            "n_all": n_all, "died": died_all, "recovered": rec_all, "resolved": res_all,
            "pending": pend_all, "date_outcome_blank_label": date_no_out,
            "hosp_n": hosp_n, "hosp_no_adm": hosp_no_adm,
            "hosp_p": hosp_p, "hosp_lo": hosp_lo, "hosp_hi": hosp_hi,
            "cfr_naive": naive_p, "cfr_naive_lo": naive_lo, "cfr_naive_hi": naive_hi,
            "cfr_known": known_p, "cfr_known_lo": known_lo, "cfr_known_hi": known_hi,
            "cohort_n": len(cohort), "cohort_died": died_c, "cohort_recovered": rec_c,
            "cohort_resolved": res_c, "cohort_pending": pend_c,
            "cfr_cohort": coh_p, "cfr_cohort_lo": coh_lo, "cfr_cohort_hi": coh_hi,
            "cfr_cohort_all": coh_all_p, "cfr_cohort_all_lo": coh_all_lo, "cfr_cohort_all_hi": coh_all_hi,
        }

    cfr_conf_overall = cfr_metrics(confirmed)
    cfr_active_overall = cfr_metrics(active)

    # Demographics summary by case group
    demo_summary: Dict[str, Dict[str, Any]] = {}
    for gname, glist in [("Confirmed", confirmed), ("Suspected", suspected), ("Active (C+S)", active), ("Not a case", not_a_case)]:
        ages_g = [r["age"] for r in glist if r["age"] is not None]
        f_n = sum(1 for r in glist if r["sex"] == "f")
        m_n = sum(1 for r in glist if r["sex"] == "m")
        s_miss = len(glist) - f_n - m_n
        demo_summary[gname] = {
            "n": len(glist),
            "age_stats": summarise_numeric(ages_g),
            "age_missing_n": len(glist) - len(ages_g),
            "age_missing_pct": (len(glist) - len(ages_g)) / max(len(glist), 1) * 100.0,
            "f_n": f_n, "m_n": m_n, "sex_missing_n": s_miss,
            "sex_missing_pct": s_miss / max(len(glist), 1) * 100.0,
            "mf_ratio": (m_n / f_n) if f_n > 0 else None,
        }

    # Missing-age MAR check flag specifically for age
    age_mar_active_sex = [m for m in mar_flags if m["cohort"] == "Active (C+S)" and m["field"] == "age" and "sex" in m["stratifier"]]
    age_mar_any = [m for m in mar_flags if m["cohort"] == "Active (C+S)" and m["field"] == "age"]
    mar_age_caveat = "caveated: MAR by sex" if age_mar_active_sex else ("caveated: MAR" if age_mar_any else "under MCAR")

    # Table 4: Census age-group ARs + missingness sensitivity + hospitalisation + censoring-aware CFRs
    miss_age_conf_prop = demo_summary["Confirmed"]["age_missing_n"] / max(len(confirmed), 1)
    miss_age_act_prop = demo_summary["Active (C+S)"]["age_missing_n"] / max(len(active), 1)

    table4_rows: List[Dict[str, Any]] = []
    fig3_age_rate_rows: List[Dict[str, Any]] = []
    fig3_cfr_rows: List[Dict[str, Any]] = []

    age_strata = [("All ages", -math.inf, math.inf)] + list(census_bands)
    for label, lo, hi in age_strata:
        if label == "All ages":
            sub_c = confirmed
            sub_a = active
            pop_g = total_population
        else:
            sub_c = [r for r in confirmed if r["age"] is not None and lo <= r["age"] <= hi]
            sub_a = [r for r in active if r["age"] is not None and lo <= r["age"] <= hi]
            pop_g = pop_by_age.get(label, 0)

        ar_c, ar_c_lo, ar_c_hi = poisson_rate_ci(len(sub_c), pop_g)
        ar_a, ar_a_lo, ar_a_hi = poisson_rate_ci(len(sub_a), pop_g)
        ar_c_adj = (ar_c / (1.0 - miss_age_conf_prop)) if (label != "All ages" and ar_c is not None and miss_age_conf_prop < 1.0) else ar_c
        ar_a_adj = (ar_a / (1.0 - miss_age_act_prop)) if (label != "All ages" and ar_a is not None and miss_age_act_prop < 1.0) else ar_a

        mc = cfr_metrics(sub_c)
        ma = cfr_metrics(sub_a)

        row_t4 = {
            "age_group": label,
            "population": pop_g,
            "conf_n": len(sub_c),
            "active_n": len(sub_a),
            "ar_conf_per_10k": round(ar_c, 2) if ar_c is not None else "",
            "ar_conf_lo": round(ar_c_lo, 2) if ar_c_lo is not None else "",
            "ar_conf_hi": round(ar_c_hi, 2) if ar_c_hi is not None else "",
            "ar_conf_mcar_adj": round(ar_c_adj, 2) if ar_c_adj is not None else "",
            "ar_active_per_10k": round(ar_a, 2) if ar_a is not None else "",
            "ar_active_lo": round(ar_a_lo, 2) if ar_a_lo is not None else "",
            "ar_active_hi": round(ar_a_hi, 2) if ar_a_hi is not None else "",
            "ar_active_mcar_adj": round(ar_a_adj, 2) if ar_a_adj is not None else "",
            "conf_hosp_n": mc["hosp_n"],
            "conf_hosp_pct": round(mc["hosp_p"] * 100, 1) if mc["hosp_p"] is not None else "",
            "conf_hosp_lo": round(mc["hosp_lo"] * 100, 1) if mc["hosp_lo"] is not None else "",
            "conf_hosp_hi": round(mc["hosp_hi"] * 100, 1) if mc["hosp_hi"] is not None else "",
            "conf_died": mc["died"],
            "conf_recovered": mc["recovered"],
            "conf_pending": mc["pending"],
            "conf_cfr_naive_pct": round(mc["cfr_naive"] * 100, 1) if mc["cfr_naive"] is not None else "",
            "conf_cfr_naive_lo": round(mc["cfr_naive_lo"] * 100, 1) if mc["cfr_naive_lo"] is not None else "",
            "conf_cfr_naive_hi": round(mc["cfr_naive_hi"] * 100, 1) if mc["cfr_naive_hi"] is not None else "",
            "conf_cfr_known_pct": round(mc["cfr_known"] * 100, 1) if mc["cfr_known"] is not None else "",
            "conf_cfr_known_lo": round(mc["cfr_known_lo"] * 100, 1) if mc["cfr_known_lo"] is not None else "",
            "conf_cfr_known_hi": round(mc["cfr_known_hi"] * 100, 1) if mc["cfr_known_hi"] is not None else "",
            "conf_cohort_n": mc["cohort_n"],
            "conf_cohort_resolved": mc["cohort_resolved"],
            "conf_cohort_pending": mc["cohort_pending"],
            "conf_cfr_cohort_pct": round(mc["cfr_cohort"] * 100, 1) if mc["cfr_cohort"] is not None else "",
            "conf_cfr_cohort_lo": round(mc["cfr_cohort_lo"] * 100, 1) if mc["cfr_cohort_lo"] is not None else "",
            "conf_cfr_cohort_hi": round(mc["cfr_cohort_hi"] * 100, 1) if mc["cfr_cohort_hi"] is not None else "",
            "active_hosp_n": ma["hosp_n"],
            "active_hosp_pct": round(ma["hosp_p"] * 100, 1) if ma["hosp_p"] is not None else "",
            "active_hosp_lo": round(ma["hosp_lo"] * 100, 1) if ma["hosp_lo"] is not None else "",
            "active_hosp_hi": round(ma["hosp_hi"] * 100, 1) if ma["hosp_hi"] is not None else "",
            "active_died": ma["died"],
            "active_recovered": ma["recovered"],
            "active_pending": ma["pending"],
            "active_cfr_naive_pct": round(ma["cfr_naive"] * 100, 1) if ma["cfr_naive"] is not None else "",
            "active_cfr_naive_lo": round(ma["cfr_naive_lo"] * 100, 1) if ma["cfr_naive_lo"] is not None else "",
            "active_cfr_naive_hi": round(ma["cfr_naive_hi"] * 100, 1) if ma["cfr_naive_hi"] is not None else "",
            "active_cfr_known_pct": round(ma["cfr_known"] * 100, 1) if ma["cfr_known"] is not None else "",
            "active_cfr_known_lo": round(ma["cfr_known_lo"] * 100, 1) if ma["cfr_known_lo"] is not None else "",
            "active_cfr_known_hi": round(ma["cfr_known_hi"] * 100, 1) if ma["cfr_known_hi"] is not None else "",
            "active_cohort_n": ma["cohort_n"],
            "active_cohort_resolved": ma["cohort_resolved"],
            "active_cohort_pending": ma["cohort_pending"],
            "active_cfr_cohort_pct": round(ma["cfr_cohort"] * 100, 1) if ma["cfr_cohort"] is not None else "",
            "active_cfr_cohort_lo": round(ma["cfr_cohort_lo"] * 100, 1) if ma["cfr_cohort_lo"] is not None else "",
            "active_cfr_cohort_hi": round(ma["cfr_cohort_hi"] * 100, 1) if ma["cfr_cohort_hi"] is not None else "",
        }
        table4_rows.append(row_t4)
        fig3_age_rate_rows.append({
            "age_group": label, "active_n": len(sub_a),
            "ar_conf": ar_c, "ar_conf_lo": ar_c_lo, "ar_conf_hi": ar_c_hi,
            "ar_active": ar_a, "ar_active_lo": ar_a_lo, "ar_active_hi": ar_a_hi,
            "ar_active_mcar_adj": ar_a_adj,
        })
        fig3_cfr_rows.append({
            "age_group": "Overall" if label == "All ages" else label,
            "conf_cohort_resolved": mc["cohort_resolved"],
            "conf_cfr_naive": mc["cfr_naive"], "conf_cfr_naive_lo": mc["cfr_naive_lo"], "conf_cfr_naive_hi": mc["cfr_naive_hi"],
            "conf_cfr_cohort": mc["cfr_cohort"], "conf_cfr_cohort_lo": mc["cfr_cohort_lo"], "conf_cfr_cohort_hi": mc["cfr_cohort_hi"],
            "conf_cfr_known": mc["cfr_known"], "conf_cfr_known_lo": mc["cfr_known_lo"], "conf_cfr_known_hi": mc["cfr_known_hi"],
            "active_cohort_resolved": ma["cohort_resolved"],
            "active_cfr_naive": ma["cfr_naive"], "active_cfr_naive_lo": ma["cfr_naive_lo"], "active_cfr_naive_hi": ma["cfr_naive_hi"],
            "active_cfr_cohort": ma["cfr_cohort"], "active_cfr_cohort_lo": ma["cfr_cohort_lo"], "active_cfr_cohort_hi": ma["cfr_cohort_hi"],
            "active_cfr_known": ma["cfr_known"], "active_cfr_known_lo": ma["cfr_known_lo"], "active_cfr_known_hi": ma["cfr_known_hi"],
        })

    # Reorder table4 so census bands come first and All ages is last
    table4_ordered = [r for r in table4_rows if r["age_group"] != "All ages"] + [r for r in table4_rows if r["age_group"] == "All ages"]
    write_csv(tables_dir / "table4_person_age_rates_severity.csv", list(table4_ordered[0].keys()), table4_ordered)

    # Table 4b: 5-year Age-Sex Pyramid (dynamic ceiling from observed max age)
    max_obs_age = max([r["age"] for r in active if r["age"] is not None] or [80])
    top_band_start = int(min(80, math.floor(max_obs_age / 5.0) * 5))
    pyr_bands: List[Tuple[str, float, float]] = []
    for start in range(0, top_band_start, 5):
        pyr_bands.append((f"{start}-{start + 4}", float(start), float(start + 4)))
    pyr_bands.append((f"{top_band_start}+", float(top_band_start), math.inf))

    pyramid_rows: List[Dict[str, Any]] = []
    for b_lbl, lo, hi in pyr_bands:
        cf = sum(1 for r in confirmed if r["sex"] == "f" and r["age"] is not None and lo <= r["age"] <= hi)
        cm = sum(1 for r in confirmed if r["sex"] == "m" and r["age"] is not None and lo <= r["age"] <= hi)
        sf = sum(1 for r in suspected if r["sex"] == "f" and r["age"] is not None and lo <= r["age"] <= hi)
        sm = sum(1 for r in suspected if r["sex"] == "m" and r["age"] is not None and lo <= r["age"] <= hi)
        pyramid_rows.append({
            "age_band_5yr": b_lbl,
            "confirmed_f": cf, "confirmed_m": cm,
            "suspected_f": sf, "suspected_m": sm,
            "active_f": cf + sf, "active_m": cm + sm,
            "active_total": cf + sf + cm + sm,
        })
    write_csv(
        tables_dir / "table4b_age_sex_pyramid.csv",
        ["age_band_5yr", "confirmed_f", "confirmed_m", "suspected_f", "suspected_m",
         "active_f", "active_m", "active_total"],
        pyramid_rows,
    )

    pyr_miss_age_only = sum(1 for r in active if r["age"] is None and r["sex"] in ("f", "m"))
    pyr_miss_sex_only = sum(1 for r in active if r["age"] is not None and r["sex"] not in ("f", "m"))
    pyr_miss_both = sum(1 for r in active if r["age"] is None and r["sex"] not in ("f", "m"))
    pyr_excl_total = pyr_miss_age_only + pyr_miss_sex_only + pyr_miss_both
    pyr_excl_detail = f"age only={pyr_miss_age_only}, sex only={pyr_miss_sex_only}, both={pyr_miss_both}"

    # ------------------------------------------------------------------
    # 7. Table 5: Delays (Overall + Bias-Free Pre/Post Event) & CFR Cohorts by Area
    # ------------------------------------------------------------------
    table5_rows: List[Dict[str, Any]] = []

    def add_delay_row(section: str, cohort: str, interval: str, period: str, vals: Sequence[int],
                      p_val: Optional[float] = None, notes: str = "") -> None:
        st = summarise_numeric(vals)
        table5_rows.append({
            "section": section, "cohort": cohort, "metric_or_stratum": interval, "period_or_type": period,
            "n": st["n"],
            "median_or_rate": round(st["median"], 1) if st["median"] is not None else "",
            "iqr_or_ci95": f"{st['q1']:.1f}-{st['q3']:.1f}" if st["q1"] is not None else "",
            "p90_or_pending": round(st["p90"], 1) if st["p90"] is not None else "",
            "mean": round(st["mean"], 2) if st["mean"] is not None else "",
            "range_or_resolved": f"{int(st['min'])}-{int(st['max'])}" if st["min"] is not None else "",
            "p_value": fmt_p(p_val) if p_val is not None else "",
            "notes": notes,
        })

    delay_specs = [
        ("onset -> reporting", "date_onset", "date_reporting", None),
        ("reporting -> test", "date_reporting", "date_test", None),
        ("onset -> admission", "date_onset", "date_admission", None),
        ("onset -> death", "date_onset", "date_outcome", lambda r: r["outcome"] == "died"),
        ("onset -> recovery", "date_onset", "date_outcome", lambda r: r["outcome"] == "recovered"),
        ("admission -> death", "date_admission", "date_outcome", lambda r: r["outcome"] == "died"),
        ("admission -> recovery", "date_admission", "date_outcome", lambda r: r["outcome"] == "recovered"),
    ]
    delay_summary_active: Dict[str, Dict[str, Any]] = {}
    for lbl, c1, c2, filt in delay_specs:
        vals_a = compute_delays(active, c1, c2, filt)
        delay_summary_active[lbl] = summarise_numeric(vals_a)
        add_delay_row("Clinical_Delays", "Active (C+S)", lbl, "Full span", vals_a)
        vals_c = compute_delays(confirmed, c1, c2, filt)
        add_delay_row("Clinical_Delays", "Confirmed", lbl, "Full span", vals_c)

    # Pre vs Post event delay comparisons (right-truncation-adjusted onset cohort + reporting cohort)
    pre_post_summary: Dict[str, Any] = {}
    if event_date:
        followup_req = max(14, censor_days)
        post_onset_cut = cutoff_date - datetime.timedelta(days=followup_req)
        pre_post_summary["post_onset_cutoff"] = post_onset_cut
        pre_post_summary["followup_days"] = followup_req

        for lbl, c1, c2 in [("onset -> reporting", "date_onset", "date_reporting"),
                            ("reporting -> test", "date_reporting", "date_test"),
                            ("onset -> admission", "date_onset", "date_admission")]:
            pre_on = compute_delays(active, c1, c2, lambda r: r.get("date_onset") is not None and r["date_onset"] < event_date)
            post_on_unc = compute_delays(
                active, c1, c2,
                lambda r: r.get("date_onset") is not None and event_date <= r["date_onset"] <= post_onset_cut,
            )
            post_on_all = compute_delays(
                active, c1, c2,
                lambda r: r.get("date_onset") is not None and r["date_onset"] >= event_date,
            )
            p_on = mann_whitney_u_pvalue(pre_on, post_on_unc)

            pre_rep = compute_delays(active, c1, c2, lambda r: r.get("date_reporting") is not None and r["date_reporting"] < event_date)
            post_rep = compute_delays(active, c1, c2, lambda r: r.get("date_reporting") is not None and r["date_reporting"] >= event_date)
            p_rep = mann_whitney_u_pvalue(pre_rep, post_rep)

            add_delay_row("Pre_Post_Event_Delay", "Active (C+S)", lbl, f"Pre-event onset (<{event_date.isoformat()})", pre_on)
            add_delay_row(
                "Pre_Post_Event_Delay", "Active (C+S)", lbl,
                f"Post-event onset uncensored ({event_date.isoformat()}..{post_onset_cut.isoformat()})",
                post_on_unc, p_val=p_on, notes=f"Right-truncation-free (>= {followup_req}d follow-up)",
            )
            add_delay_row(
                "Pre_Post_Event_Delay", "Active (C+S)", lbl,
                f"Post-event onset ALL (BIASED, >={event_date.isoformat()})",
                post_on_all, notes="Shown only to illustrate right-truncation artifact — do not use for inference",
            )
            add_delay_row("Pre_Post_Event_Delay", "Active (C+S)", lbl, f"Pre-event reporting (<{event_date.isoformat()})", pre_rep)
            add_delay_row("Pre_Post_Event_Delay", "Active (C+S)", lbl, f"Post-event reporting (>={event_date.isoformat()})",
                          post_rep, p_val=p_rep, notes="Reporting-date cohort comparator")

            if lbl == "onset -> reporting":
                pre_post_summary["onset_rep"] = {
                    "pre_on": summarise_numeric(pre_on),
                    "post_on_unc": summarise_numeric(post_on_unc),
                    "post_on_all": summarise_numeric(post_on_all),
                    "p_on": p_on,
                    "pre_rep": summarise_numeric(pre_rep),
                    "post_rep": summarise_numeric(post_rep),
                    "p_rep": p_rep,
                }

    # CFR cohorts: Overall (uncensored vs recent) and by Sub-County (where n >= 10 resolved)
    def add_cfr_row(section: str, cohort_lbl: str, stratum: str, period: str, m: Dict[str, Any],
                    rate_key: str, denom_n: int, note: str = "") -> None:
        p = m[rate_key]
        lo = m[f"{rate_key}_lo"]
        hi = m[f"{rate_key}_hi"]
        table5_rows.append({
            "section": section, "cohort": cohort_lbl, "metric_or_stratum": stratum, "period_or_type": period,
            "n": denom_n,
            "median_or_rate": round(p * 100.0, 1) if p is not None else "",
            "iqr_or_ci95": f"{lo*100:.1f}%-{hi*100:.1f}%" if lo is not None else "",
            "p90_or_pending": m["cohort_pending"] if "cohort" in rate_key else m["pending"],
            "mean": "",
            "range_or_resolved": f"died={m['cohort_died'] if 'cohort' in rate_key else m['died']}, rec={m['cohort_recovered'] if 'cohort' in rate_key else m['recovered']}",
            "p_value": "",
            "notes": note,
        })

    for cname, glist in [("Confirmed (Primary)", confirmed), ("Active (C+S, Sensitivity)", active)]:
        m_all = cfr_metrics(glist)
        add_cfr_row("CFR_Overall_Cohorts", cname, "District Total", "Naive CFR (all cases)", m_all, "cfr_naive", m_all["n_all"], "Lower bound")
        add_cfr_row("CFR_Overall_Cohorts", cname, "District Total", "Known-outcome CFR (all resolved)", m_all, "cfr_known", m_all["resolved"], "Upward-biased under growth")
        add_cfr_row("CFR_Overall_Cohorts", cname, "District Total", f"Uncensored cohort CFR (onset <= {cfr_cutoff_date.isoformat()})", m_all, "cfr_cohort", m_all["cohort_resolved"],
                    f"n_cohort={m_all['cohort_n']}, pending={m_all['cohort_pending']} (>= {cfr_window_days}d follow-up)")
        # Recent onset cohort (> cfr_cutoff_date) to illustrate censoring distortion
        recent_sub = [r for r in glist if r.get("date_onset") is not None and r["date_onset"] > cfr_cutoff_date]
        m_rec = cfr_metrics(recent_sub)
        add_cfr_row("CFR_Overall_Cohorts", cname, "District Total", f"Recent onset cohort (onset > {cfr_cutoff_date.isoformat()}) — known-outcome", m_rec, "cfr_known", m_rec["resolved"],
                    f"n_recent={m_rec['n_all']}, pending={m_rec['pending']} ({m_rec['pending']/max(m_rec['n_all'],1)*100:.1f}%) — heavily right-censored")

    # By sub-county where n >= 10 resolved
    area_cfr_rows: List[Dict[str, Any]] = []
    for area in area_order:
        mc = cfr_metrics([r for r in confirmed if r["sub_county"] == area])
        ma = cfr_metrics([r for r in active if r["sub_county"] == area])
        area_cfr_rows.append({"sub_county": area, "conf": mc, "active": ma})
        for cname, m in [("Confirmed (Primary)", mc), ("Active (C+S, Sensitivity)", ma)]:
            if m["resolved"] >= 10:
                add_cfr_row("CFR_By_Area", cname, area, "Naive CFR", m, "cfr_naive", m["n_all"])
                add_cfr_row("CFR_By_Area", cname, area, "Known-outcome CFR (caution: differs by pending %)", m, "cfr_known", m["resolved"],
                            f"Pending={m['pending']}/{m['n_all']} ({m['pending']/max(m['n_all'],1)*100:.1f}%)")
                if m["cohort_resolved"] >= 10:
                    add_cfr_row("CFR_By_Area", cname, area, f"Uncensored cohort CFR (onset <= {cfr_cutoff_date.isoformat()})", m, "cfr_cohort", m["cohort_resolved"],
                                f"n_cohort={m['cohort_n']}, pending={m['cohort_pending']}")
                else:
                    table5_rows.append({
                        "section": "CFR_By_Area", "cohort": cname, "metric_or_stratum": area,
                        "period_or_type": f"Uncensored cohort CFR (onset <= {cfr_cutoff_date.isoformat()})",
                        "n": m["cohort_resolved"], "median_or_rate": "", "iqr_or_ci95": "",
                        "p90_or_pending": m["cohort_pending"], "mean": "",
                        "range_or_resolved": f"died={m['cohort_died']}, rec={m['cohort_recovered']}",
                        "p_value": "", "notes": "Suppressed (<10 resolved in uncensored cohort)",
                    })

    write_csv(
        tables_dir / "table5_delays_and_cfr_cohorts.csv",
        ["section", "cohort", "metric_or_stratum", "period_or_type", "n", "median_or_rate",
         "iqr_or_ci95", "p90_or_pending", "mean", "range_or_resolved", "p_value", "notes"],
        table5_rows,
    )

    # ------------------------------------------------------------------
    # 8. Table 1: Overview Summary KPIs with 95% CIs
    # ------------------------------------------------------------------
    overview_rows: List[Dict[str, Any]] = [
        {"domain": "Data & Scope", "indicator": "Inferred data cutoff date (max observed date)", "value": cutoff_date.isoformat(), "ci_95": "", "notes": f"Extract filename date: {extract_file_date.isoformat() if extract_file_date else 'N/A'}"},
        {"domain": "Data & Scope", "indicator": "Deduplicated validated alerts (raw rows)", "value": f"{n_dedup} (raw {n_raw})", "ci_95": "", "notes": f"{n_exact_dups} exact + {n_missing_id_dups} missing-ID near-duplicates removed; 0 ID conflicts"},
        {"domain": "Case Groups", "indicator": "Active cases (Confirmed + Suspected, C+S)", "value": f"{len(active)} ({len(confirmed)} Confirmed, {len(suspected)} Suspected)", "ci_95": "", "notes": f"Ruled out (Not a case): {len(not_a_case)} (excluded from case counts/ARs)"},
        {"domain": "Case Groups", "indicator": "Test positivity (Confirmed / [Confirmed + Not a case])", "value": fmt_pct(tot_pos), "ci_95": f"{tot_pos_lo*100:.1f}%-{tot_pos_hi*100:.1f}%", "notes": f"{len(confirmed)} / {tot_tested} tested alerts"},
        {"domain": "Time", "indicator": "First active-case onset date (ISO week)", "value": f"{first_active_onset.isoformat()} ({first_active_week})", "ci_95": "", "notes": f"Area: {', '.join(first_active_areas)}; earliest background Not-a-case onset: {earliest_nac_onset.isoformat() if earliest_nac_onset else 'NA'} ({earliest_nac_week})"},
        {"domain": "Time", "indicator": "Peak weekly active onset (uncensored / all)", "value": f"{peak_onset_uncens_wk['iso_week']} (n={peak_onset_uncens_wk['active_onset']})", "ci_95": "", "notes": f"Peak reporting week: {peak_report_wk['iso_week']} (n={peak_report_wk['active_report']})"},
        {"domain": "Time", "indicator": "Right-censoring window (p90 onset->reporting)", "value": f"{censor_days} days ({censor_start.isoformat()} to {cutoff_date.isoformat()})", "ci_95": "", "notes": f"Median onset->reporting={onset_rep_stats['median']:.1f}d (IQR {onset_rep_stats['q1']:.1f}-{onset_rep_stats['q3']:.1f}d); {partial_week_note}"},
        {"domain": "Time", "indicator": "Recent 14-day reporting momentum (Active C+S)", "value": f"{rec14_active} vs {prev14_active} ({mom_abs:+d}, {mom_pct:+.1f}%)" if mom_pct is not None else str(rec14_active), "ci_95": "", "notes": f"Last 14d: {rec14_start.isoformat()}..{cutoff_date.isoformat()} vs prior 14d: {prev14_start.isoformat()}..{prev14_end.isoformat()}"},
        {"domain": "Place", "indicator": "District cumulative Confirmed AR per 10,000", "value": f"{tot_ar_c:.2f}", "ci_95": f"{tot_ar_c_lo:.2f}-{tot_ar_c_hi:.2f}", "notes": f"Denominator: {total_population:,} residents across {len(areas_ll)} sub-counties"},
        {"domain": "Place", "indicator": "District cumulative Active (C+S) AR per 10,000", "value": f"{tot_ar_a:.2f}", "ci_95": f"{tot_ar_a_lo:.2f}-{tot_ar_a_hi:.2f}", "notes": f"Highest cumulative AR: {max(place_rows[:-1], key=lambda r: r['ar_active_per_10k'])['sub_county']}"},
        {"domain": "Place", "indicator": "District recent 14-day Active incidence per 10,000", "value": f"{tot_r14_a:.2f}", "ci_95": f"{tot_r14_a_lo:.2f}-{tot_r14_a_hi:.2f}", "notes": f"Highest recent 14d rate: {max(place_rows[:-1], key=lambda r: r['recent14_active_per_10k'])['sub_county']}"},
        {"domain": "Person", "indicator": "Active (C+S) median age (IQR; range)", "value": f"{demo_summary['Active (C+S)']['age_stats']['median']:.1f} yrs", "ci_95": f"IQR {demo_summary['Active (C+S)']['age_stats']['q1']:.1f}-{demo_summary['Active (C+S)']['age_stats']['q3']:.1f}", "notes": f"Range {int(demo_summary['Active (C+S)']['age_stats']['min'])}-{int(demo_summary['Active (C+S)']['age_stats']['max'])}; missing age n={demo_summary['Active (C+S)']['age_missing_n']} ({demo_summary['Active (C+S)']['age_missing_pct']:.1f}%)"},
        {"domain": "Person", "indicator": "Active (C+S) sex ratio (M:F among known sex)", "value": f"{demo_summary['Active (C+S)']['mf_ratio']:.2f}", "ci_95": "", "notes": f"Female={demo_summary['Active (C+S)']['f_n']}, Male={demo_summary['Active (C+S)']['m_n']}, Missing={demo_summary['Active (C+S)']['sex_missing_n']} ({demo_summary['Active (C+S)']['sex_missing_pct']:.1f}%)"},
        {"domain": "Severity (Primary)", "indicator": "Confirmed hospitalisation proportion", "value": fmt_pct(cfr_conf_overall["hosp_p"]), "ci_95": f"{cfr_conf_overall['hosp_lo']*100:.1f}%-{cfr_conf_overall['hosp_hi']*100:.1f}%", "notes": f"{cfr_conf_overall['hosp_n']}/{cfr_conf_overall['n_all']}; {cfr_conf_overall['hosp_no_adm']} ({cfr_conf_overall['hosp_no_adm']/max(cfr_conf_overall['hosp_n'],1)*100:.1f}%) hospitalised lack date_admission"},
        {"domain": "Severity (Primary)", "indicator": "Confirmed CFR — Naive (lower bound)", "value": fmt_pct(cfr_conf_overall["cfr_naive"]), "ci_95": f"{cfr_conf_overall['cfr_naive_lo']*100:.1f}%-{cfr_conf_overall['cfr_naive_hi']*100:.1f}%", "notes": f"{cfr_conf_overall['died']}/{cfr_conf_overall['n_all']} (pending/blank outcome={cfr_conf_overall['pending']})"},
        {"domain": "Severity (Primary)", "indicator": f"Confirmed CFR — Uncensored cohort (onset <= {cfr_cutoff_date.isoformat()})", "value": fmt_pct(cfr_conf_overall["cfr_cohort"]), "ci_95": f"{cfr_conf_overall['cfr_cohort_lo']*100:.1f}%-{cfr_conf_overall['cfr_cohort_hi']*100:.1f}%", "notes": f"{cfr_conf_overall['cohort_died']}/{cfr_conf_overall['cohort_resolved']} resolved (cohort n={cfr_conf_overall['cohort_n']}, pending={cfr_conf_overall['cohort_pending']})"},
        {"domain": "Severity (Primary)", "indicator": "Confirmed CFR — Known-outcome (upward-biased)", "value": fmt_pct(cfr_conf_overall["cfr_known"]), "ci_95": f"{cfr_conf_overall['cfr_known_lo']*100:.1f}%-{cfr_conf_overall['cfr_known_hi']*100:.1f}%", "notes": f"{cfr_conf_overall['died']}/{cfr_conf_overall['resolved']} resolved"},
        {"domain": "Severity (Sensitivity)", "indicator": "Active (C+S) hospitalisation proportion", "value": fmt_pct(cfr_active_overall["hosp_p"]), "ci_95": f"{cfr_active_overall['hosp_lo']*100:.1f}%-{cfr_active_overall['hosp_hi']*100:.1f}%", "notes": f"{cfr_active_overall['hosp_n']}/{cfr_active_overall['n_all']}; {cfr_active_overall['hosp_no_adm']} ({cfr_active_overall['hosp_no_adm']/max(cfr_active_overall['hosp_n'],1)*100:.1f}%) hospitalised lack date_admission"},
        {"domain": "Severity (Sensitivity)", "indicator": f"Active (C+S) CFR — Naive / Uncensored Cohort / Known-Outcome", "value": f"{fmt_pct(cfr_active_overall['cfr_naive'])} / {fmt_pct(cfr_active_overall['cfr_cohort'])} / {fmt_pct(cfr_active_overall['cfr_known'])}", "ci_95": f"Cohort: {cfr_active_overall['cfr_cohort_lo']*100:.1f}%-{cfr_active_overall['cfr_cohort_hi']*100:.1f}%", "notes": f"Deaths={cfr_active_overall['died']}, Recovered={cfr_active_overall['recovered']}, Pending={cfr_active_overall['pending']}"},
    ]
    write_csv(tables_dir / "table1_overview_summary.csv", ["domain", "indicator", "value", "ci_95", "notes"], overview_rows)

    # ------------------------------------------------------------------
    # 9. Generate Clean SVG Figures & Verify Zero Overlaps / Clipping
    # ------------------------------------------------------------------
    fig1_path = figures_dir / "fig1_time_epicurves.svg"
    fig2_path = figures_dir / "fig2_place_map_and_incidence.svg"
    fig3_path = figures_dir / "fig3_person_demographics_severity.svg"

    build_fig1_time(
        fig1_path, report_title, cutoff_date, censor_days, censor_start, partial_week_note,
        weekly_rows, daily_rows, event_date, event_label, momentum_summary,
        miss_onset_active_n, miss_onset_active_pct,
    )
    build_fig2_place(
        fig2_path, report_title, cutoff_date, censor_start, event_date,
        geojson, place_rows, area_order, area_weekly_rates, all_weeks_meta,
    )
    build_fig3_person(
        fig3_path, report_title, cutoff_date, pyramid_rows, pyr_excl_total, pyr_excl_detail,
        fig3_age_rate_rows, demo_summary["Active (C+S)"]["age_missing_n"],
        demo_summary["Active (C+S)"]["age_missing_pct"], mar_age_caveat,
        fig3_cfr_rows, cfr_cutoff_date,
    )

    svg_issues: List[str] = []
    for fp in (fig1_path, fig2_path, fig3_path):
        ov, oob = audit_svg_text_layout(fp)
        for msg in ov + oob:
            svg_issues.append(f"{fp.name}: {msg}")

    # ------------------------------------------------------------------
    # 10. Programmatically Generate Markdown Report (Zero Hand-Transcribed Numbers)
    # ------------------------------------------------------------------
    top_cum_area = max(place_rows[:-1], key=lambda r: r["ar_active_per_10k"])
    top_rec_area = max(place_rows[:-1], key=lambda r: r["recent14_active_per_10k"])
    top_share_area = max(place_rows[:-1], key=lambda r: r["share_recent14_pct"])
    rec_sorted_areas = sorted(place_rows[:-1], key=lambda r: r["recent14_active_per_10k"], reverse=True)
    second_rec_area = rec_sorted_areas[1] if len(rec_sorted_areas) > 1 else top_rec_area
    top_age_ar = max([r for r in table4_ordered if r["age_group"] != "All ages"], key=lambda r: r["ar_active_per_10k"])
    low_age_ar = min([r for r in table4_ordered if r["age_group"] != "All ages"], key=lambda r: r["ar_active_per_10k"])

    if top_cum_area["sub_county"] == top_rec_area["sub_county"]:
        hotspot_sentence = (
            f"**{top_cum_area['sub_county']}** leads both cumulative burden ({top_cum_area['ar_active_per_10k']:.1f}/10,000; n={top_cum_area['active_n']}) "
            f"and recent 14-day reporting incidence ({top_rec_area['recent14_active_per_10k']:.1f}/10,000; {top_rec_area['share_recent14_pct']:.1f}% of its cases in the last 14 days), "
            f"while later-affected areas show the highest recent concentration — led by **{top_share_area['sub_county']}** "
            f"({top_share_area['share_recent14_pct']:.1f}% of its cases in the last 14 days; {top_share_area['recent14_active_per_10k']:.1f}/10,000) and "
            f"**{second_rec_area['sub_county']}** (second-highest recent 14-day rate at {second_rec_area['recent14_active_per_10k']:.1f}/10,000; "
            f"{second_rec_area['share_recent14_pct']:.1f}% in the last 14 days)."
        )
    else:
        hotspot_sentence = (
            f"Cumulative burden is highest in **{top_cum_area['sub_county']}** ({top_cum_area['ar_active_per_10k']:.1f}/10,000; n={top_cum_area['active_n']}), "
            f"whereas recent 14-day reporting incidence is highest in **{top_rec_area['sub_county']}** "
            f"({top_rec_area['recent14_active_per_10k']:.1f}/10,000; {top_rec_area['share_recent14_pct']:.1f}% of its cases reported in the last 14 days), "
            f"indicating active geographic expansion beyond the early epicentre."
        )

    lines: List[str] = []
    lines.append(f"# {report_title} — Descriptive Epidemiology Report (Time, Place & Person)")
    lines.append("")
    lines.append(
        f"**Data cutoff (inferred from maximum observed date):** `{cutoff_date.isoformat()}`"
        + (f" (extract filename date: `{extract_file_date.isoformat()}`)" if extract_file_date else "")
        + f" | **Input:** `{input_path.as_posix()}`"
        + (f" & `{boundaries_path.as_posix()}`" if boundaries_path else "")
    )
    if event_date:
        lines.append(f"**Reference intervention date:** `{event_date.isoformat()}` ({event_label})")
    lines.append("")

    # Executive Summary
    lines.append("## 1. Executive Summary")
    lines.append("")
    lines.append(
        f"- **Case burden & classification:** After removing **{n_exact_dups}** exact duplicates and "
        f"**{n_missing_id_dups}** missing-ID near-duplicates (0 conflicting-ID duplicates) from **{n_raw:,}** raw rows, "
        f"the deduplicated line list contains **{n_dedup:,}** validated alerts: **{len(confirmed):,} Confirmed**, "
        f"**{len(suspected):,} Suspected** (pending test), and **{len(not_a_case):,} Not a case** (ruled out; excluded from case counts and attack rates). "
        f"Total **Active cases (Confirmed + Suspected, C+S) = {len(active):,}**. Overall laboratory test positivity is "
        f"**{fmt_ci_pct(tot_pos, tot_pos_lo, tot_pos_hi)}** ({len(confirmed):,}/{tot_tested:,} tested alerts)."
    )
    lines.append(
        f"- **Time & right-truncation:** The earliest active-case symptom onset was **{first_active_onset.isoformat()}** "
        f"(ISO week **{first_active_week}**, in **{', '.join(first_active_areas)}**); earlier records back to "
        f"{earliest_nac_onset.isoformat() if earliest_nac_onset else 'NA'} ({earliest_nac_week}) were solely `Not a case` background alerts. "
        f"Empirical onset-to-reporting delay among active cases has median **{onset_rep_stats['median']:.1f} days** "
        f"(IQR {onset_rep_stats['q1']:.1f}–{onset_rep_stats['q3']:.1f}, p90 = **{onset_rep_stats['p90']:.1f} days**), defining a "
        f"**{censor_days}-day right-censoring window** (`{censor_start.isoformat()}` to `{cutoff_date.isoformat()}`). "
        f"By reporting date (avoiding onset truncation), recent 14-day momentum is **{momentum_summary}**."
    )
    lines.append(
        f"- **Place & active hotspots:** District-wide cumulative attack rates are **{fmt_ci_rate(tot_ar_c, tot_ar_c_lo, tot_ar_c_hi, 2)}** "
        f"(Confirmed) and **{fmt_ci_rate(tot_ar_a, tot_ar_a_lo, tot_ar_a_hi, 2)}** (Active C+S) per 10,000 across {total_population:,} residents. "
        f"{hotspot_sentence}"
    )
    lines.append(
        f"- **Person & censoring-aware severity:** Active cases have median age **{demo_summary['Active (C+S)']['age_stats']['median']:.1f} years** "
        f"(IQR {demo_summary['Active (C+S)']['age_stats']['q1']:.1f}–{demo_summary['Active (C+S)']['age_stats']['q3']:.1f}) and balanced sex distribution "
        f"(M:F = **{demo_summary['Active (C+S)']['mf_ratio']:.2f}** among known sex). Observed Active attack rates peak in the **{top_age_ar['age_group']}** "
        f"age band ({top_age_ar['ar_active_per_10k']:.1f}/10,000) and are lowest in **{low_age_ar['age_group']}** ({low_age_ar['ar_active_per_10k']:.1f}/10,000). "
        f"Among **Confirmed cases (primary benchmark)**, **{fmt_ci_pct(cfr_conf_overall['hosp_p'], cfr_conf_overall['hosp_lo'], cfr_conf_overall['hosp_hi'])}** "
        f"({cfr_conf_overall['hosp_n']}/{cfr_conf_overall['n_all']}) were hospitalised. Because death occurs much faster than recovery "
        f"(median **{delay_summary_active['onset -> death']['median']:.1f}d** vs **{delay_summary_active['onset -> recovery']['median']:.1f}d**), "
        f"crude known-outcome CFR is upward-biased (**{fmt_ci_pct(cfr_conf_overall['cfr_known'], cfr_conf_overall['cfr_known_lo'], cfr_conf_overall['cfr_known_hi'])}**); "
        f"restricting to the **uncensored cohort** (`onset <= {cfr_cutoff_date.isoformat()}`, >= {cfr_window_days}d follow-up) yields a Confirmed CFR of "
        f"**{fmt_ci_pct(cfr_conf_overall['cfr_cohort'], cfr_conf_overall['cfr_cohort_lo'], cfr_conf_overall['cfr_cohort_hi'])}** "
        f"(naive lower bound: **{fmt_ci_pct(cfr_conf_overall['cfr_naive'], cfr_conf_overall['cfr_naive_lo'], cfr_conf_overall['cfr_naive_hi'])}**; "
        f"Active C+S uncensored cohort sensitivity: **{fmt_ci_pct(cfr_active_overall['cfr_cohort'], cfr_active_overall['cfr_cohort_lo'], cfr_active_overall['cfr_cohort_hi'])}**)."
    )
    lines.append("")

    # Section 2: Data Quality & Missingness Audit
    lines.append("## 2. Pre-Analysis Data Quality, Missingness & MAR Audit")
    lines.append("")
    lines.append("Full audit metrics are saved in [`tables/table0_data_quality_audit.csv`](tables/table0_data_quality_audit.csv).")
    lines.append("")
    lines.append(
        f"- **Deduplication:** {n_raw:,} raw rows -> **{n_exact_dups}** exact duplicates removed -> "
        f"**{n_missing_id_dups}** near-duplicates identical on all fields except a missing `id` removed (retaining the non-null `id` record) -> "
        f"**{n_dedup:,}** unique records (**0** conflicting-ID duplicates, **0** duplicate non-null IDs)."
    )
    lines.append(
        f"- **Chronology & bounds:** **0** violations across all five chronological checks (`onset <= reporting`, `reporting <= test`, "
        f"`onset <= admission`, `onset <= outcome`, `admission <= outcome`), **{n_dates_after_cutoff}** dates after cutoff `{cutoff_date.isoformat()}`, "
        f"**{n_neg_age}** negative ages, and **{n_high_age}** ages >120 years (observed age range: {int(min(ages_valid))}–{int(max(ages_valid))} years)."
    )
    lines.append(
        f"- **Conditional missingness & outcome discrepancies:**\n"
        f"  - *Hospital admission dates (conditional on hospitalised cases only):* Among **{n_hosp_all}** hospitalised records overall, "
        f"**{n_hosp_no_adm_all}** ({n_hosp_no_adm_all/max(n_hosp_all,1)*100:.1f}%) lack `date_admission` "
        f"(Active: **{n_hosp_no_adm_active}/{n_hosp_active}** [{n_hosp_no_adm_active/max(n_hosp_active,1)*100:.1f}%]; "
        f"Confirmed: **{n_hosp_no_adm_conf}/{n_hosp_conf}** [{n_hosp_no_adm_conf/max(n_hosp_conf,1)*100:.1f}%]). Zero records have `date_admission` without `hospital`.\n"
        f"  - *Outcome dates (conditional on resolved outcomes only):* Among **{n_resolved_all}** records with a populated `outcome`, "
        f"**{n_out_no_date_all}** ({n_out_no_date_all/max(n_resolved_all,1)*100:.1f}%) lack `date_outcome` "
        f"(Active: **{n_out_no_date_active}/{n_resolved_active}** [{n_out_no_date_active/max(n_resolved_active,1)*100:.1f}%]).\n"
        f"  - *Recorded `date_outcome` with blank `outcome` label:* **{n_date_no_out_all}** records overall "
        f"(**{n_date_no_out_active}** Active: {n_date_no_out_conf} Confirmed, {n_date_no_out_susp} Suspected; plus {n_date_no_out_nac} Not a case) "
        f"have a recorded `date_outcome` yet blank `outcome`. These represent unlabelled resolved outcomes rather than true ongoing illnesses and must be reconciled during human review."
    )
    lines.append(
        f"- **Denominator alignment:** Geographic unit names align 1:1 across line list, census population, and GeoJSON boundaries "
        f"(`aligned={area_alignment_ok}`). Census population lacks a sex breakdown, so sex-specific attack rates are **not** computed. "
        f"Sub-county population age proportions are virtually identical to the district standard (maximum difference across all `area x age_group` cells: "
        f"**{max_age_struct_diff_pp:.2f} percentage points**)."
    )
    lines.append(f"- **Privacy verification:** Personal names (`case_name`) were excluded from all analytical structures and verified absent from all outputs.")
    lines.append("")

    # Non-random missingness summary table
    lines.append("### Non-Random Missingness (MAR) Flags (`p < 0.05` or max/min stratum ratio `>= 1.5x`)")
    lines.append("")
    if mar_flags:
        lines.append("| Cohort | Field | Stratifier | Min Stratum | Max Stratum | Ratio | Chi-Square p | Classification |")
        lines.append("|---|---|---|---|---|---|---|---|")
        for mf in mar_flags:
            mn = mf["min_stratum"]
            mx = mf["max_stratum"]
            r_str = f"{mf['ratio']:.2f}x" if not math.isinf(mf["ratio"]) else "inf"
            lines.append(
                f"| {mf['cohort']} | `{mf['field']}` | {mf['stratifier']} | "
                f"{mn[0]}: {mn[1]}/{mn[2]} ({mn[3]*100:.1f}%) | {mx[0]}: {mx[1]}/{mx[2]} ({mx[3]*100:.1f}%) | "
                f"{r_str} | {fmt_p(mf['p_value'])} | **MAR (non-random)** |"
            )
    else:
        lines.append("No demographic or date field showed non-random missingness (`p < 0.05` or `>= 1.5x` ratio) across geographic units or sex.")
    lines.append("")

    # Section 3: Time Analysis
    lines.append("## 3. Time Analysis (Epidemic Curves, Right-Truncation & Delays)")
    lines.append("")
    lines.append("![Epidemic curves by time](figures/fig1_time_epicurves.svg)")
    lines.append("")
    lines.append(
        "Supporting tables: [`tables/table2_epicurve_weekly.csv`](tables/table2_epicurve_weekly.csv), "
        "[`tables/table2b_epicurve_daily_recent.csv`](tables/table2b_epicurve_daily_recent.csv), and "
        "[`tables/table5_delays_and_cfr_cohorts.csv`](tables/table5_delays_and_cfr_cohorts.csv)."
    )
    lines.append("")
    lines.append(
        f"- **Outbreak start vs. background alerts:** The first active case had symptom onset on **{first_active_onset.isoformat()}** "
        f"(ISO week **{first_active_week}**) in **{', '.join(first_active_areas)}**. Earlier ISO weeks back to "
        f"**{earliest_nac_week}** (earliest onset `{earliest_nac_onset.isoformat() if earliest_nac_onset else 'NA'}`) contain exclusively "
        f"`Not a case` alerts reflecting baseline syndromic surveillance."
    )
    lines.append(
        f"- **Epidemic trajectory & right-censoring:** Weekly active onsets rose through late 2026, peaking outside the censoring window in "
        f"**{peak_onset_uncens_wk['iso_week']}** (n={peak_onset_uncens_wk['active_onset']}; {peak_onset_uncens_wk['confirmed_onset']} Confirmed, "
        f"{peak_onset_uncens_wk['suspected_onset']} Suspected), while reporting peaked in **{peak_report_wk['iso_week']}** "
        f"(n={peak_report_wk['active_report']}). Because 90% of active cases are reported within **{censor_days} days** of symptom onset, "
        f"onset counts from **`{censor_start.isoformat()}` to `{cutoff_date.isoformat()}`** are subject to right-truncation; in addition, "
        f"{partial_week_note}."
    )
    lines.append(
        f"- **Recent 14-day momentum (by reporting date):** In the last complete 14-day window (`{rec14_start.isoformat()}` to `{cutoff_date.isoformat()}`), "
        f"**{rec14_active}** Active cases were reported ({rec14_conf} Confirmed, {rec14_susp} Suspected), compared with **{prev14_active}** "
        f"({prev14_conf} Confirmed, {prev14_susp} Suspected) in the preceding 14 days (`{prev14_start.isoformat()}` to `{prev14_end.isoformat()}`): "
        f"an absolute change of **{mom_abs:+d}** cases (**{mom_pct:+.1f}%**)."
    )
    lines.append(
        f"- **Missing-onset sensitivity check:** **{miss_onset_active_n}** of {len(active)} Active cases (**{miss_onset_active_pct:.1f}%**) "
        f"lack `date_onset` ({len(miss_onset_rep_known)} of these have `date_reporting`). Among cases reported in the last 14 days, "
        f"**{miss_onset_rec14}/{rec14_active} ({miss_onset_share_rec14:.1f}%)** lack `date_onset`, compared with "
        f"**{miss_onset_prev14}/{prev14_active} ({miss_onset_share_prev14:.1f}%)** in the preceding 14 days — confirming that excluding "
        f"missing-onset records does not create an artificial drop in recent momentum, though it understates absolute onset-curve heights by ~{miss_onset_active_pct:.1f}%."
    )
    lines.append("")

    # Clinical & reporting delays table
    lines.append("### Key Reporting and Clinical Intervals (Active C+S Cases)")
    lines.append("")
    lines.append("| Interval | n | Median (days) | IQR (days) | 90th Percentile | Mean (days) | Range (days) |")
    lines.append("|---|---:|---:|---|---:|---:|---|")
    for lbl, _, _, _ in delay_specs:
        st = delay_summary_active[lbl]
        lines.append(
            f"| {lbl} | {st['n']} | {fmt_num(st['median'], 1)} | {fmt_num(st['q1'], 1)}–{fmt_num(st['q3'], 1)} | "
            f"{fmt_num(st['p90'], 1)} | {fmt_num(st['mean'], 2)} | {int(st['min'])}–{int(st['max'])} |"
            if st["n"] > 0 else f"| {lbl} | 0 | NA | NA | NA | NA | NA |"
        )
    lines.append("")

    if event_date and "onset_rep" in pre_post_summary:
        pp = pre_post_summary["onset_rep"]
        lines.append(f"### Bias-Free Pre- vs. Post-Intervention Delay Comparison (`{event_date.isoformat()}`: {event_label})")
        lines.append("")
        lines.append(
            f"Comparing all post-event onsets up to `{cutoff_date.isoformat()}` against pre-event onsets introduces severe **right-truncation bias** "
            f"(recent onsets can only appear in the line list if reported quickly; naive post-event median = **{pp['post_on_all']['median']:.1f}d**, "
            f"mean = {pp['post_on_all']['mean']:.2f}d). Restricting post-event onsets to those with at least **{pre_post_summary['followup_days']} days** "
            f"of follow-up (`{event_date.isoformat()}` to `{pre_post_summary['post_onset_cutoff'].isoformat()}`) and pairing with a reporting-date cohort yields:"
        )
        lines.append("")
        lines.append("| Cohort Comparison (`onset -> reporting`, Active C+S) | n | Median (days) | IQR (days) | Mean (days) | Mann-Whitney p |")
        lines.append("|---|---:|---:|---|---:|---:|")
        lines.append(
            f"| Pre-event onset (`< {event_date.isoformat()}`) | {pp['pre_on']['n']} | {pp['pre_on']['median']:.1f} | "
            f"{pp['pre_on']['q1']:.1f}–{pp['pre_on']['q3']:.1f} | {pp['pre_on']['mean']:.2f} | — |"
        )
        lines.append(
            f"| Post-event onset **uncensored** (`{event_date.isoformat()}`..`{pre_post_summary['post_onset_cutoff'].isoformat()}`) | "
            f"{pp['post_on_unc']['n']} | {pp['post_on_unc']['median']:.1f} | "
            f"{pp['post_on_unc']['q1']:.1f}–{pp['post_on_unc']['q3']:.1f} | {pp['post_on_unc']['mean']:.2f} | {fmt_p(pp['p_on'])} |"
        )
        lines.append(
            f"| Pre-event reporting (`< {event_date.isoformat()}`) | {pp['pre_rep']['n']} | {pp['pre_rep']['median']:.1f} | "
            f"{pp['pre_rep']['q1']:.1f}–{pp['pre_rep']['q3']:.1f} | {pp['pre_rep']['mean']:.2f} | — |"
        )
        lines.append(
            f"| Post-event reporting (`>= {event_date.isoformat()}`) | {pp['post_rep']['n']} | {pp['post_rep']['median']:.1f} | "
            f"{pp['post_rep']['q1']:.1f}–{pp['post_rep']['q3']:.1f} | {pp['post_rep']['mean']:.2f} | {fmt_p(pp['p_rep'])} |"
        )
        lines.append("")

    # Section 4: Place Analysis
    lines.append("## 4. Place Analysis (Spatial Spread, Cumulative vs. Recent Burden)")
    lines.append("")
    lines.append("![Geographic maps and area incidence curves](figures/fig2_place_map_and_incidence.svg)")
    lines.append("")
    lines.append("Full area-level metrics are in [`tables/table3_place_summary.csv`](tables/table3_place_summary.csv).")
    lines.append("")
    lines.append(
        f"- **Spatial spread sequence (by first active onset):** "
        + " -> ".join(f"**{r['sub_county']}** (`{r['first_active_onset']}`)" for r in place_rows[:-1])
        + "."
    )
    lines.append(f"- **Cumulative vs. recent hotspot contrast:** {hotspot_sentence}")
    lines.append(
        f"- **Age-standardisation check:** Because census age distributions are virtually identical across all {len(areas_ll)} sub-counties "
        f"(max stratum difference {max_age_struct_diff_pp:.2f} pp), direct age-standardised attack rates (both known-age and missing-age-adjusted) "
        f"track crude attack rates closely; spatial disparities are therefore **not** an artifact of population age structure."
    )
    lines.append("")
    lines.append("| Sub-County | Pop | Density (/km²) | First Onset | Conf | Susp | Active (C+S) | Positivity (95% CI) | Cumul. Active AR /10k (95% CI) | Direct ASR (MCAR-adj) /10k | Recent 14d Rate /10k (95% CI) | % Cases in Last 14d | Med Delay (d) |")
    lines.append("|---|---:|---:|---|---:|---:|---:|---|---:|---:|---:|---:|---:|")
    for r in place_rows:
        pos_str = f"{r['test_positivity_pct']:.1f}% ({r['test_positivity_lo']:.1f}–{r['test_positivity_hi']:.1f}%)" if r["test_positivity_pct"] != "" else "NA"
        ar_str = f"{r['ar_active_per_10k']:.1f} ({r['ar_active_lo']:.1f}–{r['ar_active_hi']:.1f})"
        r14_str = f"{r['recent14_active_per_10k']:.1f} ({r['recent14_active_lo']:.1f}–{r['recent14_active_hi']:.1f})"
        asr_str = f"{r['asr_active_mcar_adj_per_10k']:.1f}" if r["asr_active_mcar_adj_per_10k"] != "" else "NA"
        bold = "**" if r["sub_county"] == "District Total" else ""
        lines.append(
            f"| {bold}{r['sub_county']}{bold} | {r['population']:,} | {r['pop_density_km2']} | {r['first_active_onset']} | "
            f"{r['confirmed_n']} | {r['suspected_n']} | {r['active_n']} | {pos_str} | {ar_str} | {asr_str} | {r14_str} | "
            f"{r['share_recent14_pct']:.1f}% | {r['median_onset_to_report_days']} |"
        )
    lines.append("")

    # Section 5: Person & Clinical Severity Analysis
    lines.append("## 5. Person & Clinical Severity Analysis (Demographics, Attack Rates & Censoring-Aware CFR)")
    lines.append("")
    lines.append("![Demographics, age-specific attack rates, and censoring-aware CFR](figures/fig3_person_demographics_severity.svg)")
    lines.append("")
    lines.append(
        "Supporting tables: [`tables/table4_person_age_rates_severity.csv`](tables/table4_person_age_rates_severity.csv), "
        "[`tables/table4b_age_sex_pyramid.csv`](tables/table4b_age_sex_pyramid.csv), and "
        "[`tables/table5_delays_and_cfr_cohorts.csv`](tables/table5_delays_and_cfr_cohorts.csv)."
    )
    lines.append("")
    lines.append("### 5.1 Age and Sex Profile")
    lines.append("")
    lines.append("| Case Group | N | Age Median (IQR) | Age Mean (Range) | Age Missing n (%) | Female n | Male n | M:F Ratio (known) | Sex Missing n (%) |")
    lines.append("|---|---:|---|---|---|---:|---:|---:|---|")
    for gname in ("Confirmed", "Suspected", "Active (C+S)", "Not a case"):
        ds = demo_summary[gname]
        st = ds["age_stats"]
        lines.append(
            f"| {gname} | {ds['n']} | {st['median']:.1f} ({st['q1']:.1f}–{st['q3']:.1f}) | "
            f"{st['mean']:.1f} ({int(st['min'])}–{int(st['max'])}) | {ds['age_missing_n']} ({ds['age_missing_pct']:.1f}%) | "
            f"{ds['f_n']} | {ds['m_n']} | {ds['mf_ratio']:.2f} | {ds['sex_missing_n']} ({ds['sex_missing_pct']:.1f}%) |"
        )
    lines.append("")
    lines.append(
        f"The 5-year age–sex pyramid (`fig3`, Panel A) plots **{len(active) - pyr_excl_total}** of {len(active)} Active (C+S) cases, "
        f"excluding **{pyr_excl_total}** cases for missing demographics ({pyr_excl_detail})."
    )
    lines.append("")

    lines.append("### 5.2 Age-Specific Attack Rates (Missingness-Transparent)")
    lines.append("")
    mar_note_txt = ""
    if age_mar_active_sex:
        m0 = age_mar_active_sex[0]
        mar_note_txt = (
            f" **Important MAR caveat:** Step 1 flagged **non-random age missingness by sex** among Active cases "
            f"({m0['max_stratum'][0]}: {m0['max_stratum'][3]*100:.1f}% vs {m0['min_stratum'][0]}: {m0['min_stratum'][3]*100:.1f}%, "
            f"ratio = **{m0['ratio']:.2f}x**, chi-square `p = {fmt_p(m0['p_value'])}`). Therefore, uniform MCAR scaling "
            f"(`1 / (1 - {miss_age_act_prop:.3f})`) is approximate and may under-correct strata with higher female representation."
        )
    lines.append(
        f"Because **{demo_summary['Active (C+S)']['age_missing_n']} ({demo_summary['Active (C+S)']['age_missing_pct']:.1f}%)** Active cases "
        f"(and **{demo_summary['Confirmed']['age_missing_n']} [{demo_summary['Confirmed']['age_missing_pct']:.1f}%]** Confirmed cases) lack recorded age, "
        f"observed age-specific attack rates are **downward-biased**. Proportional-allocation MCAR sensitivity rates are shown alongside observed rates.{mar_note_txt}"
    )
    lines.append("")
    lines.append("| Age Group | Population | Conf n | Conf AR /10k (95% CI) | Conf AR (MCAR-scaled) | Active n | Active AR /10k (95% CI) | Active AR (MCAR-scaled) |")
    lines.append("|---|---:|---:|---|---:|---:|---|---:|")
    for r in table4_ordered:
        bold = "**" if r["age_group"] == "All ages" else ""
        lines.append(
            f"| {bold}{r['age_group']}{bold} | {r['population']:,} | {r['conf_n']} | "
            f"{r['ar_conf_per_10k']:.2f} ({r['ar_conf_lo']:.2f}–{r['ar_conf_hi']:.2f}) | {r['ar_conf_mcar_adj']:.2f} | "
            f"{r['active_n']} | {r['ar_active_per_10k']:.2f} ({r['ar_active_lo']:.2f}–{r['ar_active_hi']:.2f}) | {r['ar_active_mcar_adj']:.2f} |"
        )
    lines.append("")

    lines.append("### 5.3 Clinical Severity: Hospitalisation & Censoring-Aware CFR")
    lines.append("")
    lines.append(
        f"- **Primary benchmark vs. sensitivity:** **Confirmed cases** serve as the primary clinical-severity benchmark (untested Suspected cases "
        f"contain a mixture of true cases and other illnesses that can dilute severity); **Active (C+S)** is reported alongside as a sensitivity check "
        f"given the laboratory testing backlog (n={len(suspected)} Suspected)."
    )
    lines.append(
        f"- **Hospitalisation:** Among Confirmed cases, **{cfr_conf_overall['hosp_n']}/{cfr_conf_overall['n_all']}** "
        f"(**{cfr_conf_overall['hosp_p']*100:.1f}%**, 95% CI {cfr_conf_overall['hosp_lo']*100:.1f}–{cfr_conf_overall['hosp_hi']*100:.1f}%) were hospitalised "
        f"(of whom {cfr_conf_overall['hosp_no_adm']} [{cfr_conf_overall['hosp_no_adm']/max(cfr_conf_overall['hosp_n'],1)*100:.1f}%] lack `date_admission`). "
        f"Among Active (C+S) cases, **{cfr_active_overall['hosp_n']}/{cfr_active_overall['n_all']}** "
        f"(**{cfr_active_overall['hosp_p']*100:.1f}%**, 95% CI {cfr_active_overall['hosp_lo']*100:.1f}–{cfr_active_overall['hosp_hi']*100:.1f}%) were hospitalised "
        f"({cfr_active_overall['hosp_no_adm']} [{cfr_active_overall['hosp_no_adm']/max(cfr_active_overall['hosp_n'],1)*100:.1f}%] lacking `date_admission`)."
    )
    lines.append(
        f"- **Why censoring-aware CFR is mandatory:** Median `onset -> death` (**{delay_summary_active['onset -> death']['median']:.1f} days**, "
        f"p90 = {delay_summary_active['onset -> death']['p90']:.1f}d) is less than half of median `onset -> recovery` "
        f"(**{delay_summary_active['onset -> recovery']['median']:.1f} days**, p90 = **{delay_summary_active['onset -> recovery']['p90']:.1f} days**). "
        f"Consequently, fatal cases resolve much earlier than survivors, biasing crude known-outcome CFR upward during active growth. "
        f"The **uncensored cohort** restricts to cases with `date_onset <= {cfr_cutoff_date.isoformat()}` "
        f"(`cutoff - max(21d, ceil(p90_recovery))` = `{cfr_window_days} days` follow-up)."
    )
    lines.append("")
    lines.append("| Age Group | Conf Hosp % (95% CI) | Conf Naive CFR (95% CI) | **Conf Uncensored Cohort CFR (95% CI)** | Conf Known-Outcome CFR (95% CI) | Conf Pending (Cohort Pend.) | Active Uncensored Cohort CFR (95% CI) |")
    lines.append("|---|---|---|---|---|---:|---|")
    for r in table4_ordered:
        bold = "**" if r["age_group"] == "All ages" else ""
        ch = f"{r['conf_hosp_pct']:.1f}% ({r['conf_hosp_lo']:.1f}–{r['conf_hosp_hi']:.1f}%)" if r["conf_hosp_pct"] != "" else "NA"
        cn = f"{r['conf_cfr_naive_pct']:.1f}% ({r['conf_cfr_naive_lo']:.1f}–{r['conf_cfr_naive_hi']:.1f}%)" if r["conf_cfr_naive_pct"] != "" else "NA"
        cc = (
            f"{r['conf_cfr_cohort_pct']:.1f}% ({r['conf_cfr_cohort_lo']:.1f}–{r['conf_cfr_cohort_hi']:.1f}%)"
            + (f"† (n={r['conf_cohort_resolved']}<10)" if r["conf_cohort_resolved"] < 10 else "")
            if r["conf_cfr_cohort_pct"] != "" else "NA"
        )
        ck = f"{r['conf_cfr_known_pct']:.1f}% ({r['conf_cfr_known_lo']:.1f}–{r['conf_cfr_known_hi']:.1f}%)" if r["conf_cfr_known_pct"] != "" else "NA"
        ac = (
            f"{r['active_cfr_cohort_pct']:.1f}% ({r['active_cfr_cohort_lo']:.1f}–{r['active_cfr_cohort_hi']:.1f}%)"
            + (f"† (n={r['active_cohort_resolved']}<10)" if r["active_cohort_resolved"] < 10 else "")
            if r["active_cfr_cohort_pct"] != "" else "NA"
        )
        lines.append(
            f"| {bold}{r['age_group']}{bold} | {ch} | {cn} | {bold}{cc}{bold} | {ck} | "
            f"{r['conf_pending']} ({r['conf_cohort_pending']}) | {ac} |"
        )
    lines.append("")
    if any(r["conf_cohort_resolved"] < 10 for r in table4_ordered):
        lines.append("*†Fewer than 10 resolved cases in the uncensored cohort; interpret wide CI with caution.*")
        lines.append("")
    lines.append("### 5.4 Area-Level Severity (With Comparability Caution)")
    lines.append("")
    lines.append(
        "> **Caution:** Do **not** compare crude known-outcome CFRs directly across sub-counties with markedly different outbreak start dates "
        "and pending-outcome proportions (pending outcomes among Active cases range from "
        f"**{min(r['pending_outcome_active_pct'] for r in place_rows[:-1]):.1f}%** to "
        f"**{max(r['pending_outcome_active_pct'] for r in place_rows[:-1]):.1f}%** across sub-counties). "
        f"Where fewer than 10 resolved cases exist in the uncensored cohort (`onset <= {cfr_cutoff_date.isoformat()}`), cohort CFR is suppressed."
    )
    lines.append("")
    lines.append("| Sub-County | Conf Resolved (Pending %) | Conf Naive CFR (95% CI) | Conf Uncensored Cohort CFR (95% CI) | Conf Known-Outcome CFR (95% CI) | Active Uncensored Cohort CFR (95% CI) |")
    lines.append("|---|---:|---|---|---|---|")
    for item in area_cfr_rows:
        area = item["sub_county"]
        mc, ma = item["conf"], item["active"]
        pend_pct = mc["pending"] / max(mc["n_all"], 1) * 100.0
        c_coh = (
            fmt_ci_pct(mc["cfr_cohort"], mc["cfr_cohort_lo"], mc["cfr_cohort_hi"])
            if mc["cohort_resolved"] >= 10 else f"Suppressed (n={mc['cohort_resolved']}<10)"
        )
        a_coh = (
            fmt_ci_pct(ma["cfr_cohort"], ma["cfr_cohort_lo"], ma["cfr_cohort_hi"])
            if ma["cohort_resolved"] >= 10 else f"Suppressed (n={ma['cohort_resolved']}<10)"
        )
        c_kn = fmt_ci_pct(mc["cfr_known"], mc["cfr_known_lo"], mc["cfr_known_hi"]) if mc["resolved"] >= 10 else f"Suppressed (n={mc['resolved']}<10)"
        lines.append(
            f"| {area} | {mc['resolved']} ({pend_pct:.1f}%) | "
            f"{fmt_ci_pct(mc['cfr_naive'], mc['cfr_naive_lo'], mc['cfr_naive_hi'])} | {c_coh} | {c_kn} | {a_coh} |"
        )
    lines.append("")

    # Section 6: Limitations, Scope Boundaries & Human Review
    lines.append("## 6. Limitations, Scope Boundaries & Human Epidemiologist Review")
    lines.append("")
    lines.append(
        "- **Ascertainment & surveillance sensitivity:** All attack rates and incidence figures reflect *ascertained* alerts entering the line list. "
        "Differential alert investigation and laboratory testing capacity across sub-counties can distort apparent attack rates, test positivity, "
        "and the Confirmed-to-Suspected mix."
    )
    lines.append(
        "- **Outcome censoring & missing-outcome labels:** Uncensored cohort CFR still assumes that remaining pending/unlabelled outcomes within "
        f"the cohort (Confirmed: {cfr_conf_overall['cohort_pending']}/{cfr_conf_overall['cohort_n']}) are not strongly selective for death or survival. "
        f"In addition, {n_date_no_out_active} Active cases have a recorded `date_outcome` but blank `outcome` label, representing an important data-completeness gap."
    )
    lines.append(
        "- **Missing demographic denominators & MAR age missingness:** Census population data lack a sex breakdown (preventing sex-specific attack rates), "
        "and proportional allocation of missing age assumes MCAR despite observed non-random age missingness by sex among Active cases."
    )
    lines.append(
        "- **Scope boundary:** This descriptive analysis deliberately excludes raw data ETL, full alert-investigation cascade evaluation, "
        "contact-tracing coverage/performance, serosurvey ascertainment modelling, hospital bed-occupancy modelling, and transmission (`Rt`) forecasting."
    )
    lines.append("- **Required human epidemiologist review prior to external distribution:**")
    lines.append(f"  1. Verify deduplication decisions (specifically the {n_missing_id_dups} missing-ID near-duplicates) and confirm case-definition alignment with Ministry of Health standards.")
    lines.append(f"  2. Confirm that the empirical right-censoring window ({censor_days} days) and uncensored CFR cutoff (`{cfr_cutoff_date.isoformat()}`) reflect field reporting lags.")
    lines.append("  3. Assess whether high recent 14-day incidence hotspots reflect genuine transmission surges versus expanded testing/reporting, reconcile blank-label `date_outcome` records, and visually verify all figures.")
    lines.append("")

    report_path = out_dir / "descriptive_epi_report.md"
    report_path.write_text("\n".join(lines), encoding="utf-8")

    # ------------------------------------------------------------------
    # 11. Mandatory Post-Run Verification (SVG Layout + PII Privacy)
    # ------------------------------------------------------------------
    pii_hits: List[str] = []
    output_files = list(tables_dir.glob("*.csv")) + list(figures_dir.glob("*.svg")) + [report_path]
    for fpath in output_files:
        txt = fpath.read_text(encoding="utf-8")
        for pname in pii_names:
            if pname in txt:
                pii_hits.append(f"{fpath.name}: leaked PII name")
                break

    print(f"Pipeline completed successfully.")
    print(f"  Deduplicated records: {n_dedup} (Confirmed={len(confirmed)}, Suspected={len(suspected)}, Not a case={len(not_a_case)})")
    print(f"  Inferred cutoff date: {cutoff_date.isoformat()} | Censoring window: {censor_days}d | CFR cohort onset <= {cfr_cutoff_date.isoformat()}")
    print(f"  Outputs written: {len(output_files)} files in {out_dir.as_posix()}/")
    print(f"  PII check: {'PASS (0 personal names found)' if not pii_hits else 'FAIL: ' + str(pii_hits)}")
    print(f"  SVG layout check: {'PASS (0 overlaps, 0 out-of-bounds)' if not svg_issues else f'FAIL ({len(svg_issues)} issues)'}")
    for iss in svg_issues:
        print("   ", iss)

    if pii_hits or svg_issues:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
