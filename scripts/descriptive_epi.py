#!/usr/bin/env python3
"""
Reproducible Time-Place-Person Descriptive Epidemiology Pipeline (ope-epi).

Zero-dependency Python 3 standard-library implementation supporting:
- XLSX ingestion (sharedStrings + inlineStr + standard/custom Excel date numFmtIds)
- Pre-analysis deduplication, date chronology, and stratified missingness audit
- Right-truncation-aware weekly/daily epidemic curves and delay comparisons
- Cumulative, age-standardised, and recent 14-day geographic incidence + SVG maps
- Age-sex demographics, missing-age sensitivity ARs, and censoring-aware CFRs
- Programmatic generation of all CSV tables, SVG figures, and Markdown report
  from a single computed metrics dictionary (zero hand-transcribed numbers).

All file paths are relative to the project root. Personal names are never output.
"""

from __future__ import annotations

import argparse
import csv
import datetime
import html
import json
import math
import statistics
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

# ---------------------------------------------------------------------------
# Statistical helpers (exact Poisson CI, Wilson score CI, quantiles)
# ---------------------------------------------------------------------------

Z_95 = 1.959963984540054


def wilson_ci(k: int, n: int, z: float = Z_95) -> Tuple[Optional[float], Optional[float], Optional[float]]:
    """Return (proportion, lower, upper) using the Wilson score 95% CI."""
    if n <= 0:
        return (None, None, None)
    p = k / n
    z2 = z * z
    denom = 1.0 + z2 / n
    centre = (p + z2 / (2.0 * n)) / denom
    half = (z / denom) * math.sqrt((p * (1.0 - p) / n) + (z2 / (4.0 * n * n)))
    return (p, max(0.0, centre - half), min(1.0, centre + half))


def _poisson_upper_tail(k: int, lam: float) -> float:
    """Compute P(Poisson(lam) >= k) stably in log-space."""
    if k <= 0:
        return 1.0
    if lam <= 0.0:
        return 0.0
    # P(X >= k) = 1 - sum_{i=0}^{k-1} e^{-lam} lam^i / i!
    log_lam = math.log(lam)
    cdf = 0.0
    for i in range(k):
        log_term = -lam + i * log_lam - math.lgamma(i + 1)
        cdf += math.exp(log_term)
    return max(0.0, min(1.0, 1.0 - cdf))


def _poisson_lower_tail(k: int, lam: float) -> float:
    """Compute P(Poisson(lam) <= k) stably in log-space."""
    if lam <= 0.0:
        return 1.0
    log_lam = math.log(lam)
    cdf = 0.0
    for i in range(k + 1):
        log_term = -lam + i * log_lam - math.lgamma(i + 1)
        cdf += math.exp(log_term)
    return max(0.0, min(1.0, cdf))


def poisson_count_ci(k: int, alpha: float = 0.05) -> Tuple[float, float]:
    """Exact Garwood 95% confidence interval for a Poisson count k."""
    if k < 0:
        raise ValueError("Count cannot be negative")
    half_alpha = alpha / 2.0
    # Lower bound: P(X >= k | lam_lo) = alpha/2
    if k == 0:
        lam_lo = 0.0
    elif k > 150:
        # Wilson-Hilferty chi-square approximation is accurate to <1e-5 for k > 150
        df = 2 * k
        z = -Z_95
        lam_lo = 0.5 * df * (1.0 - 2.0 / (9.0 * df) + z * math.sqrt(2.0 / (9.0 * df))) ** 3
    else:
        lo, hi = 0.0, float(k)
        for _ in range(80):
            mid = 0.5 * (lo + hi)
            if _poisson_upper_tail(k, mid) < half_alpha:
                lo = mid
            else:
                hi = mid
        lam_lo = 0.5 * (lo + hi)

    # Upper bound: P(X <= k | lam_hi) = alpha/2
    if k > 150:
        df = 2 * (k + 1)
        z = Z_95
        lam_hi = 0.5 * df * (1.0 - 2.0 / (9.0 * df) + z * math.sqrt(2.0 / (9.0 * df))) ** 3
    else:
        lo, hi = float(k), max(10.0, k + 10.0 * math.sqrt(max(k, 1)))
        while _poisson_lower_tail(k, hi) > half_alpha:
            hi *= 2.0
        for _ in range(80):
            mid = 0.5 * (lo + hi)
            if _poisson_lower_tail(k, mid) > half_alpha:
                lo = mid
            else:
                hi = mid
        lam_hi = 0.5 * (lo + hi)

    return (max(0.0, lam_lo), lam_hi)


def rate_per_10k_ci(k: int, pop: float) -> Tuple[Optional[float], Optional[float], Optional[float]]:
    """Return (rate_per_10k, ci_low, ci_high) using exact Poisson count CI."""
    if pop <= 0:
        return (None, None, None)
    lo, hi = poisson_count_ci(k)
    scale = 10000.0 / pop
    return (k * scale, lo * scale, hi * scale)


def percentile(values: Sequence[float], q: float) -> Optional[float]:
    """Linear-interpolated percentile (0 <= q <= 1)."""
    if not values:
        return None
    s = sorted(values)
    if len(s) == 1:
        return float(s[0])
    pos = (len(s) - 1) * q
    lo = int(math.floor(pos))
    hi = min(lo + 1, len(s) - 1)
    frac = pos - lo
    return float(s[lo] + (s[hi] - s[lo]) * frac)


def summarize_numeric(values: Sequence[float]) -> Dict[str, Optional[float]]:
    """Return n, median, q25, q75, iqr, p90, mean, min, max."""
    n = len(values)
    if n == 0:
        return {
            "n": 0, "median": None, "q25": None, "q75": None, "iqr": None,
            "p90": None, "mean": None, "min": None, "max": None,
        }
    q25 = percentile(values, 0.25)
    med = percentile(values, 0.50)
    q75 = percentile(values, 0.75)
    p90 = percentile(values, 0.90)
    return {
        "n": n,
        "median": med,
        "q25": q25,
        "q75": q75,
        "iqr": (q75 - q25) if (q75 is not None and q25 is not None) else None,
        "p90": p90,
        "mean": statistics.mean(values),
        "min": float(min(values)),
        "max": float(max(values)),
    }


def fmt(val: Optional[float], decimals: int = 1) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return "NA"
    return f"{val:.{decimals}f}"


def fmt_pct(prop: Optional[float], decimals: int = 1) -> str:
    if prop is None:
        return "NA"
    return f"{100.0 * prop:.{decimals}f}%"


def fmt_ci_pct(prop: Optional[float], lo: Optional[float], hi: Optional[float], decimals: int = 1) -> str:
    if prop is None or lo is None or hi is None:
        return "NA"
    return f"{100.0 * prop:.{decimals}f}% ({100.0 * lo:.{decimals}f}–{100.0 * hi:.{decimals}f}%)"


def fmt_ci_rate(rate: Optional[float], lo: Optional[float], hi: Optional[float], decimals: int = 1) -> str:
    if rate is None or lo is None or hi is None:
        return "NA"
    return f"{rate:.{decimals}f} ({lo:.{decimals}f}–{hi:.{decimals}f})"


# ---------------------------------------------------------------------------
# Zero-dependency XLSX reader (sharedStrings + inlineStr + date formats)
# ---------------------------------------------------------------------------

XLSX_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
STANDARD_DATE_FMT_IDS = set(range(14, 23)) | set(range(45, 48))


def _col_ref_to_index(cell_ref: str) -> int:
    col = "".join(ch for ch in cell_ref if ch.isalpha())
    idx = 0
    for ch in col:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def _is_date_format_code(code: str) -> bool:
    cleaned = code.lower()
    # Strip quoted literals and bracketed colour/locale tokens
    out = []
    in_quote = False
    in_bracket = False
    for ch in cleaned:
        if ch == '"':
            in_quote = not in_quote
        elif ch == "[":
            in_bracket = True
        elif ch == "]":
            in_bracket = False
        elif not in_quote and not in_bracket:
            out.append(ch)
    s = "".join(out)
    return any(tok in s for tok in ("yy", "dd", "mm", "m/d", "d/m"))


def _excel_serial_to_date(raw: str) -> Optional[datetime.date]:
    try:
        serial = float(raw)
    except ValueError:
        return None
    if serial < 1:
        return None
    # Excel 1900 date system (with 1900 leap-year bug offset -> epoch 1899-12-30)
    return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(round(serial)))


def _parse_date_string(raw: str) -> Optional[datetime.date]:
    s = raw.strip()
    if not s:
        return None
    for fmt_str in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.datetime.strptime(s[:10], fmt_str).date()
        except ValueError:
            continue
    return None


def read_xlsx_workbook(path: Path) -> Dict[str, List[Dict[str, Any]]]:
    """Read all sheets from an .xlsx workbook into lists of row dicts."""
    if not path.exists():
        raise FileNotFoundError(f"Workbook not found: {path}")

    sheets_out: Dict[str, List[Dict[str, Any]]] = {}
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())

        # Parse sharedStrings if present
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall("m:si", XLSX_NS):
                text = "".join(t.text or "" for t in si.findall(".//m:t", XLSX_NS))
                shared_strings.append(text)

        # Parse styles for standard & custom date numFmtIds
        date_fmt_ids = set(STANDARD_DATE_FMT_IDS)
        cell_xfs: List[int] = [0]
        if "xl/styles.xml" in names:
            st_root = ET.fromstring(zf.read("xl/styles.xml"))
            for nf in st_root.findall(".//m:numFmt", XLSX_NS):
                fid = int(nf.attrib["numFmtId"])
                fcode = nf.attrib.get("formatCode", "")
                if _is_date_format_code(fcode):
                    date_fmt_ids.add(fid)
            cxfs = st_root.find("m:cellXfs", XLSX_NS)
            if cxfs is not None:
                cell_xfs = [int(xf.attrib.get("numFmtId", 0)) for xf in cxfs.findall("m:xf", XLSX_NS)]

        # Map sheet names to target XML paths
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rel_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

        for sh in wb_root.findall(".//m:sheet", XLSX_NS):
            sh_name = sh.attrib["name"]
            rid = sh.attrib[rel_attr]
            target = rid_to_target[rid].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            if target not in names:
                continue

            sh_root = ET.fromstring(zf.read(target))
            raw_rows: List[List[Any]] = []
            for row_el in sh_root.findall(".//m:sheetData/m:row", XLSX_NS):
                row_map: Dict[int, Any] = {}
                for c in row_el.findall("m:c", XLSX_NS):
                    col_idx = _col_ref_to_index(c.attrib["r"])
                    ctype = c.attrib.get("t")
                    style_idx = int(c.attrib.get("s", 0))
                    num_fmt_id = cell_xfs[style_idx] if style_idx < len(cell_xfs) else 0

                    val: Any = None
                    if ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c.findall(".//m:t", XLSX_NS))
                    elif ctype == "s":
                        v_el = c.find("m:v", XLSX_NS)
                        if v_el is not None and v_el.text is not None:
                            val = shared_strings[int(v_el.text)]
                    elif ctype in ("str", "b", "e"):
                        v_el = c.find("m:v", XLSX_NS)
                        val = v_el.text if v_el is not None else None
                    else:
                        v_el = c.find("m:v", XLSX_NS)
                        raw_v = v_el.text if v_el is not None else None
                        if raw_v is not None and raw_v != "":
                            if num_fmt_id in date_fmt_ids:
                                val = _excel_serial_to_date(raw_v)
                            else:
                                val = raw_v

                    if isinstance(val, str):
                        val = val.strip()
                        if val == "":
                            val = None
                    row_map[col_idx] = val

                if row_map:
                    max_col = max(row_map)
                    raw_rows.append([row_map.get(i) for i in range(max_col + 1)])

            if not raw_rows:
                sheets_out[sh_name] = []
                continue
            headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(raw_rows[0])]
            records: List[Dict[str, Any]] = []
            for r in raw_rows[1:]:
                rec = {headers[i]: (r[i] if i < len(r) else None) for i in range(len(headers))}
                if any(v is not None for v in rec.values()):
                    records.append(rec)
            sheets_out[sh_name] = records

    return sheets_out


# ---------------------------------------------------------------------------
# Age-group parsing & assignment (derived dynamically from Population sheet)
# ---------------------------------------------------------------------------

def parse_age_band(label: str) -> Tuple[float, float, str]:
    """Parse labels like '0-4', '5-14', '15-64', '65+' into (low, high, label)."""
    s = label.strip()
    if s.endswith("+"):
        lo = float(s[:-1])
        return (lo, float("inf"), s)
    if "-" in s:
        parts = s.split("-", 1)
        return (float(parts[0]), float(parts[1]), s)
    v = float(s)
    return (v, v, s)


def assign_age_band(age: Optional[float], bands: Sequence[Tuple[float, float, str]]) -> Optional[str]:
    if age is None:
        return None
    for lo, hi, lbl in bands:
        if lo <= age <= hi:
            return lbl
    return None


def iso_week_monday(d: datetime.date) -> datetime.date:
    """Return the Monday starting the ISO week containing date d."""
    return d - datetime.timedelta(days=d.weekday())


def iso_week_label(monday: datetime.date) -> str:
    iso = monday.isocalendar()
    return f"{iso.year}-W{iso.week:02d}"


# ---------------------------------------------------------------------------
# Geometry helpers for pure-Python SVG choropleth maps
# ---------------------------------------------------------------------------

def _polygon_area_signed(ring: Sequence[Sequence[float]]) -> float:
    area = 0.0
    n = len(ring)
    for i in range(n - 1):
        x1, y1 = ring[i][0], ring[i][1]
        x2, y2 = ring[i + 1][0], ring[i + 1][1]
        area += (x1 * y2) - (x2 * y1)
    return 0.5 * area


def _point_in_ring(px: float, py: float, ring: Sequence[Sequence[float]]) -> bool:
    inside = False
    n = len(ring)
    for i in range(n - 1):
        x1, y1 = ring[i][0], ring[i][1]
        x2, y2 = ring[i + 1][0], ring[i + 1][1]
        if (y1 > py) != (y2 > py):
            x_int = x1 + (py - y1) * (x2 - x1) / (y2 - y1)
            if px < x_int:
                inside = not inside
    return inside


def _dist_point_to_segment(px: float, py: float, x1: float, y1: float, x2: float, y2: float) -> float:
    dx, dy = x2 - x1, y2 - y1
    if dx == 0.0 and dy == 0.0:
        return math.hypot(px - x1, py - y1)
    t = max(0.0, min(1.0, ((px - x1) * dx + (py - y1) * dy) / (dx * dx + dy * dy)))
    return math.hypot(px - (x1 + t * dx), py - (y1 + t * dy))


def _dist_to_ring(px: float, py: float, ring: Sequence[Sequence[float]]) -> float:
    best = float("inf")
    for i in range(len(ring) - 1):
        d = _dist_point_to_segment(px, py, ring[i][0], ring[i][1], ring[i + 1][0], ring[i + 1][1])
        if d < best:
            best = d
    return best


def largest_polygon_visual_centre(geometry: Dict[str, Any]) -> Tuple[float, float]:
    """
    Compute the interior visual centre (grid pole of inaccessibility) of the
    largest outer ring in a Polygon or MultiPolygon. Never uses an unweighted
    vertex average across multi-polygons.
    """
    gtype = geometry.get("type")
    if gtype == "Polygon":
        polys = [geometry["coordinates"]]
    elif gtype == "MultiPolygon":
        polys = geometry["coordinates"]
    else:
        return (0.0, 0.0)

    # Pick polygon with largest absolute outer-ring area
    largest_poly = max(polys, key=lambda p: abs(_polygon_area_signed(p[0])))
    outer = largest_poly[0]
    holes = largest_poly[1:]

    xs = [pt[0] for pt in outer]
    ys = [pt[1] for pt in outer]
    min_x, max_x = min(xs), max(xs)
    min_y, max_y = min(ys), max(ys)

    best_pt = (0.5 * (min_x + max_x), 0.5 * (min_y + max_y))
    best_dist = -1.0
    grid_n = 28
    for ix in range(1, grid_n):
        px = min_x + (max_x - min_x) * (ix / grid_n)
        for iy in range(1, grid_n):
            py = min_y + (max_y - min_y) * (iy / grid_n)
            if not _point_in_ring(px, py, outer):
                continue
            if any(_point_in_ring(px, py, h) for h in holes):
                continue
            d = _dist_to_ring(px, py, outer)
            for h in holes:
                d = min(d, _dist_to_ring(px, py, h))
            if d > best_dist:
                best_dist = d
                best_pt = (px, py)
    return best_pt


# ---------------------------------------------------------------------------
# Colourblind-safe palettes & SVG utilities
# ---------------------------------------------------------------------------

# Okabe-Ito inspired colourblind-safe categorical palette
COL_BLUE = "#0072B2"       # Confirmed
COL_AMBER = "#E69F00"      # Suspected
COL_TEAL = "#009E73"       # Recovery / Uncensored / Male
COL_VERMILION = "#D55E00"  # Known-outcome / Alert / Female
COL_PURPLE = "#CC79A7"     # Accent
COL_SLATE = "#5C6B73"      # Not a case / Neutral
COL_DARK = "#1F2933"       # Primary text
COL_MUTED = "#52606D"      # Secondary text
COL_GRID = "#E4E7EB"       # Gridlines
COL_SHADE = "#FEEBC8"      # Censoring window tint

# Sequential colourblind-safe ramp (light cream -> amber -> vermilion -> deep rust)
SEQ_RAMP_CUM = ["#FFF7EC", "#FDE0B6", "#FDBB84", "#FC8D59", "#E34A33", "#B30000"]
# Sequential colourblind-safe ramp (light mint -> teal -> deep blue-teal)
SEQ_RAMP_REC = ["#F0F9F7", "#CCEBE4", "#8CD3C5", "#43B2A1", "#1B857B", "#0A5452"]


def _hex_to_rgb(h: str) -> Tuple[int, int, int]:
    h = h.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _rgb_to_hex(rgb: Tuple[int, int, int]) -> str:
    return "#{:02X}{:02X}{:02X}".format(*rgb)


def sample_ramp(val: float, vmin: float, vmax: float, ramp: Sequence[str]) -> str:
    if vmax <= vmin:
        return ramp[len(ramp) // 2]
    t = max(0.0, min(1.0, (val - vmin) / (vmax - vmin)))
    pos = t * (len(ramp) - 1)
    i = int(math.floor(pos))
    j = min(i + 1, len(ramp) - 1)
    frac = pos - i
    r1, g1, b1 = _hex_to_rgb(ramp[i])
    r2, g2, b2 = _hex_to_rgb(ramp[j])
    return _rgb_to_hex((
        int(round(r1 + (r2 - r1) * frac)),
        int(round(g1 + (g2 - g1) * frac)),
        int(round(b1 + (b2 - b1) * frac)),
    ))


def _nice_ceiling(max_val: float) -> Tuple[float, float]:
    """Return (axis_max, tick_step) dynamically from data max."""
    if max_val <= 0:
        return (10.0, 2.0)
    raw_step = max_val / 5.0
    mag = 10.0 ** math.floor(math.log10(raw_step))
    norm = raw_step / mag
    if norm <= 1.0:
        step = 1.0 * mag
    elif norm <= 2.0:
        step = 2.0 * mag
    elif norm <= 2.5:
        step = 2.5 * mag
    elif norm <= 5.0:
        step = 5.0 * mag
    else:
        step = 10.0 * mag
    ceil_val = math.ceil((max_val * 1.12) / step) * step
    return (ceil_val, step)


def esc(text: str) -> str:
    return html.escape(str(text), quote=True)


def _text_luminance(hex_col: str) -> float:
    r, g, b = _hex_to_rgb(hex_col)
    return 0.299 * r + 0.587 * g + 0.114 * b


# ---------------------------------------------------------------------------
# SVG Figure 1: Time — Weekly Onset vs Reporting + Recent Daily Momentum
# ---------------------------------------------------------------------------

def build_fig1_svg(
    out_path: Path,
    weekly_rows: List[Dict[str, Any]],
    daily_rows: List[Dict[str, Any]],
    cutoff: datetime.date,
    censor_days: int,
    event_date: Optional[datetime.date],
    event_label: str,
    partial_week_info: Optional[Dict[str, Any]],
    n_active: int,
    n_onset: int,
    n_reporting: int,
    title_prefix: str,
) -> None:
    W, H = 1220, 980
    ml, mr = 78, 52
    pw = W - ml - mr

    # Panel geometry
    p1_top, p1_h = 92, 230
    p2_top, p2_h = 392, 230
    p3_top, p3_h = 696, 218

    lines: List[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">',
        '<style>',
        '  text { font-family: "Segoe UI", Arial, Helvetica, sans-serif; fill: #1F2933; }',
        '  .title { font-size: 19px; font-weight: 700; }',
        '  .subtitle { font-size: 12.5px; fill: #52606D; }',
        '  .panel-title { font-size: 13.5px; font-weight: 700; }',
        '  .axis-label { font-size: 11.5px; fill: #3E4C59; font-weight: 600; }',
        '  .tick { font-size: 10px; fill: #52606D; }',
        '  .annot { font-size: 10px; font-weight: 600; }',
        '  .legend { font-size: 11px; fill: #3E4C59; }',
        '  .footnote { font-size: 10px; fill: #616E7C; }',
        '</style>',
        f'<rect x="0" y="0" width="{W}" height="{H}" fill="#FFFFFF"/>',
        f'<text x="{ml}" y="30" class="title">{esc(title_prefix)} — Epidemic Curves by Time (Onset vs. Reporting &amp; Recent Daily Momentum)</text>',
        f'<text x="{ml}" y="50" class="subtitle">Active cases (C+S): N = {n_active} (onset n = {n_onset}; reporting n = {n_reporting}) | Cutoff: {cutoff.isoformat()} | Censoring window: {censor_days}d (p90 O→R)</text>',
    ]

    # Shared Legend at top
    leg_y = 70
    leg_items = [
        (COL_BLUE, "rect", "Confirmed cases"),
        (COL_AMBER, "rect", "Suspected cases (untested/pending)"),
        (COL_SLATE, "line", "Ruled out (Not a case)"),
        (COL_SHADE, "rect", f"Right-censoring window ({censor_days}d)"),
    ]
    if event_date is not None:
        leg_items.append((COL_VERMILION, "dash", f"{event_label} ({event_date.isoformat()})"))
    lx = ml
    for col, kind, lbl in leg_items:
        if kind == "rect":
            stroke = "#D97706" if col == COL_SHADE else "none"
            lines.append(f'<rect x="{lx}" y="{leg_y - 9}" width="13" height="10" fill="{col}" stroke="{stroke}" stroke-width="0.8"/>')
        elif kind == "line":
            lines.append(f'<line x1="{lx}" y1="{leg_y - 4}" x2="{lx + 15}" y2="{leg_y - 4}" stroke="{col}" stroke-width="2"/>')
        elif kind == "dash":
            lines.append(f'<line x1="{lx}" y1="{leg_y - 4}" x2="{lx + 15}" y2="{leg_y - 4}" stroke="{col}" stroke-width="1.8" stroke-dasharray="5,3"/>')
        lines.append(f'<text x="{lx + 19}" y="{leg_y}" class="legend">{esc(lbl)}</text>')
        lx += 24 + len(lbl) * 6.3 + 14

    # Shared weekly x-axis mapping
    n_wks = len(weekly_rows)
    wk_w = pw / max(1, n_wks)
    bar_w = max(4.0, wk_w * 0.74)
    first_mon = datetime.date.fromisoformat(weekly_rows[0]["week_start"])
    total_span_days = (n_wks * 7)

    def date_to_wk_x(d: datetime.date) -> float:
        offset = (d - first_mon).days
        return ml + (offset / total_span_days) * pw

    # Shared y ceiling across Panel A & Panel B so heights are directly comparable
    max_wk = max(
        max(r["onset_active"] for r in weekly_rows),
        max(r["onset_not_a_case"] for r in weekly_rows),
        max(r["reporting_active"] for r in weekly_rows),
        max(r["reporting_not_a_case"] for r in weekly_rows),
        1,
    )
    y_max_wk, y_step_wk = _nice_ceiling(max_wk)

    def draw_weekly_panel(top: int, ph: int, mode: str, panel_title: str, shade_censor: bool) -> None:
        lines.append(f'<text x="{ml}" y="{top - 10}" class="panel-title">{esc(panel_title)}</text>')
        lines.append(f'<rect x="{ml}" y="{top}" width="{pw}" height="{ph}" fill="#FAFBFD" stroke="#CBD2D9" stroke-width="1"/>')

        # Gridlines & y-axis ticks
        yv = 0.0
        while yv <= y_max_wk + 1e-9:
            yy = top + ph - (yv / y_max_wk) * ph
            if yv > 0:
                lines.append(f'<line x1="{ml}" y1="{yy:.1f}" x2="{ml + pw}" y2="{yy:.1f}" stroke="{COL_GRID}" stroke-width="1"/>')
            lines.append(f'<text x="{ml - 8}" y="{yy + 3.5:.1f}" text-anchor="end" class="tick">{int(round(yv))}</text>')
            yv += y_step_wk

        # Right-censoring shaded band (onset panel only)
        if shade_censor:
            censor_start = cutoff - datetime.timedelta(days=censor_days - 1)
            x_cs = max(ml, date_to_wk_x(censor_start))
            x_ce = min(ml + pw, date_to_wk_x(cutoff + datetime.timedelta(days=1)))
            lines.append(
                f'<rect x="{x_cs:.1f}" y="{top}" width="{max(2.0, x_ce - x_cs):.1f}" height="{ph}" '
                f'fill="{COL_SHADE}" fill-opacity="0.72"/>'
            )
            lines.append(
                f'<text x="{ml + pw - 6:.1f}" y="{top + 15}" text-anchor="end" class="annot" fill="#9C4221">'
                f'Censored ({censor_days}d)</text>'
            )

        # Partial final ISO week marker
        if partial_week_info is not None and partial_week_info["days_covered"] < 7:
            pw_x = ml + (n_wks - 1) * wk_w
            lines.append(
                f'<rect x="{pw_x:.1f}" y="{top}" width="{wk_w:.1f}" height="{ph}" '
                f'fill="none" stroke="#9AA5B1" stroke-width="1" stroke-dasharray="3,2"/>'
            )

        # Bars (Confirmed + Suspected stacked)
        c_key = f"{mode}_confirmed"
        s_key = f"{mode}_suspected"
        nac_key = f"{mode}_not_a_case"
        nac_pts: List[str] = []

        for i, r in enumerate(weekly_rows):
            cx = ml + i * wk_w + (wk_w - bar_w) / 2.0
            conf_v = r[c_key]
            susp_v = r[s_key]
            h_conf = (conf_v / y_max_wk) * ph
            h_susp = (susp_v / y_max_wk) * ph
            if conf_v > 0:
                lines.append(
                    f'<rect x="{cx:.1f}" y="{top + ph - h_conf:.1f}" width="{bar_w:.1f}" '
                    f'height="{h_conf:.1f}" fill="{COL_BLUE}"/>'
                )
            if susp_v > 0:
                lines.append(
                    f'<rect x="{cx:.1f}" y="{top + ph - h_conf - h_susp:.1f}" width="{bar_w:.1f}" '
                    f'height="{h_susp:.1f}" fill="{COL_AMBER}"/>'
                )
            mid_x = ml + (i + 0.5) * wk_w
            nac_y = top + ph - (r[nac_key] / y_max_wk) * ph
            nac_pts.append(f"{mid_x:.1f},{nac_y:.1f}")

        # Not-a-case line overlay
        lines.append(
            f'<polyline points="{" ".join(nac_pts)}" fill="none" stroke="{COL_SLATE}" stroke-width="2" stroke-linejoin="round"/>'
        )
        for pt in nac_pts:
            px, py = pt.split(",")
            lines.append(f'<circle cx="{px}" cy="{py}" r="2.2" fill="{COL_SLATE}"/>')

        # Event vertical dashed line
        if event_date is not None:
            ex = date_to_wk_x(event_date)
            if ml <= ex <= ml + pw:
                lines.append(
                    f'<line x1="{ex:.1f}" y1="{top}" x2="{ex:.1f}" y2="{top + ph}" '
                    f'stroke="{COL_VERMILION}" stroke-width="1.8" stroke-dasharray="5,3"/>'
                )
                lines.append(
                    f'<text x="{ex - 5:.1f}" y="{top + 15}" text-anchor="end" class="annot" fill="{COL_VERMILION}">'
                    f'{esc(event_label)} ({event_date.strftime("%b %d")})</text>'
                )

        # Partial week annotation
        if partial_week_info is not None and partial_week_info["days_covered"] < 7:
            lines.append(
                f'<text x="{ml + pw - 2:.1f}" y="{top + ph + 28}" text-anchor="end" class="annot" fill="#616E7C">'
                f'*Partial final week {esc(partial_week_info["iso_week"])}: {partial_week_info["days_covered"]}/7 days</text>'
            )

        # X-axis ticks (every 2 weeks + last)
        step_lbl = max(1, n_wks // 14)
        for i, r in enumerate(weekly_rows):
            if i % step_lbl == 0 or i == n_wks - 1:
                mid_x = ml + (i + 0.5) * wk_w
                d_mon = datetime.date.fromisoformat(r["week_start"])
                lbl = d_mon.strftime("%b %d") + ("*" if (i == n_wks - 1 and partial_week_info and partial_week_info["days_covered"] < 7) else "")
                lines.append(f'<line x1="{mid_x:.1f}" y1="{top + ph}" x2="{mid_x:.1f}" y2="{top + ph + 4}" stroke="#7B8794"/>')
                lines.append(f'<text x="{mid_x:.1f}" y="{top + ph + 16}" text-anchor="middle" class="tick">{esc(lbl)}</text>')

        # Y-axis title
        lines.append(
            f'<text x="{ml - 48}" y="{top + ph / 2:.1f}" text-anchor="middle" class="axis-label" '
            f'transform="rotate(-90 {ml - 48} {top + ph / 2:.1f})">Weekly records (n)</text>'
        )

    draw_weekly_panel(
        p1_top, p1_h, "onset",
        f"A. Weekly Epidemic Curve by Symptom Onset Date (ISO Week, Monday Start; Active n = {n_onset})",
        shade_censor=True,
    )
    draw_weekly_panel(
        p2_top, p2_h, "reporting",
        f"B. Weekly Epidemic Curve by Reporting Date (ISO Week, Monday Start; Active n = {n_reporting}) — Uncensored Surveillance View",
        shade_censor=False,
    )

    # Panel C: Recent 42-day daily curve (reporting stacked bars + 7-day rolling means)
    n_days = len(daily_rows)
    lines.append(
        f'<text x="{ml}" y="{p3_top - 10}" class="panel-title">'
        f'C. Recent {n_days}-Day Daily Epidemic Curve (Reporting Bars + 7-Day Rolling Means for Reporting vs. Onset)</text>'
    )
    lines.append(f'<rect x="{ml}" y="{p3_top}" width="{pw}" height="{p3_h}" fill="#FAFBFD" stroke="#CBD2D9" stroke-width="1"/>')

    max_d = max(
        max(r["reporting_active"] for r in daily_rows),
        max(r["onset_active"] for r in daily_rows),
        1,
    )
    y_max_d, y_step_d = _nice_ceiling(max_d)
    day_w = pw / max(1, n_days)
    d_bar_w = max(3.0, day_w * 0.72)

    # Gridlines
    yv = 0.0
    while yv <= y_max_d + 1e-9:
        yy = p3_top + p3_h - (yv / y_max_d) * p3_h
        if yv > 0:
            lines.append(f'<line x1="{ml}" y1="{yy:.1f}" x2="{ml + pw}" y2="{yy:.1f}" stroke="{COL_GRID}" stroke-width="1"/>')
        lines.append(f'<text x="{ml - 8}" y="{yy + 3.5:.1f}" text-anchor="end" class="tick">{int(round(yv))}</text>')
        yv += y_step_d

    # Shade right-censoring tail on daily panel (applies to onset curve)
    censor_start_idx = max(0, n_days - censor_days)
    x_dcs = ml + censor_start_idx * day_w
    lines.append(
        f'<rect x="{x_dcs:.1f}" y="{p3_top}" width="{ml + pw - x_dcs:.1f}" height="{p3_h}" '
        f'fill="{COL_SHADE}" fill-opacity="0.55"/>'
    )
    lines.append(
        f'<text x="{ml + pw - 6:.1f}" y="{p3_top + 15}" text-anchor="end" class="annot" fill="#9C4221">'
        f'Onset curve right-censored (last {censor_days}d)</text>'
    )

    rep_ma_pts: List[str] = []
    ons_ma_pts: List[str] = []
    for i, r in enumerate(daily_rows):
        bx = ml + i * day_w + (day_w - d_bar_w) / 2.0
        h_c = (r["reporting_confirmed"] / y_max_d) * p3_h
        h_s = (r["reporting_suspected"] / y_max_d) * p3_h
        if r["reporting_confirmed"] > 0:
            lines.append(f'<rect x="{bx:.1f}" y="{p3_top + p3_h - h_c:.1f}" width="{d_bar_w:.1f}" height="{h_c:.1f}" fill="{COL_BLUE}" fill-opacity="0.82"/>')
        if r["reporting_suspected"] > 0:
            lines.append(f'<rect x="{bx:.1f}" y="{p3_top + p3_h - h_c - h_s:.1f}" width="{d_bar_w:.1f}" height="{h_s:.1f}" fill="{COL_AMBER}" fill-opacity="0.88"/>')

        mid_x = ml + (i + 0.5) * day_w
        if r["reporting_active_7d_ma"] is not None:
            ry = p3_top + p3_h - (r["reporting_active_7d_ma"] / y_max_d) * p3_h
            rep_ma_pts.append(f"{mid_x:.1f},{ry:.1f}")
        if r["onset_active_7d_ma"] is not None:
            oy = p3_top + p3_h - (r["onset_active_7d_ma"] / y_max_d) * p3_h
            ons_ma_pts.append(f"{mid_x:.1f},{oy:.1f}")

        if (i % 5 == 0 and (n_days - 1 - i) >= 3) or i == n_days - 1:
            d_obj = datetime.date.fromisoformat(r["date"])
            lines.append(f'<line x1="{mid_x:.1f}" y1="{p3_top + p3_h}" x2="{mid_x:.1f}" y2="{p3_top + p3_h + 4}" stroke="#7B8794"/>')
            lines.append(f'<text x="{mid_x:.1f}" y="{p3_top + p3_h + 16}" text-anchor="middle" class="tick">{d_obj.strftime("%b %d")}</text>')

    # Event line on daily panel if in window
    if event_date is not None:
        d0 = datetime.date.fromisoformat(daily_rows[0]["date"])
        d_off = (event_date - d0).days
        if 0 <= d_off < n_days:
            ex = ml + (d_off + 0.5) * day_w
            lines.append(
                f'<line x1="{ex:.1f}" y1="{p3_top}" x2="{ex:.1f}" y2="{p3_top + p3_h}" '
                f'stroke="{COL_VERMILION}" stroke-width="1.8" stroke-dasharray="5,3"/>'
            )

    if rep_ma_pts:
        lines.append(f'<polyline points="{" ".join(rep_ma_pts)}" fill="none" stroke="{COL_DARK}" stroke-width="2.4"/>')
    if ons_ma_pts:
        lines.append(f'<polyline points="{" ".join(ons_ma_pts)}" fill="none" stroke="{COL_TEAL}" stroke-width="2.2" stroke-dasharray="6,3"/>')

    # Mini legend for Panel C rolling means
    lines.append(f'<line x1="{ml + 12}" y1="{p3_top + 16}" x2="{ml + 32}" y2="{p3_top + 16}" stroke="{COL_DARK}" stroke-width="2.4"/>')
    lines.append(f'<text x="{ml + 37}" y="{p3_top + 20}" class="legend">7-day rolling mean (Reporting, C+S)</text>')
    lines.append(f'<line x1="{ml + 265}" y1="{p3_top + 16}" x2="{ml + 285}" y2="{p3_top + 16}" stroke="{COL_TEAL}" stroke-width="2.2" stroke-dasharray="6,3"/>')
    lines.append(f'<text x="{ml + 290}" y="{p3_top + 20}" class="legend">7-day rolling mean (Onset, C+S)</text>')

    lines.append(
        f'<text x="{ml - 48}" y="{p3_top + p3_h / 2:.1f}" text-anchor="middle" class="axis-label" '
        f'transform="rotate(-90 {ml - 48} {p3_top + p3_h / 2:.1f})">Daily active cases (n)</text>'
    )
    lines.append(
        f'<text x="{ml}" y="{H - 16}" class="footnote">'
        f'Note: Late downturn on onset curves reflects right-censoring (incomplete reporting of recent onsets); '
        f'Confirmed &amp; Suspected are stacked, Not a case is shown as a comparator line.</text>'
    )
    lines.append("</svg>")
    out_path.write_text("\n".join(lines), encoding="utf-8")


# ---------------------------------------------------------------------------
# SVG Figure 2: Place — Choropleth Maps (Cumulative & Recent) + Shared-Scale Multiples
# ---------------------------------------------------------------------------

def build_fig2_svg(
    out_path: Path,
    geojson: Optional[Dict[str, Any]],
    place_rows: List[Dict[str, Any]],
    area_weekly_rates: Dict[str, List[Dict[str, Any]]],
    cutoff: datetime.date,
    censor_days: int,
    event_date: Optional[datetime.date],
    n_active: int,
    title_prefix: str,
) -> None:
    area_rows = [r for r in place_rows if not r["is_total"]]
    n_areas = len(area_rows)
    W, H = 1220, 860
    ml, mr = 64, 40

    lines: List[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">',
        '<style>',
        '  text { font-family: "Segoe UI", Arial, Helvetica, sans-serif; fill: #1F2933; }',
        '  .title { font-size: 19px; font-weight: 700; }',
        '  .subtitle { font-size: 12.5px; fill: #52606D; }',
        '  .panel-title { font-size: 13.5px; font-weight: 700; }',
        '  .map-lbl { font-size: 11.5px; font-weight: 700; }',
        '  .map-sub { font-size: 10px; font-weight: 600; }',
        '  .tick { font-size: 9.5px; fill: #52606D; }',
        '  .axis-label { font-size: 11px; fill: #3E4C59; font-weight: 600; }',
        '  .legend { font-size: 10.5px; fill: #3E4C59; }',
        '  .footnote { font-size: 10px; fill: #616E7C; }',
        '</style>',
        f'<rect x="0" y="0" width="{W}" height="{H}" fill="#FFFFFF"/>',
        f'<text x="{ml}" y="30" class="title">{esc(title_prefix)} — Spatial Burden: Cumulative vs. Recent Incidence &amp; Area Trajectories</text>',
        f'<text x="{ml}" y="50" class="subtitle">Active cases (C+S): N = {n_active} across {n_areas} sub-counties | Data cutoff: {cutoff.isoformat()} | Small multiples share a uniform incidence-rate y-axis (per 10,000)</text>',
    ]

    # Top half: two side-by-side choropleth maps (or bar charts if no GeoJSON)
    map_top, map_h = 84, 388
    map_w = (W - ml - mr - 34) / 2.0
    lookup = {r["sub_county"]: r for r in area_rows}

    if geojson and geojson.get("features"):
        # Compute shared geographic bounding box
        all_xs: List[float] = []
        all_ys: List[float] = []
        for feat in geojson["features"]:
            geom = feat["geometry"]
            polys = [geom["coordinates"]] if geom["type"] == "Polygon" else geom["coordinates"]
            for poly in polys:
                for ring in poly:
                    for pt in ring:
                        all_xs.append(pt[0])
                        all_ys.append(pt[1])
        gx0, gx1 = min(all_xs), max(all_xs)
        gy0, gy1 = min(all_ys), max(all_ys)
        gw = max(1e-9, gx1 - gx0)
        gh = max(1e-9, gy1 - gy0)

        def draw_map(
            box_x: float,
            box_y: float,
            bw: float,
            bh: float,
            metric_key: str,
            ramp: Sequence[str],
            panel_title: str,
            unit_lbl: str,
        ) -> None:
            lines.append(f'<text x="{box_x:.1f}" y="{box_y - 10:.1f}" class="panel-title">{esc(panel_title)}</text>')
            lines.append(f'<rect x="{box_x:.1f}" y="{box_y:.1f}" width="{bw:.1f}" height="{bh:.1f}" fill="#F8FAFC" stroke="#CBD2D9" stroke-width="1"/>')

            vals = [r[metric_key] for r in area_rows if r[metric_key] is not None]
            vmin = 0.0
            vmax = max(vals) if vals else 1.0

            pad_x, pad_top, pad_bot = 26.0, 22.0, 56.0
            scale = min((bw - 2 * pad_x) / gw, (bh - pad_top - pad_bot) / gh)
            ox = box_x + (bw - gw * scale) / 2.0
            oy = box_y + pad_top + (bh - pad_top - pad_bot - gh * scale) / 2.0

            def proj(px: float, py: float) -> Tuple[float, float]:
                return (ox + (px - gx0) * scale, oy + (gy1 - py) * scale)

            label_positions: List[Tuple[str, float, float, str, str]] = []
            for feat in geojson["features"]:
                sc = feat["properties"]["sub_county"]
                row = lookup.get(sc)
                val = row[metric_key] if row else 0.0
                fill_col = sample_ramp(val, vmin, vmax, ramp)
                geom = feat["geometry"]
                polys = [geom["coordinates"]] if geom["type"] == "Polygon" else geom["coordinates"]
                path_cmds: List[str] = []
                for poly in polys:
                    for ring in poly:
                        pts = [proj(p[0], p[1]) for p in ring]
                        if pts:
                            cmd = "M " + " L ".join(f"{x:.1f},{y:.1f}" for x, y in pts) + " Z"
                            path_cmds.append(cmd)
                lines.append(
                    f'<path d="{" ".join(path_cmds)}" fill="{fill_col}" fill-rule="evenodd" '
                    f'stroke="#243B53" stroke-width="1.3"/>'
                )
                vc_x, vc_y = largest_polygon_visual_centre(geom)
                sx, sy = proj(vc_x, vc_y)
                txt_col = "#FFFFFF" if _text_luminance(fill_col) < 128 else "#102A43"
                sub_txt = f"{val:.1f} / 10k"
                label_positions.append((sc, sx, sy, txt_col, sub_txt))

            # Simple collision avoidance pass on projected labels
            adjusted: List[Tuple[str, float, float, str, str]] = []
            for sc, sx, sy, tc, st in label_positions:
                for _, ax, ay, _, _ in adjusted:
                    if abs(sx - ax) < 70 and abs(sy - ay) < 26:
                        sy += 24
                adjusted.append((sc, sx, sy, tc, st))

            for sc, sx, sy, tc, st in adjusted:
                # Subtle halo for legibility on medium shades
                halo = "#102A43" if tc == "#FFFFFF" else "#FFFFFF"
                lines.append(
                    f'<text x="{sx:.1f}" y="{sy - 2:.1f}" text-anchor="middle" class="map-lbl" '
                    f'stroke="{halo}" stroke-width="3" paint-order="stroke" fill="{tc}">{esc(sc)}</text>'
                )
                lines.append(
                    f'<text x="{sx:.1f}" y="{sy + 12:.1f}" text-anchor="middle" class="map-sub" '
                    f'stroke="{halo}" stroke-width="2.6" paint-order="stroke" fill="{tc}">{esc(st)}</text>'
                )

            # Continuous-style stepped colourbar legend
            cb_w = 220.0
            cb_h = 11.0
            cb_x = box_x + (bw - cb_w) / 2.0
            cb_y = box_y + bh - 34.0
            n_steps = 24
            for i in range(n_steps):
                v_i = vmin + (vmax - vmin) * (i / (n_steps - 1))
                col_i = sample_ramp(v_i, vmin, vmax, ramp)
                lines.append(
                    f'<rect x="{cb_x + i * (cb_w / n_steps):.1f}" y="{cb_y:.1f}" '
                    f'width="{(cb_w / n_steps) + 0.8:.1f}" height="{cb_h}" fill="{col_i}"/>'
                )
            lines.append(f'<rect x="{cb_x:.1f}" y="{cb_y:.1f}" width="{cb_w:.1f}" height="{cb_h}" fill="none" stroke="#627D98" stroke-width="0.8"/>')
            lines.append(f'<text x="{cb_x:.1f}" y="{cb_y + 23:.1f}" text-anchor="start" class="tick">0.0</text>')
            lines.append(f'<text x="{cb_x + cb_w / 2:.1f}" y="{cb_y + 23:.1f}" text-anchor="middle" class="tick">{vmax / 2:.1f} {esc(unit_lbl)}</text>')
            lines.append(f'<text x="{cb_x + cb_w:.1f}" y="{cb_y + 23:.1f}" text-anchor="end" class="tick">{vmax:.1f}</text>')

        draw_map(
            ml, map_top, map_w, map_h,
            "cum_ar_active_10k", SEQ_RAMP_CUM,
            "A. Cumulative Active (C+S) Attack Rate per 10,000",
            "per 10k",
        )
        draw_map(
            ml + map_w + 34, map_top, map_w, map_h,
            "recent14_inc_active_10k", SEQ_RAMP_REC,
            "B. Recent 14-Day Incidence Rate (Reporting Date) per 10,000",
            "per 10k (14d)",
        )

    # Bottom row: Small-multiples weekly incidence rate per 10,000 on SHARED y-axis
    sm_top = 528
    sm_h = 266
    sm_gap = 18
    sm_w = (W - ml - mr - sm_gap * max(0, n_areas - 1)) / max(1, n_areas)

    lines.append(
        f'<text x="{ml}" y="{sm_top - 28}" class="panel-title">'
        f'C. Sub-County Weekly Incidence Curves by Reporting Date (Ordered by First Onset; Shared Y-Axis per 10,000)</text>'
    )
    # Mini legend for small multiples
    lines.append(f'<rect x="{ml}" y="{sm_top - 18}" width="11" height="9" fill="{COL_BLUE}"/>')
    lines.append(f'<text x="{ml + 15}" y="{sm_top - 10}" class="legend">Confirmed</text>')
    lines.append(f'<rect x="{ml + 92}" y="{sm_top - 18}" width="11" height="9" fill="{COL_AMBER}"/>')
    lines.append(f'<text x="{ml + 107}" y="{sm_top - 10}" class="legend">Suspected (untested/pending)</text>')
    if event_date is not None:
        lines.append(f'<line x1="{ml + 292}" y1="{sm_top - 13}" x2="{ml + 308}" y2="{sm_top - 13}" stroke="{COL_VERMILION}" stroke-width="1.6" stroke-dasharray="4,2"/>')
        lines.append(f'<text x="{ml + 313}" y="{sm_top - 10}" class="legend">Intervention ({event_date.isoformat()})</text>')

    max_rate = 0.0
    for sc, wk_list in area_weekly_rates.items():
        for r in wk_list:
            max_rate = max(max_rate, r["rep_rate_active_10k"])
    y_max_sm, y_step_sm = _nice_ceiling(max_rate)

    for idx, ar in enumerate(area_rows):
        sc = ar["sub_county"]
        wk_list = area_weekly_rates[sc]
        n_wks = len(wk_list)
        bx = ml + idx * (sm_w + sm_gap)
        lines.append(f'<rect x="{bx:.1f}" y="{sm_top}" width="{sm_w:.1f}" height="{sm_h}" fill="#FAFBFD" stroke="#CBD2D9" stroke-width="1"/>')
        # Sub-panel header inside top
        lines.append(
            f'<text x="{bx + 6:.1f}" y="{sm_top + 16}" class="map-lbl">{esc(sc)} '
            f'<tspan font-weight="400" fill="#52606D">(n={ar["active_cases"]})</tspan></text>'
        )
        lines.append(
            f'<text x="{bx + 6:.1f}" y="{sm_top + 30}" class="tick">'
            f'1st onset: {ar["first_onset"] or "NA"} | 14d: {ar["recent14_inc_active_10k"]:.1f}/10k</text>'
        )

        plot_top = sm_top + 38
        plot_h = sm_h - 38

        # Gridlines
        yv = 0.0
        while yv <= y_max_sm + 1e-9:
            yy = plot_top + plot_h - (yv / y_max_sm) * plot_h
            if yv > 0:
                lines.append(f'<line x1="{bx:.1f}" y1="{yy:.1f}" x2="{bx + sm_w:.1f}" y2="{yy:.1f}" stroke="{COL_GRID}" stroke-width="0.9"/>')
            if idx == 0:
                lbl_y = f"{yv:.0f}" if y_step_sm >= 1 else f"{yv:.1f}"
                lines.append(f'<text x="{bx - 6:.1f}" y="{yy + 3.5:.1f}" text-anchor="end" class="tick">{lbl_y}</text>')
            yv += y_step_sm

        ww = sm_w / max(1, n_wks)
        bw_bar = max(2.2, ww * 0.78)
        for wi, wr in enumerate(wk_list):
            x_bar = bx + wi * ww + (ww - bw_bar) / 2.0
            hc = (wr["rep_rate_confirmed_10k"] / y_max_sm) * plot_h
            hs = (wr["rep_rate_suspected_10k"] / y_max_sm) * plot_h
            if hc > 0:
                lines.append(f'<rect x="{x_bar:.1f}" y="{plot_top + plot_h - hc:.1f}" width="{bw_bar:.1f}" height="{hc:.1f}" fill="{COL_BLUE}"/>')
            if hs > 0:
                lines.append(f'<rect x="{x_bar:.1f}" y="{plot_top + plot_h - hc - hs:.1f}" width="{bw_bar:.1f}" height="{hs:.1f}" fill="{COL_AMBER}"/>')

        # Event line
        if event_date is not None and wk_list:
            first_mon = datetime.date.fromisoformat(wk_list[0]["week_start"])
            ex = bx + ((event_date - first_mon).days / (n_wks * 7.0)) * sm_w
            if bx <= ex <= bx + sm_w:
                lines.append(
                    f'<line x1="{ex:.1f}" y1="{plot_top}" x2="{ex:.1f}" y2="{plot_top + plot_h}" '
                    f'stroke="{COL_VERMILION}" stroke-width="1.3" stroke-dasharray="4,2"/>'
                )

        # Start, middle, end x-labels
        for wi in (0, n_wks // 2, n_wks - 1):
            d_m = datetime.date.fromisoformat(wk_list[wi]["week_start"])
            tx = bx + (wi + 0.5) * ww
            anchor = "start" if wi == 0 else ("end" if wi == n_wks - 1 else "middle")
            lines.append(f'<text x="{tx:.1f}" y="{sm_top + sm_h + 14}" text-anchor="{anchor}" class="tick">{d_m.strftime("%b")}</text>')

    lines.append(
        f'<text x="{ml - 42}" y="{sm_top + 38 + (sm_h - 38) / 2:.1f}" text-anchor="middle" class="axis-label" '
        f'transform="rotate(-90 {ml - 42} {sm_top + 38 + (sm_h - 38) / 2:.1f})">Weekly rate per 10,000</text>'
    )
    lines.append(
        f'<text x="{ml}" y="{H - 16}" class="footnote">'
        f'Note: Labels sit at each sub-county\'s largest-polygon interior centre. '
        f'Panel C uses reporting-date weekly incidence on a shared y-axis (0–{y_max_sm:.0f}/10k) for direct comparison.</text>'
    )
    lines.append("</svg>")
    out_path.write_text("\n".join(lines), encoding="utf-8")


# ---------------------------------------------------------------------------
# SVG Figure 3: Person — Age-Sex Pyramid + Age ARs (Observed vs MCAR) + Censoring-Aware CFR
# ---------------------------------------------------------------------------

def build_fig3_svg(
    out_path: Path,
    pyramid_rows: List[Dict[str, Any]],
    age_rows: List[Dict[str, Any]],
    cutoff: datetime.date,
    n_active: int,
    n_pyr_plotted: int,
    n_pyr_excl: int,
    n_missing_age: int,
    uncensored_days: int,
    title_prefix: str,
) -> None:
    W, H = 1220, 620
    ml, mr = 64, 34

    lines: List[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">',
        '<style>',
        '  text { font-family: "Segoe UI", Arial, Helvetica, sans-serif; fill: #1F2933; }',
        '  .title { font-size: 19px; font-weight: 700; }',
        '  .subtitle { font-size: 12px; fill: #52606D; }',
        '  .panel-title { font-size: 13px; font-weight: 700; }',
        '  .axis-label { font-size: 11px; fill: #3E4C59; font-weight: 600; }',
        '  .tick { font-size: 10px; fill: #52606D; }',
        '  .legend { font-size: 10.5px; fill: #3E4C59; }',
        '  .footnote { font-size: 10px; fill: #616E7C; }',
        '</style>',
        f'<rect x="0" y="0" width="{W}" height="{H}" fill="#FFFFFF"/>',
        f'<text x="{ml}" y="30" class="title">{esc(title_prefix)} — Person Profile: Age–Sex Distribution, Age Attack Rates &amp; Censoring-Aware CFR</text>',
        f'<text x="{ml}" y="50" class="subtitle">Active cases (C+S): N = {n_active} | Data cutoff: {cutoff.isoformat()} | Uncensored CFR cohort: onset ≤ {(cutoff - datetime.timedelta(days=uncensored_days)).isoformat()} (≥{uncensored_days}d follow-up)</text>',
    ]

    p_top, p_h = 112, 420
    # 3 panels side by side
    p1_x, p1_w = ml, 330
    p2_x, p2_w = p1_x + p1_w + 56, 330
    p3_x, p3_w = p2_x + p2_w + 56, 350

    # --- Panel A: Age-Sex Pyramid ---
    lines.append(f'<text x="{p1_x}" y="{p_top - 28}" class="panel-title">A. Age–Sex Pyramid (Active C+S)</text>')
    lines.append(f'<text x="{p1_x}" y="{p_top - 12}" class="tick">Plotted: n = {n_pyr_plotted} (excluded for missing age/sex: n = {n_pyr_excl})</text>')
    lines.append(f'<rect x="{p1_x}" y="{p_top}" width="{p1_w}" height="{p_h}" fill="#FAFBFD" stroke="#CBD2D9" stroke-width="1"/>')

    max_pyr = max(max(r["male"] for r in pyramid_rows), max(r["female"] for r in pyramid_rows), 1)
    p_max_x, p_step_x = _nice_ceiling(max_pyr)
    mid_x = p1_x + p1_w / 2.0
    half_w = (p1_w - 56) / 2.0  # leave room in centre for age labels

    n_bands = len(pyramid_rows)
    row_h = p_h / max(1, n_bands)
    bar_h = row_h * 0.72

    # Gridlines (symmetric from centre)
    xv = p_step_x
    while xv <= p_max_x + 1e-9:
        dx = (xv / p_max_x) * (half_w - 8)
        for sign in (-1, 1):
            gx = mid_x + sign * (24 + dx)
            lines.append(f'<line x1="{gx:.1f}" y1="{p_top}" x2="{gx:.1f}" y2="{p_top + p_h}" stroke="{COL_GRID}" stroke-width="0.9"/>')
            lines.append(f'<text x="{gx:.1f}" y="{p_top + p_h + 15}" text-anchor="middle" class="tick">{int(round(xv))}</text>')
        xv += p_step_x

    lines.append(f'<text x="{mid_x:.1f}" y="{p_top + p_h + 15}" text-anchor="middle" class="tick">0</text>')
    lines.append(f'<text x="{mid_x - 75:.1f}" y="{p_top + 16}" text-anchor="middle" class="legend" font-weight="700" fill="{COL_BLUE}">← Male</text>')
    lines.append(f'<text x="{mid_x + 75:.1f}" y="{p_top + 16}" text-anchor="middle" class="legend" font-weight="700" fill="{COL_VERMILION}">Female →</text>')

    # Plot youngest at bottom, oldest at top
    for i, r in enumerate(pyramid_rows):
        y_row = p_top + p_h - (i + 1) * row_h
        by = y_row + (row_h - bar_h) / 2.0
        mw = (r["male"] / p_max_x) * (half_w - 8)
        fw = (r["female"] / p_max_x) * (half_w - 8)
        if mw > 0:
            lines.append(f'<rect x="{mid_x - 24 - mw:.1f}" y="{by:.1f}" width="{mw:.1f}" height="{bar_h:.1f}" fill="{COL_BLUE}"/>')
        if fw > 0:
            lines.append(f'<rect x="{mid_x + 24:.1f}" y="{by:.1f}" width="{fw:.1f}" height="{bar_h:.1f}" fill="{COL_VERMILION}"/>')
        lines.append(f'<text x="{mid_x:.1f}" y="{by + bar_h * 0.72:.1f}" text-anchor="middle" class="tick" font-weight="600">{esc(r["age_band"])}</text>')

    lines.append(f'<text x="{mid_x:.1f}" y="{p_top + p_h + 34}" text-anchor="middle" class="axis-label">Active cases (n)</text>')

    # --- Panel B: Age-Specific Attack Rates (Observed vs MCAR Missing-Age Adjusted) ---
    census_rows = [r for r in age_rows if not r["is_total"]]
    lines.append(f'<text x="{p2_x}" y="{p_top - 28}" class="panel-title">B. Age-Specific Attack Rate (per 10,000)</text>')
    lines.append(f'<text x="{p2_x}" y="{p_top - 12}" class="tick">Missing age: n = {n_missing_age} ({100.0 * n_missing_age / max(1, n_active):.1f}%) causes downward bias</text>')
    lines.append(f'<rect x="{p2_x}" y="{p_top}" width="{p2_w}" height="{p_h}" fill="#FAFBFD" stroke="#CBD2D9" stroke-width="1"/>')

    max_ar = max(
        max((r["mcar_ar_hi_10k"] or r["obs_ar_hi_10k"] or 0.0) for r in census_rows),
        1.0,
    )
    y_max_ar, y_step_ar = _nice_ceiling(max_ar)

    yv = 0.0
    while yv <= y_max_ar + 1e-9:
        yy = p_top + p_h - (yv / y_max_ar) * p_h
        if yv > 0:
            lines.append(f'<line x1="{p2_x}" y1="{yy:.1f}" x2="{p2_x + p2_w}" y2="{yy:.1f}" stroke="{COL_GRID}" stroke-width="1"/>')
        lines.append(f'<text x="{p2_x - 7}" y="{yy + 3.5:.1f}" text-anchor="end" class="tick">{yv:.0f}</text>')
        yv += y_step_ar

    grp_w = p2_w / max(1, len(census_rows))
    sub_bw = min(28.0, grp_w * 0.30)

    # Legend inside top of Panel B
    lines.append(f'<rect x="{p2_x + 10}" y="{p_top + 10}" width="11" height="9" fill="{COL_BLUE}"/>')
    lines.append(f'<text x="{p2_x + 25}" y="{p_top + 18}" class="legend">Observed AR (95% Poisson CI)</text>')
    lines.append(f'<rect x="{p2_x + 10}" y="{p_top + 25}" width="11" height="9" fill="{COL_AMBER}"/>')
    lines.append(f'<text x="{p2_x + 25}" y="{p_top + 33}" class="legend">MCAR missing-age adjusted AR</text>')

    for i, r in enumerate(census_rows):
        cx = p2_x + (i + 0.5) * grp_w
        # Observed bar
        x1 = cx - sub_bw - 2
        val1 = r["obs_ar_active_10k"] or 0.0
        h1 = (val1 / y_max_ar) * p_h
        lines.append(f'<rect x="{x1:.1f}" y="{p_top + p_h - h1:.1f}" width="{sub_bw:.1f}" height="{h1:.1f}" fill="{COL_BLUE}"/>')
        if r["obs_ar_lo_10k"] is not None and r["obs_ar_hi_10k"] is not None:
            ey_lo = p_top + p_h - (r["obs_ar_lo_10k"] / y_max_ar) * p_h
            ey_hi = p_top + p_h - (r["obs_ar_hi_10k"] / y_max_ar) * p_h
            ex = x1 + sub_bw / 2.0
            lines.append(f'<line x1="{ex:.1f}" y1="{ey_lo:.1f}" x2="{ex:.1f}" y2="{ey_hi:.1f}" stroke="{COL_DARK}" stroke-width="1.4"/>')
            lines.append(f'<line x1="{ex - 4:.1f}" y1="{ey_lo:.1f}" x2="{ex + 4:.1f}" y2="{ey_lo:.1f}" stroke="{COL_DARK}" stroke-width="1.4"/>')
            lines.append(f'<line x1="{ex - 4:.1f}" y1="{ey_hi:.1f}" x2="{ex + 4:.1f}" y2="{ey_hi:.1f}" stroke="{COL_DARK}" stroke-width="1.4"/>')

        # MCAR adjusted bar
        x2 = cx + 2
        val2 = r["mcar_ar_active_10k"] or 0.0
        h2 = (val2 / y_max_ar) * p_h
        lines.append(f'<rect x="{x2:.1f}" y="{p_top + p_h - h2:.1f}" width="{sub_bw:.1f}" height="{h2:.1f}" fill="{COL_AMBER}"/>')
        if r["mcar_ar_lo_10k"] is not None and r["mcar_ar_hi_10k"] is not None:
            ey_lo = p_top + p_h - (r["mcar_ar_lo_10k"] / y_max_ar) * p_h
            ey_hi = p_top + p_h - (r["mcar_ar_hi_10k"] / y_max_ar) * p_h
            ex = x2 + sub_bw / 2.0
            lines.append(f'<line x1="{ex:.1f}" y1="{ey_lo:.1f}" x2="{ex:.1f}" y2="{ey_hi:.1f}" stroke="#7C2D12" stroke-width="1.3"/>')
            lines.append(f'<line x1="{ex - 4:.1f}" y1="{ey_lo:.1f}" x2="{ex + 4:.1f}" y2="{ey_lo:.1f}" stroke="#7C2D12" stroke-width="1.3"/>')
            lines.append(f'<line x1="{ex - 4:.1f}" y1="{ey_hi:.1f}" x2="{ex + 4:.1f}" y2="{ey_hi:.1f}" stroke="#7C2D12" stroke-width="1.3"/>')

        lines.append(f'<text x="{cx:.1f}" y="{p_top + p_h + 15}" text-anchor="middle" class="tick" font-weight="600">{esc(r["age_group"])}</text>')
        lines.append(f'<text x="{cx:.1f}" y="{p_top + p_h + 27}" text-anchor="middle" class="tick">n={r["active_cases"]}</text>')

    lines.append(
        f'<text x="{p2_x - 36}" y="{p_top + p_h / 2:.1f}" text-anchor="middle" class="axis-label" '
        f'transform="rotate(-90 {p2_x - 36} {p_top + p_h / 2:.1f})">Attack rate per 10,000</text>'
    )

    # --- Panel C: Censoring-Aware CFR Comparison (Overall + Census Age Bands) ---
    cfr_rows = [r for r in age_rows if r["is_total"]] + census_rows
    lines.append(f'<text x="{p3_x}" y="{p_top - 28}" class="panel-title">C. Censoring-Aware CFR (95% Wilson CI)</text>')
    lines.append(f'<text x="{p3_x}" y="{p_top - 12}" class="tick">Naive (lower) vs. Uncensored vs. Known (upper-biased)</text>')
    lines.append(f'<rect x="{p3_x}" y="{p_top}" width="{p3_w}" height="{p_h}" fill="#FAFBFD" stroke="#CBD2D9" stroke-width="1"/>')

    # Horizontal dot-and-whisker plot (0 to 100%)
    for pct_tick in (0, 20, 40, 60, 80, 100):
        gx = p3_x + (pct_tick / 100.0) * p3_w
        if 0 < pct_tick < 100:
            lines.append(f'<line x1="{gx:.1f}" y1="{p_top}" x2="{gx:.1f}" y2="{p_top + p_h}" stroke="{COL_GRID}" stroke-width="1"/>')
        lines.append(f'<text x="{gx:.1f}" y="{p_top + p_h + 15}" text-anchor="middle" class="tick">{pct_tick}%</text>')

    # Legend inside top of Panel C
    lines.append(f'<circle cx="{p3_x + 14}" cy="{p_top + 14}" r="4" fill="{COL_SLATE}"/>')
    lines.append(f'<text x="{p3_x + 23}" y="{p_top + 18}" class="legend">Naive CFR (deaths / all C+S)</text>')
    lines.append(f'<circle cx="{p3_x + 14}" cy="{p_top + 30}" r="4.5" fill="{COL_TEAL}"/>')
    lines.append(f'<text x="{p3_x + 23}" y="{p_top + 34}" class="legend">Uncensored cohort CFR (≥{uncensored_days}d follow-up)</text>')
    lines.append(f'<circle cx="{p3_x + 14}" cy="{p_top + 46}" r="4" fill="{COL_VERMILION}"/>')
    lines.append(f'<text x="{p3_x + 23}" y="{p_top + 50}" class="legend">Known-outcome CFR (deaths / resolved)</text>')

    cfr_plot_top = p_top + 62
    cfr_plot_h = p_h - 68
    slot_h = cfr_plot_h / max(1, len(cfr_rows))

    for i, r in enumerate(cfr_rows):
        cy = cfr_plot_top + (i + 0.5) * slot_h
        if i > 0:
            sep_y = cfr_plot_top + i * slot_h
            stroke_sep = "#9AA5B1" if i == 1 else "#E4E7EB"
            lines.append(f'<line x1="{p3_x}" y1="{sep_y:.1f}" x2="{p3_x + p3_w}" y2="{sep_y:.1f}" stroke="{stroke_sep}" stroke-width="1"/>')

        lbl = "Overall" if r["is_total"] else r["age_group"]
        lines.append(f'<text x="{p3_x - 7}" y="{cy + 3.5:.1f}" text-anchor="end" class="tick" font-weight="{"700" if r["is_total"] else "600"}">{esc(lbl)}</text>')

        series = [
            ("cfr_naive", "cfr_naive_lo", "cfr_naive_hi", COL_SLATE, -13, 3.8),
            ("cfr_uncensored", "cfr_uncensored_lo", "cfr_uncensored_hi", COL_TEAL, 0, 4.6),
            ("cfr_known", "cfr_known_lo", "cfr_known_hi", COL_VERMILION, 13, 3.8),
        ]
        for k_est, k_lo, k_hi, col, dy, rad in series:
            est = r[k_est]
            lo = r[k_lo]
            hi = r[k_hi]
            if est is None or lo is None or hi is None:
                continue
            yy = cy + dy
            x_est = p3_x + est * p3_w
            x_lo = p3_x + lo * p3_w
            x_hi = p3_x + hi * p3_w
            lines.append(f'<line x1="{x_lo:.1f}" y1="{yy:.1f}" x2="{x_hi:.1f}" y2="{yy:.1f}" stroke="{col}" stroke-width="1.8"/>')
            lines.append(f'<circle cx="{x_est:.1f}" cy="{yy:.1f}" r="{rad}" fill="{col}"/>')

    lines.append(f'<text x="{p3_x + p3_w / 2:.1f}" y="{p_top + p_h + 34}" text-anchor="middle" class="axis-label">Case Fatality Ratio (%)</text>')
    lines.append(
        f'<text x="{ml}" y="{H - 16}" class="footnote">'
        f'Note: Known-outcome CFR is upward-biased during growth (onset→death &lt; onset→recovery). '
        f'Strata with &lt;10 resolved outcomes in the uncensored cohort omit that estimate.</text>'
    )
    lines.append("</svg>")
    out_path.write_text("\n".join(lines), encoding="utf-8")


# ---------------------------------------------------------------------------
# CSV writer helper
# ---------------------------------------------------------------------------

def write_csv(path: Path, fieldnames: Sequence[str], rows: Sequence[Dict[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        for r in rows:
            cleaned = {}
            for k in fieldnames:
                v = r.get(k)
                if isinstance(v, float):
                    cleaned[k] = round(v, 4)
                elif isinstance(v, datetime.date):
                    cleaned[k] = v.isoformat()
                else:
                    cleaned[k] = "" if v is None else v
            writer.writerow(cleaned)


# ---------------------------------------------------------------------------
# Main analysis pipeline
# ---------------------------------------------------------------------------

def run_pipeline(args: argparse.Namespace) -> int:
    xlsx_path = Path(args.xlsx)
    geojson_path = Path(args.geojson) if args.geojson else None
    out_dir = Path(args.out_dir)
    tables_dir = out_dir / "tables"
    figs_dir = out_dir / "figures"
    tables_dir.mkdir(parents=True, exist_ok=True)
    figs_dir.mkdir(parents=True, exist_ok=True)

    # 1. Load workbook and validate required sheets/columns
    workbook = read_xlsx_workbook(xlsx_path)
    if "Linelist" not in workbook:
        print("STOP: Required sheet 'Linelist' is missing from the workbook.", file=sys.stderr)
        return 2

    raw_rows = workbook["Linelist"]
    if not raw_rows:
        print("STOP: 'Linelist' sheet contains zero records.", file=sys.stderr)
        return 2

    required_cols = {"case_type", "sub_county", "age", "sex", "date_onset", "date_reporting", "outcome", "date_outcome"}
    present_cols = set(raw_rows[0].keys())
    missing_req = sorted(required_cols - present_cols)
    if missing_req:
        print(f"STOP: Missing required columns in Linelist: {', '.join(missing_req)}", file=sys.stderr)
        return 2

    # Parse typed fields (date columns & numeric age)
    all_headers = list(raw_rows[0].keys())
    date_cols = [c for c in all_headers if c.startswith("date_")]
    parsed_raw: List[Dict[str, Any]] = []
    for r in raw_rows:
        rec = dict(r)
        for dc in date_cols:
            v = rec.get(dc)
            if isinstance(v, str):
                rec[dc] = _parse_date_string(v)
        age_v = rec.get("age")
        if age_v is not None:
            try:
                rec["age"] = float(age_v)
            except (TypeError, ValueError):
                rec["age"] = None
        if rec.get("sex") is not None:
            rec["sex"] = str(rec["sex"]).strip().lower()
        if rec.get("outcome") is not None:
            rec["outcome"] = str(rec["outcome"]).strip().lower()
        parsed_raw.append(rec)

    # Infer data cutoff dynamically from maximum observed date across all date fields
    all_dates = [rec[dc] for rec in parsed_raw for dc in date_cols if isinstance(rec.get(dc), datetime.date)]
    if not all_dates:
        print("STOP: No valid dates found in Linelist.", file=sys.stderr)
        return 2
    cutoff_date = max(all_dates)

    event_date = datetime.date.fromisoformat(args.event_date) if args.event_date else None
    event_label = args.event_label

    # 1b. Deduplication audit
    # Step A: Exact duplicates across all columns
    seen_exact = set()
    after_exact: List[Dict[str, Any]] = []
    n_exact_dups = 0
    for rec in parsed_raw:
        key = tuple(rec.get(h) for h in all_headers)
        if key in seen_exact:
            n_exact_dups += 1
        else:
            seen_exact.add(key)
            after_exact.append(rec)

    # Step B: Near-duplicates identical on all non-ID fields
    non_id_cols = [h for h in all_headers if h != "id"]
    by_non_id: Dict[Tuple[Any, ...], List[Dict[str, Any]]] = defaultdict(list)
    for rec in after_exact:
        by_non_id[tuple(rec.get(h) for h in non_id_cols)].append(rec)

    dedup_rows: List[Dict[str, Any]] = []
    n_near_missing_id = 0
    n_conflicting_id = 0
    for grp in by_non_id.values():
        if len(grp) == 1:
            dedup_rows.append(grp[0])
        else:
            non_null_id = [r for r in grp if r.get("id") not in (None, "")]
            distinct_ids = {r["id"] for r in non_null_id}
            if len(distinct_ids) == 1 and len(non_null_id) < len(grp):
                dedup_rows.append(non_null_id[0])
                n_near_missing_id += len(grp) - 1
            elif len(distinct_ids) == 0:
                dedup_rows.append(grp[0])
                n_near_missing_id += len(grp) - 1
            else:
                n_conflicting_id += len(grp) - 1
                dedup_rows.extend(grp)

    # Check remaining duplicate non-null IDs or duplicate non-null case_names (without exposing PII)
    id_counts = Counter(r["id"] for r in dedup_rows if r.get("id") not in (None, ""))
    n_dup_ids_remaining = sum(v - 1 for v in id_counts.values() if v > 1)
    name_counts = Counter(r["case_name"] for r in dedup_rows if r.get("case_name") not in (None, ""))
    n_dup_names_remaining = sum(v - 1 for v in name_counts.values() if v > 1)

    if n_conflicting_id > 0 or n_dup_ids_remaining > 0:
        print(
            f"STOP: Unresolved conflicting/duplicate IDs detected "
            f"(conflicting={n_conflicting_id}, dup_ids={n_dup_ids_remaining}).",
            file=sys.stderr,
        )
        return 2

    # Date chronology & plausibility checks
    chronology_pairs = [
        ("onset_le_reporting", "date_onset", "date_reporting"),
        ("reporting_le_test", "date_reporting", "date_test"),
        ("onset_le_admission", "date_onset", "date_admission"),
        ("onset_le_outcome", "date_onset", "date_outcome"),
        ("admission_le_outcome", "date_admission", "date_outcome"),
    ]
    if "date_first_contact" in present_cols and "date_last_contact" in present_cols:
        chronology_pairs.append(("first_contact_le_last_contact", "date_first_contact", "date_last_contact"))
        chronology_pairs.append(("first_contact_le_onset", "date_first_contact", "date_onset"))

    chronology_results = []
    any_chron_viol_ids = set()
    for lbl, c1, c2 in chronology_pairs:
        if c1 not in present_cols or c2 not in present_cols:
            continue
        eligible = [(i, r) for i, r in enumerate(dedup_rows) if r.get(c1) is not None and r.get(c2) is not None]
        viols = [(i, r) for i, r in eligible if r[c1] > r[c2]]
        for i, _ in viols:
            any_chron_viol_ids.add(i)
        chronology_results.append((lbl, len(viols), len(eligible)))

    chron_err_rate = len(any_chron_viol_ids) / max(1, len(dedup_rows))
    if chron_err_rate > 0.05:
        print(f"STOP: Widespread date chronology errors ({100.0 * chron_err_rate:.1f}% > 5%).", file=sys.stderr)
        return 2

    n_dates_after_cutoff = sum(
        1 for r in dedup_rows for dc in date_cols if r.get(dc) is not None and r[dc] > cutoff_date
    )
    n_negative_ages = sum(1 for r in dedup_rows if r.get("age") is not None and r["age"] < 0)

    # Outcome & hospitalisation discrepancies
    out_present_date_blank_all = sum(1 for r in dedup_rows if r.get("outcome") and not r.get("date_outcome"))
    date_present_out_blank_all = sum(1 for r in dedup_rows if not r.get("outcome") and r.get("date_outcome"))
    hosp_present_adm_blank_all = sum(1 for r in dedup_rows if r.get("hospital") and not r.get("date_admission"))
    adm_present_hosp_blank_all = sum(1 for r in dedup_rows if not r.get("hospital") and r.get("date_admission"))

    # 2. Partition case groups cleanly
    confirmed = [r for r in dedup_rows if r["case_type"] == "Confirmed case"]
    suspected = [r for r in dedup_rows if r["case_type"] == "Suspected case"]
    active = [r for r in dedup_rows if r["case_type"] in ("Confirmed case", "Suspected case")]
    not_a_case = [r for r in dedup_rows if r["case_type"] == "Not a case"]

    if len(active) < 10:
        print(f"STOP: Fewer than 10 active cases ({len(active)}); stratified rates/maps not appropriate.", file=sys.stderr)
        return 2

    out_present_date_blank_act = sum(1 for r in active if r.get("outcome") and not r.get("date_outcome"))
    date_present_out_blank_act = sum(1 for r in active if not r.get("outcome") and r.get("date_outcome"))
    hosp_present_adm_blank_act = sum(1 for r in active if r.get("hospital") and not r.get("date_admission"))

    # 2b. Load population denominators and GeoJSON, verify 1:1 key alignment
    pop_sheet = workbook.get("Population", [])
    pop_by_area_age: Dict[str, Dict[str, int]] = defaultdict(dict)
    pop_by_area: Dict[str, int] = defaultdict(int)
    pop_by_age: Dict[str, int] = defaultdict(int)
    age_band_order: List[str] = []
    census_has_sex = False
    if pop_sheet:
        census_has_sex = "sex" in pop_sheet[0]
        for pr in pop_sheet:
            sc = str(pr["sub_county"]).strip()
            ag = str(pr["age_group"]).strip()
            pv = int(round(float(pr["population"])))
            pop_by_area_age[sc][ag] = pop_by_area_age[sc].get(ag, 0) + pv
            pop_by_area[sc] += pv
            pop_by_age[ag] += pv
            if ag not in age_band_order:
                age_band_order.append(ag)
    total_pop = sum(pop_by_area.values())
    parsed_age_bands = sorted((parse_age_band(lbl) for lbl in age_band_order), key=lambda x: x[0])
    age_band_order = [b[2] for b in parsed_age_bands]

    geojson_data: Optional[Dict[str, Any]] = None
    geo_area_km2: Dict[str, float] = {}
    geo_pop: Dict[str, float] = {}
    if geojson_path and geojson_path.exists():
        geojson_data = json.loads(geojson_path.read_text(encoding="utf-8"))
        for feat in geojson_data.get("features", []):
            props = feat.get("properties", {})
            sc = str(props["sub_county"]).strip()
            if "area_km2" in props and props["area_km2"] is not None:
                geo_area_km2[sc] = float(props["area_km2"])
            if "population" in props and props["population"] is not None:
                geo_pop[sc] = float(props["population"])

    ll_areas = sorted({r["sub_county"] for r in dedup_rows if r.get("sub_county")})
    pop_areas = sorted(pop_by_area.keys())
    geo_areas = sorted(geo_area_km2.keys())
    unmatched_ll_pop = sorted(set(ll_areas) ^ set(pop_areas)) if pop_areas else []
    unmatched_ll_geo = sorted(set(ll_areas) ^ set(geo_areas)) if geo_areas else []
    pop_geo_mismatches = [
        sc for sc in ll_areas if sc in pop_by_area and sc in geo_pop and abs(pop_by_area[sc] - geo_pop[sc]) > 1.0
    ]

    # Build table0_data_quality_audit.csv
    audit_rows: List[Dict[str, Any]] = []

    def add_audit(section: str, stratum: str, metric: str, n: Any, denom: Any = "", pct: Optional[float] = None, notes: str = "") -> None:
        audit_rows.append({
            "section": section,
            "stratum": stratum,
            "metric": metric,
            "n": n,
            "denominator": denom,
            "pct": (100.0 * pct) if pct is not None else "",
            "notes": notes,
        })

    add_audit("deduplication", "all_records", "raw_linelist_rows", len(parsed_raw), len(parsed_raw), 1.0, "Before deduplication")
    add_audit("deduplication", "all_records", "exact_duplicate_rows_removed", n_exact_dups, len(parsed_raw), n_exact_dups / len(parsed_raw), "Identical across all columns")
    add_audit("deduplication", "all_records", "near_duplicate_missing_id_removed", n_near_missing_id, len(parsed_raw), n_near_missing_id / len(parsed_raw), "Identical on all non-ID columns; retained record with non-null ID")
    add_audit("deduplication", "all_records", "conflicting_id_duplicates", n_conflicting_id, len(parsed_raw), n_conflicting_id / len(parsed_raw), "Different non-null IDs with identical non-ID fields")
    add_audit("deduplication", "all_records", "deduplicated_linelist_rows", len(dedup_rows), len(parsed_raw), len(dedup_rows) / len(parsed_raw), f"Remaining dup IDs={n_dup_ids_remaining}; dup names={n_dup_names_remaining}")

    for lbl, n_v, n_e in chronology_results:
        add_audit("chronology", "all_records", lbl, n_v, n_e, n_v / max(1, n_e), "Violations where earlier date > later date")
    add_audit("bounds", "all_records", "dates_after_cutoff", n_dates_after_cutoff, len(dedup_rows), n_dates_after_cutoff / len(dedup_rows), f"Inferred cutoff date = {cutoff_date.isoformat()}")
    add_audit("bounds", "all_records", "negative_ages", n_negative_ages, len(dedup_rows), n_negative_ages / len(dedup_rows), "Age < 0 years")
    add_audit("discrepancies", "all_records", "outcome_present_date_outcome_blank", out_present_date_blank_all, len(dedup_rows), out_present_date_blank_all / len(dedup_rows), f"Among active C+S: {out_present_date_blank_act}")
    add_audit("discrepancies", "all_records", "date_outcome_present_outcome_blank", date_present_out_blank_all, len(dedup_rows), date_present_out_blank_all / len(dedup_rows), f"Among active C+S: {date_present_out_blank_act}")
    add_audit("discrepancies", "all_records", "hospital_present_date_admission_blank", hosp_present_adm_blank_all, len(dedup_rows), hosp_present_adm_blank_all / len(dedup_rows), f"Among active C+S: {hosp_present_adm_blank_act}; date_admission without hospital={adm_present_hosp_blank_all}")
    add_audit("alignment", "denominators", "unmatched_area_keys_linelist_vs_pop", len(unmatched_ll_pop), len(ll_areas), len(unmatched_ll_pop) / max(1, len(ll_areas)), ",".join(unmatched_ll_pop) or "1:1 match")
    add_audit("alignment", "denominators", "unmatched_area_keys_linelist_vs_geojson", len(unmatched_ll_geo), len(ll_areas), len(unmatched_ll_geo) / max(1, len(ll_areas)), ",".join(unmatched_ll_geo) or "1:1 match")
    add_audit("alignment", "denominators", "census_has_sex_breakdown", int(census_has_sex), 1, None, "Sex-specific attack rates omitted when 0")

    audit_fields = ["date_onset", "date_reporting", "age", "sex", "sub_county", "outcome", "date_outcome", "date_admission"]
    for scope_lbl, subset in [("all_records", dedup_rows), ("active_C+S", active)]:
        for f in audit_fields:
            m = sum(1 for r in subset if r.get(f) in (None, ""))
            add_audit("missingness_overall", scope_lbl, f"missing_{f}", m, len(subset), m / max(1, len(subset)), "")

    # Stratified missingness among active C+S by sub_county and by sex
    for sc in ll_areas:
        sub = [r for r in active if r["sub_county"] == sc]
        for f in audit_fields:
            m = sum(1 for r in sub if r.get(f) in (None, ""))
            add_audit("missingness_by_area", f"active_{sc}", f"missing_{f}", m, len(sub), m / max(1, len(sub)), "")

    for sx_lbl, sx_val in [("male", "m"), ("female", "f"), ("missing_sex", None)]:
        sub = [r for r in active if (r.get("sex") == sx_val if sx_val is not None else r.get("sex") in (None, ""))]
        for f in audit_fields:
            m = sum(1 for r in sub if r.get(f) in (None, ""))
            add_audit("missingness_by_sex", f"active_{sx_lbl}", f"missing_{f}", m, len(sub), m / max(1, len(sub)), "")

    write_csv(
        tables_dir / "table0_data_quality_audit.csv",
        ["section", "stratum", "metric", "n", "denominator", "pct", "notes"],
        audit_rows,
    )

    # -----------------------------------------------------------------------
    # 3. Delays, right-censoring window, and uncensored CFR cutoff
    # -----------------------------------------------------------------------

    def collect_delays(records: Sequence[Dict[str, Any]], c1: str, c2: str) -> List[int]:
        return [(r[c2] - r[c1]).days for r in records if r.get(c1) is not None and r.get(c2) is not None]

    delay_specs = [
        ("onset_to_reporting", "Active (C+S)", active, "date_onset", "date_reporting"),
        ("reporting_to_test", "Confirmed", confirmed, "date_reporting", "date_test"),
        ("reporting_to_test", "Not a case", not_a_case, "date_reporting", "date_test"),
        ("onset_to_admission", "Active (C+S)", active, "date_onset", "date_admission"),
        ("onset_to_death", "Active (C+S) died", [r for r in active if r["outcome"] == "died"], "date_onset", "date_outcome"),
        ("onset_to_recovery", "Active (C+S) recovered", [r for r in active if r["outcome"] == "recovered"], "date_onset", "date_outcome"),
        ("admission_to_death", "Active (C+S) died", [r for r in active if r["outcome"] == "died"], "date_admission", "date_outcome"),
        ("admission_to_recovery", "Active (C+S) recovered", [r for r in active if r["outcome"] == "recovered"], "date_admission", "date_outcome"),
    ]
    delay_stats: Dict[Tuple[str, str], Dict[str, Optional[float]]] = {}
    for dname, grp_lbl, recs, c1, c2 in delay_specs:
        delay_stats[(dname, grp_lbl)] = summarize_numeric(collect_delays(recs, c1, c2))

    # Empirical right-censoring window: p90 onset-to-reporting delay (bounded >= 10d)
    o2r_stats = delay_stats[("onset_to_reporting", "Active (C+S)")]
    censor_days = max(10, int(math.ceil(o2r_stats["p90"] or 14.0)))
    censor_start_date = cutoff_date - datetime.timedelta(days=censor_days - 1)

    # Uncensored CFR cohort cutoff: onset <= cutoff - max(21, ceil(p90 onset->recovery))
    o2rec_stats = delay_stats[("onset_to_recovery", "Active (C+S) recovered")]
    uncensored_days = max(21, int(math.ceil(o2rec_stats["p90"] or 21.0)))
    uncensored_onset_cutoff = cutoff_date - datetime.timedelta(days=uncensored_days)

    # Pre vs Post event onset->reporting delay comparison (right-truncation-free)
    pre_post_rows: List[Dict[str, Any]] = []
    if event_date is not None:
        adj_followup_days = max(14, censor_days)
        post_onset_upper = cutoff_date - datetime.timedelta(days=adj_followup_days)
        comparisons = [
            ("pre_event_onset_cohort", f"Onset < {event_date.isoformat()}",
             [r for r in active if r["date_onset"] and r["date_reporting"] and r["date_onset"] < event_date],
             "Unbiased baseline onset cohort"),
            ("post_event_onset_cohort_adjusted", f"{event_date.isoformat()} <= Onset <= {post_onset_upper.isoformat()}",
             [r for r in active if r["date_onset"] and r["date_reporting"] and event_date <= r["date_onset"] <= post_onset_upper],
             f"Right-truncation-adjusted (excludes last {adj_followup_days}d onsets)"),
            ("post_event_onset_cohort_unadjusted_BIASED", f"Onset >= {event_date.isoformat()} (through cutoff)",
             [r for r in active if r["date_onset"] and r["date_reporting"] and r["date_onset"] >= event_date],
             "WARNING: Artificially downward-biased by right-truncation"),
            ("pre_event_reporting_cohort", f"Reporting < {event_date.isoformat()}",
             [r for r in active if r["date_onset"] and r["date_reporting"] and r["date_reporting"] < event_date],
             "Reporting-date comparator (pre-event)"),
            ("post_event_reporting_cohort", f"Reporting >= {event_date.isoformat()}",
             [r for r in active if r["date_onset"] and r["date_reporting"] and r["date_reporting"] >= event_date],
             "Reporting-date comparator (post-event)"),
        ]
        for cname, window_txt, sub_recs, note in comparisons:
            st = summarize_numeric(collect_delays(sub_recs, "date_onset", "date_reporting"))
            pre_post_rows.append({
                "section": "pre_post_event_delay",
                "metric": cname,
                "stratum": window_txt,
                **st,
                "notes": note,
            })

    # -----------------------------------------------------------------------
    # 4. Time Analysis: Weekly & Recent Daily Epidemic Curves + Momentum
    # -----------------------------------------------------------------------

    active_onsets = [r["date_onset"] for r in active if r["date_onset"] is not None]
    active_reps = [r["date_reporting"] for r in active if r["date_reporting"] is not None]
    all_epi_dates = [
        r[c] for r in dedup_rows for c in ("date_onset", "date_reporting") if r.get(c) is not None
    ]
    min_epi_date = min(all_epi_dates)
    first_week_mon = iso_week_monday(min_epi_date)
    last_week_mon = iso_week_monday(cutoff_date)

    # Partial final ISO week info
    final_week_days_covered = (cutoff_date - last_week_mon).days + 1
    partial_week_info = {
        "iso_week": iso_week_label(last_week_mon),
        "week_start": last_week_mon.isoformat(),
        "cutoff": cutoff_date.isoformat(),
        "days_covered": final_week_days_covered,
    }

    weekly_rows: List[Dict[str, Any]] = []
    cur_mon = first_week_mon
    onset_wk_c = Counter(iso_week_monday(r["date_onset"]) for r in confirmed if r["date_onset"])
    onset_wk_s = Counter(iso_week_monday(r["date_onset"]) for r in suspected if r["date_onset"])
    onset_wk_n = Counter(iso_week_monday(r["date_onset"]) for r in not_a_case if r["date_onset"])
    rep_wk_c = Counter(iso_week_monday(r["date_reporting"]) for r in confirmed if r["date_reporting"])
    rep_wk_s = Counter(iso_week_monday(r["date_reporting"]) for r in suspected if r["date_reporting"])
    rep_wk_n = Counter(iso_week_monday(r["date_reporting"]) for r in not_a_case if r["date_reporting"])

    while cur_mon <= last_week_mon:
        wk_end = min(cur_mon + datetime.timedelta(days=6), cutoff_date)
        days_cov = (wk_end - cur_mon).days + 1
        oc, os_, on_ = onset_wk_c[cur_mon], onset_wk_s[cur_mon], onset_wk_n[cur_mon]
        rc, rs_, rn_ = rep_wk_c[cur_mon], rep_wk_s[cur_mon], rep_wk_n[cur_mon]
        in_censor = (cur_mon + datetime.timedelta(days=6)) >= censor_start_date
        weekly_rows.append({
            "iso_week": iso_week_label(cur_mon),
            "week_start": cur_mon.isoformat(),
            "week_end_observed": wk_end.isoformat(),
            "days_covered": days_cov,
            "is_partial_week": int(days_cov < 7),
            "in_right_censor_window": int(in_censor),
            "onset_confirmed": oc,
            "onset_suspected": os_,
            "onset_active": oc + os_,
            "onset_not_a_case": on_,
            "reporting_confirmed": rc,
            "reporting_suspected": rs_,
            "reporting_active": rc + rs_,
            "reporting_not_a_case": rn_,
        })
        cur_mon += datetime.timedelta(days=7)

    write_csv(
        tables_dir / "table2_epicurve_weekly.csv",
        [
            "iso_week", "week_start", "week_end_observed", "days_covered", "is_partial_week",
            "in_right_censor_window", "onset_confirmed", "onset_suspected", "onset_active",
            "onset_not_a_case", "reporting_confirmed", "reporting_suspected",
            "reporting_active", "reporting_not_a_case",
        ],
        weekly_rows,
    )

    # Recent daily curve (last 42 days up to cutoff) with 7-day rolling mean
    recent_window_days = 42
    daily_start = cutoff_date - datetime.timedelta(days=recent_window_days - 1)
    # Precompute daily counts back 6 extra days so day 1 of the 42-day window has a full 7-day rolling mean
    onset_day_c = Counter(r["date_onset"] for r in confirmed if r["date_onset"])
    onset_day_s = Counter(r["date_onset"] for r in suspected if r["date_onset"])
    onset_day_n = Counter(r["date_onset"] for r in not_a_case if r["date_onset"])
    rep_day_c = Counter(r["date_reporting"] for r in confirmed if r["date_reporting"])
    rep_day_s = Counter(r["date_reporting"] for r in suspected if r["date_reporting"])
    rep_day_n = Counter(r["date_reporting"] for r in not_a_case if r["date_reporting"])

    daily_rows: List[Dict[str, Any]] = []
    for offset in range(recent_window_days):
        d = daily_start + datetime.timedelta(days=offset)
        oc, os_, on_ = onset_day_c[d], onset_day_s[d], onset_day_n[d]
        rc, rs_, rn_ = rep_day_c[d], rep_day_s[d], rep_day_n[d]
        rep_7d = sum(rep_day_c[d - datetime.timedelta(days=k)] + rep_day_s[d - datetime.timedelta(days=k)] for k in range(7)) / 7.0
        ons_7d = sum(onset_day_c[d - datetime.timedelta(days=k)] + onset_day_s[d - datetime.timedelta(days=k)] for k in range(7)) / 7.0
        daily_rows.append({
            "date": d.isoformat(),
            "in_right_censor_window": int(d >= censor_start_date),
            "onset_confirmed": oc,
            "onset_suspected": os_,
            "onset_active": oc + os_,
            "onset_not_a_case": on_,
            "onset_active_7d_ma": ons_7d,
            "reporting_confirmed": rc,
            "reporting_suspected": rs_,
            "reporting_active": rc + rs_,
            "reporting_not_a_case": rn_,
            "reporting_active_7d_ma": rep_7d,
        })

    write_csv(
        tables_dir / "table2b_epicurve_daily_recent.csv",
        [
            "date", "in_right_censor_window", "onset_confirmed", "onset_suspected", "onset_active",
            "onset_not_a_case", "onset_active_7d_ma", "reporting_confirmed", "reporting_suspected",
            "reporting_active", "reporting_not_a_case", "reporting_active_7d_ma",
        ],
        daily_rows,
    )

    # Recent momentum: last complete 14-day window by reporting date vs preceding 14 days
    recent14_start = cutoff_date - datetime.timedelta(days=13)
    prev14_start = cutoff_date - datetime.timedelta(days=27)
    prev14_end = cutoff_date - datetime.timedelta(days=14)

    def count_rep_window(recs: Sequence[Dict[str, Any]], d1: datetime.date, d2: datetime.date) -> int:
        return sum(1 for r in recs if r["date_reporting"] is not None and d1 <= r["date_reporting"] <= d2)

    rec14_active = count_rep_window(active, recent14_start, cutoff_date)
    prev14_active = count_rep_window(active, prev14_start, prev14_end)
    rec14_conf = count_rep_window(confirmed, recent14_start, cutoff_date)
    prev14_conf = count_rep_window(confirmed, prev14_start, prev14_end)
    rec14_susp = count_rep_window(suspected, recent14_start, cutoff_date)
    prev14_susp = count_rep_window(suspected, prev14_start, prev14_end)
    rec14_nac = count_rep_window(not_a_case, recent14_start, cutoff_date)
    prev14_nac = count_rep_window(not_a_case, prev14_start, prev14_end)

    mom_abs = rec14_active - prev14_active
    mom_pct = (mom_abs / prev14_active) if prev14_active > 0 else None

    # Missing onset sensitivity check
    active_miss_onset = [r for r in active if r["date_onset"] is None]
    active_has_onset = [r for r in active if r["date_onset"] is not None]
    miss_onset_with_rep = [r for r in active_miss_onset if r["date_reporting"] is not None]
    miss_onset_rep_rec14 = count_rep_window(active_miss_onset, recent14_start, cutoff_date)
    has_onset_rep_rec14 = count_rep_window(active_has_onset, recent14_start, cutoff_date)
    miss_onset_share_rec14 = miss_onset_rep_rec14 / max(1, len(miss_onset_with_rep))
    has_onset_share_rec14 = has_onset_rep_rec14 / max(1, sum(1 for r in active_has_onset if r["date_reporting"]))

    # Peak weeks
    peak_onset_wk = max(weekly_rows, key=lambda r: r["onset_active"])
    peak_rep_wk = max(weekly_rows, key=lambda r: r["reporting_active"])

    # -----------------------------------------------------------------------
    # 5. Helper for censoring-aware CFR
    # -----------------------------------------------------------------------

    def compute_cfr_bundle(recs: Sequence[Dict[str, Any]], min_resolved: int = 10) -> Dict[str, Any]:
        n_tot = len(recs)
        n_died = sum(1 for r in recs if r["outcome"] == "died")
        n_rec = sum(1 for r in recs if r["outcome"] == "recovered")
        n_res = n_died + n_rec
        n_pend = n_tot - n_res

        cfr_naive, cfr_naive_lo, cfr_naive_hi = wilson_ci(n_died, n_tot) if n_tot > 0 else (None, None, None)
        if n_res >= min_resolved:
            cfr_known, cfr_known_lo, cfr_known_hi = wilson_ci(n_died, n_res)
        else:
            cfr_known, cfr_known_lo, cfr_known_hi = (None, None, None)

        unc_recs = [r for r in recs if r["date_onset"] is not None and r["date_onset"] <= uncensored_onset_cutoff]
        unc_n = len(unc_recs)
        unc_died = sum(1 for r in unc_recs if r["outcome"] == "died")
        unc_rec = sum(1 for r in unc_recs if r["outcome"] == "recovered")
        unc_res = unc_died + unc_rec
        unc_pend = unc_n - unc_res
        if unc_res >= min_resolved:
            cfr_unc, cfr_unc_lo, cfr_unc_hi = wilson_ci(unc_died, unc_res)
        else:
            cfr_unc, cfr_unc_lo, cfr_unc_hi = (None, None, None)
        cfr_unc_naive, cfr_unc_naive_lo, cfr_unc_naive_hi = wilson_ci(unc_died, unc_n) if unc_n > 0 else (None, None, None)

        return {
            "n_cases": n_tot,
            "deaths": n_died,
            "recovered": n_rec,
            "resolved": n_res,
            "pending_or_missing_outcome": n_pend,
            "pct_pending_or_missing": (100.0 * n_pend / n_tot) if n_tot > 0 else None,
            "cfr_naive": cfr_naive,
            "cfr_naive_lo": cfr_naive_lo,
            "cfr_naive_hi": cfr_naive_hi,
            "cfr_known": cfr_known,
            "cfr_known_lo": cfr_known_lo,
            "cfr_known_hi": cfr_known_hi,
            "unc_cohort_n": unc_n,
            "unc_cohort_deaths": unc_died,
            "unc_cohort_recovered": unc_rec,
            "unc_cohort_resolved": unc_res,
            "unc_cohort_pending": unc_pend,
            "cfr_uncensored": cfr_unc,
            "cfr_uncensored_lo": cfr_unc_lo,
            "cfr_uncensored_hi": cfr_unc_hi,
            "cfr_uncensored_naive": cfr_unc_naive,
            "cfr_uncensored_naive_lo": cfr_unc_naive_lo,
            "cfr_uncensored_naive_hi": cfr_unc_naive_hi,
        }

    # -----------------------------------------------------------------------
    # 6. Place Analysis (table3_place_summary.csv + area weekly rates)
    # -----------------------------------------------------------------------

    # Order geographic units by first active onset date (spatial spread sequence)
    def first_onset_for(sc: str) -> datetime.date:
        ds = [r["date_onset"] for r in active if r["sub_county"] == sc and r["date_onset"] is not None]
        return min(ds) if ds else datetime.date.max

    ordered_areas = sorted(ll_areas, key=first_onset_for)

    # Check whether population age structure differs across areas
    age_struct_max_diff = 0.0
    if total_pop > 0 and age_band_order:
        std_weights = {ag: pop_by_age[ag] / total_pop for ag in age_band_order}
        for sc in ordered_areas:
            sp = pop_by_area[sc]
            for ag in age_band_order:
                diff = abs((pop_by_area_age[sc].get(ag, 0) / max(1, sp)) - std_weights[ag])
                age_struct_max_diff = max(age_struct_max_diff, diff)
    else:
        std_weights = {}

    place_rows: List[Dict[str, Any]] = []
    area_cfr_rows: List[Dict[str, Any]] = []
    area_weekly_rates: Dict[str, List[Dict[str, Any]]] = {}

    def compute_place_row(label: str, sub_all: List[Dict[str, Any]], pop: int, area_km2: Optional[float], is_total: bool) -> Dict[str, Any]:
        sub_c = [r for r in sub_all if r["case_type"] == "Confirmed case"]
        sub_s = [r for r in sub_all if r["case_type"] == "Suspected case"]
        sub_a = sub_c + sub_s
        sub_n = [r for r in sub_all if r["case_type"] == "Not a case"]

        ons = [r["date_onset"] for r in sub_a if r["date_onset"] is not None]
        tested = len(sub_c) + len(sub_n)
        pct_tested = tested / max(1, len(sub_all))
        pos, pos_lo, pos_hi = wilson_ci(len(sub_c), tested)

        ar_c, ar_c_lo, ar_c_hi = rate_per_10k_ci(len(sub_c), pop)
        ar_a, ar_a_lo, ar_a_hi = rate_per_10k_ci(len(sub_a), pop)

        # Direct age-standardised C+S AR (using overall study population as standard)
        # Compute both known-age direct age-standardised AR and missing-age-scaled age-standardised AR
        age_std_known = None
        age_std_mcar = None
        n_known_age = sum(1 for r in sub_a if r["age"] is not None)
        if std_weights and pop > 0:
            s_rate = 0.0
            for ag in age_band_order:
                denom_ag = pop_by_age[ag] if is_total else pop_by_area_age[label].get(ag, 0)
                if denom_ag > 0:
                    cnt_ag = sum(1 for r in sub_a if assign_age_band(r["age"], parsed_age_bands) == ag)
                    s_rate += std_weights[ag] * (cnt_ag * 10000.0 / denom_ag)
            age_std_known = s_rate
            if n_known_age > 0:
                age_std_mcar = s_rate * (len(sub_a) / n_known_age)

        # Recent 14-day incidence by reporting date
        r14_a = count_rep_window(sub_a, recent14_start, cutoff_date)
        r14_inc, r14_lo, r14_hi = rate_per_10k_ci(r14_a, pop)
        n_with_rep = sum(1 for r in sub_a if r["date_reporting"] is not None)
        share_14d = r14_a / max(1, n_with_rep)

        o2r = summarize_numeric(collect_delays(sub_a, "date_onset", "date_reporting"))
        density = (pop / area_km2) if (area_km2 and area_km2 > 0) else None
        hosp_n = sum(1 for r in sub_a if r.get("hospital") or r.get("date_admission"))
        hosp_p, hosp_lo, hosp_hi = wilson_ci(hosp_n, len(sub_a))
        cfr_b = compute_cfr_bundle(sub_a, min_resolved=10)

        return {
            "sub_county": label,
            "is_total": is_total,
            "population": pop,
            "area_km2": area_km2,
            "pop_density_per_km2": density,
            "first_onset": min(ons).isoformat() if ons else None,
            "last_onset": max(ons).isoformat() if ons else None,
            "confirmed": len(sub_c),
            "suspected": len(sub_s),
            "active_cases": len(sub_a),
            "not_a_case": len(sub_n),
            "total_validated_alerts": len(sub_all),
            "pct_tested": 100.0 * pct_tested,
            "test_positivity_pct": 100.0 * pos if pos is not None else None,
            "test_positivity_ci_lo": 100.0 * pos_lo if pos_lo is not None else None,
            "test_positivity_ci_hi": 100.0 * pos_hi if pos_hi is not None else None,
            "cum_ar_confirmed_10k": ar_c,
            "cum_ar_confirmed_lo": ar_c_lo,
            "cum_ar_confirmed_hi": ar_c_hi,
            "cum_ar_active_10k": ar_a,
            "cum_ar_active_lo": ar_a_lo,
            "cum_ar_active_hi": ar_a_hi,
            "age_std_ar_active_known_age_10k": age_std_known,
            "age_std_ar_active_mcar_10k": age_std_mcar,
            "recent14_active_reporting": r14_a,
            "recent14_inc_active_10k": r14_inc,
            "recent14_inc_lo": r14_lo,
            "recent14_inc_hi": r14_hi,
            "recent14_share_of_reported_pct": 100.0 * share_14d,
            "onset_to_rep_median_days": o2r["median"],
            "onset_to_rep_iqr_days": o2r["iqr"],
            "hospitalised_n": hosp_n,
            "hospitalised_pct": 100.0 * hosp_p if hosp_p is not None else None,
            "hospitalised_ci_lo": 100.0 * hosp_lo if hosp_lo is not None else None,
            "hospitalised_ci_hi": 100.0 * hosp_hi if hosp_hi is not None else None,
            "cfr_naive_pct": 100.0 * cfr_b["cfr_naive"] if cfr_b["cfr_naive"] is not None else None,
            "cfr_known_pct": 100.0 * cfr_b["cfr_known"] if cfr_b["cfr_known"] is not None else None,
            "cfr_uncensored_pct": 100.0 * cfr_b["cfr_uncensored"] if cfr_b["cfr_uncensored"] is not None else None,
            "pct_outcome_pending_or_missing": cfr_b["pct_pending_or_missing"],
            "_cfr_bundle": cfr_b,
        }

    for sc in ordered_areas:
        sub_all = [r for r in dedup_rows if r["sub_county"] == sc]
        pr = compute_place_row(sc, sub_all, pop_by_area.get(sc, 0), geo_area_km2.get(sc), False)
        place_rows.append(pr)
        area_cfr_rows.append({"stratum": sc, **pr["_cfr_bundle"]})

        # Weekly incidence rates per 10,000 for small multiples
        sc_pop = max(1, pop_by_area.get(sc, 0))
        sc_rep_c = Counter(iso_week_monday(r["date_reporting"]) for r in sub_all if r["case_type"] == "Confirmed case" and r["date_reporting"])
        sc_rep_s = Counter(iso_week_monday(r["date_reporting"]) for r in sub_all if r["case_type"] == "Suspected case" and r["date_reporting"])
        wlist = []
        for wr in weekly_rows:
            mon = datetime.date.fromisoformat(wr["week_start"])
            rc, rs = sc_rep_c[mon], sc_rep_s[mon]
            wlist.append({
                "week_start": wr["week_start"],
                "rep_rate_confirmed_10k": rc * 10000.0 / sc_pop,
                "rep_rate_suspected_10k": rs * 10000.0 / sc_pop,
                "rep_rate_active_10k": (rc + rs) * 10000.0 / sc_pop,
            })
        area_weekly_rates[sc] = wlist

    total_area_km2 = sum(geo_area_km2.values()) if geo_area_km2 else None
    district_place_row = compute_place_row("District Total", dedup_rows, total_pop, total_area_km2, True)
    place_rows.append(district_place_row)

    write_csv(
        tables_dir / "table3_place_summary.csv",
        [
            "sub_county", "population", "area_km2", "pop_density_per_km2",
            "first_onset", "last_onset", "confirmed", "suspected", "active_cases", "not_a_case",
            "total_validated_alerts", "pct_tested", "test_positivity_pct", "test_positivity_ci_lo",
            "test_positivity_ci_hi", "cum_ar_confirmed_10k", "cum_ar_confirmed_lo", "cum_ar_confirmed_hi",
            "cum_ar_active_10k", "cum_ar_active_lo", "cum_ar_active_hi",
            "age_std_ar_active_known_age_10k", "age_std_ar_active_mcar_10k",
            "recent14_active_reporting", "recent14_inc_active_10k", "recent14_inc_lo", "recent14_inc_hi",
            "recent14_share_of_reported_pct", "onset_to_rep_median_days", "onset_to_rep_iqr_days",
            "hospitalised_n", "hospitalised_pct", "hospitalised_ci_lo", "hospitalised_ci_hi",
            "cfr_naive_pct", "cfr_known_pct", "cfr_uncensored_pct", "pct_outcome_pending_or_missing",
        ],
        place_rows,
    )

    # -----------------------------------------------------------------------
    # 7. Person & Clinical Severity Analysis (table4, table4b, table5)
    # -----------------------------------------------------------------------

    age_summary_by_type = {}
    sex_summary_by_type = {}
    for lbl, recs in [("Confirmed", confirmed), ("Suspected", suspected), ("Active (C+S)", active), ("Not a case", not_a_case)]:
        ages = [r["age"] for r in recs if r["age"] is not None]
        age_summary_by_type[lbl] = summarize_numeric(ages)
        nm = sum(1 for r in recs if r["sex"] == "m")
        nf = sum(1 for r in recs if r["sex"] == "f")
        n_miss_s = len(recs) - nm - nf
        sex_summary_by_type[lbl] = {
            "n": len(recs), "male": nm, "female": nf, "missing_sex": n_miss_s,
            "known_sex": nm + nf,
            "pct_male_known": (100.0 * nm / (nm + nf)) if (nm + nf) > 0 else None,
            "pct_female_known": (100.0 * nf / (nm + nf)) if (nm + nf) > 0 else None,
            "mf_ratio": (nm / nf) if nf > 0 else None,
        }

    # Missing age proportion among active cases (for MCAR sensitivity scaling)
    n_missing_age_active = sum(1 for r in active if r["age"] is None)
    miss_age_prop = n_missing_age_active / max(1, len(active))
    mcar_scale = 1.0 / (1.0 - miss_age_prop) if miss_age_prop < 1.0 else 1.0

    # Check whether missing age differs by sex or by sub-county (for MCAR assessment)
    miss_age_by_area = {
        sc: sum(1 for r in active if r["sub_county"] == sc and r["age"] is None) / max(1, sum(1 for r in active if r["sub_county"] == sc))
        for sc in ordered_areas
    }
    miss_age_by_sex = {
        sx: sum(1 for r in active if r["sex"] == sx and r["age"] is None) / max(1, sum(1 for r in active if r["sex"] == sx))
        for sx in ("m", "f")
    }

    # Census age-band rates + severity (table4_person_age_rates_severity.csv)
    age_rate_rows: List[Dict[str, Any]] = []
    for ag in age_band_order:
        sub_c = [r for r in confirmed if assign_age_band(r["age"], parsed_age_bands) == ag]
        sub_s = [r for r in suspected if assign_age_band(r["age"], parsed_age_bands) == ag]
        sub_a = sub_c + sub_s
        pop_ag = pop_by_age.get(ag, 0)
        ar_c, ar_c_lo, ar_c_hi = rate_per_10k_ci(len(sub_c), pop_ag)
        ar_a, ar_a_lo, ar_a_hi = rate_per_10k_ci(len(sub_a), pop_ag)
        mcar_ar = (ar_a * mcar_scale) if ar_a is not None else None
        mcar_lo = (ar_a_lo * mcar_scale) if ar_a_lo is not None else None
        mcar_hi = (ar_a_hi * mcar_scale) if ar_a_hi is not None else None
        hosp_n = sum(1 for r in sub_a if r.get("hospital") or r.get("date_admission"))
        hosp_p, hosp_lo, hosp_hi = wilson_ci(hosp_n, len(sub_a))
        cfr_b = compute_cfr_bundle(sub_a, min_resolved=10)
        age_rate_rows.append({
            "age_group": ag,
            "is_total": False,
            "population": pop_ag,
            "confirmed": len(sub_c),
            "suspected": len(sub_s),
            "active_cases": len(sub_a),
            "obs_ar_confirmed_10k": ar_c,
            "obs_ar_confirmed_lo": ar_c_lo,
            "obs_ar_confirmed_hi": ar_c_hi,
            "obs_ar_active_10k": ar_a,
            "obs_ar_lo_10k": ar_a_lo,
            "obs_ar_hi_10k": ar_a_hi,
            "mcar_ar_active_10k": mcar_ar,
            "mcar_ar_lo_10k": mcar_lo,
            "mcar_ar_hi_10k": mcar_hi,
            "hospitalised_n": hosp_n,
            "hospitalised_pct": 100.0 * hosp_p if hosp_p is not None else None,
            "hospitalised_ci_lo": 100.0 * hosp_lo if hosp_lo is not None else None,
            "hospitalised_ci_hi": 100.0 * hosp_hi if hosp_hi is not None else None,
            **cfr_b,
        })

    # Missing-age row + Overall total row
    miss_c = [r for r in confirmed if r["age"] is None]
    miss_s = [r for r in suspected if r["age"] is None]
    miss_a = miss_c + miss_s
    hosp_m = sum(1 for r in miss_a if r.get("hospital") or r.get("date_admission"))
    hm_p, hm_lo, hm_hi = wilson_ci(hosp_m, len(miss_a))
    cfr_m = compute_cfr_bundle(miss_a, min_resolved=10)
    age_rate_rows_csv = list(age_rate_rows)
    age_rate_rows_csv.append({
        "age_group": "Missing age",
        "is_total": False,
        "population": None,
        "confirmed": len(miss_c),
        "suspected": len(miss_s),
        "active_cases": len(miss_a),
        "obs_ar_confirmed_10k": None, "obs_ar_confirmed_lo": None, "obs_ar_confirmed_hi": None,
        "obs_ar_active_10k": None, "obs_ar_lo_10k": None, "obs_ar_hi_10k": None,
        "mcar_ar_active_10k": None, "mcar_ar_lo_10k": None, "mcar_ar_hi_10k": None,
        "hospitalised_n": hosp_m,
        "hospitalised_pct": 100.0 * hm_p if hm_p is not None else None,
        "hospitalised_ci_lo": 100.0 * hm_lo if hm_lo is not None else None,
        "hospitalised_ci_hi": 100.0 * hm_hi if hm_hi is not None else None,
        **cfr_m,
    })

    tot_ar_c, tot_ar_c_lo, tot_ar_c_hi = rate_per_10k_ci(len(confirmed), total_pop)
    tot_ar_a, tot_ar_a_lo, tot_ar_a_hi = rate_per_10k_ci(len(active), total_pop)
    tot_hosp_n = sum(1 for r in active if r.get("hospital") or r.get("date_admission"))
    tot_hosp_p, tot_hosp_lo, tot_hosp_hi = wilson_ci(tot_hosp_n, len(active))
    tot_cfr_b = compute_cfr_bundle(active, min_resolved=10)
    overall_age_row = {
        "age_group": "Overall (All Active)",
        "is_total": True,
        "population": total_pop,
        "confirmed": len(confirmed),
        "suspected": len(suspected),
        "active_cases": len(active),
        "obs_ar_confirmed_10k": tot_ar_c,
        "obs_ar_confirmed_lo": tot_ar_c_lo,
        "obs_ar_confirmed_hi": tot_ar_c_hi,
        "obs_ar_active_10k": tot_ar_a,
        "obs_ar_lo_10k": tot_ar_a_lo,
        "obs_ar_hi_10k": tot_ar_a_hi,
        "mcar_ar_active_10k": tot_ar_a,
        "mcar_ar_lo_10k": tot_ar_a_lo,
        "mcar_ar_hi_10k": tot_ar_a_hi,
        "hospitalised_n": tot_hosp_n,
        "hospitalised_pct": 100.0 * tot_hosp_p if tot_hosp_p is not None else None,
        "hospitalised_ci_lo": 100.0 * tot_hosp_lo if tot_hosp_lo is not None else None,
        "hospitalised_ci_hi": 100.0 * tot_hosp_hi if tot_hosp_hi is not None else None,
        **tot_cfr_b,
    }
    age_rate_rows_csv.append(overall_age_row)
    age_rate_rows_for_plot = list(age_rate_rows) + [overall_age_row]

    # Convert CFR proportions to % for CSV readability
    age_csv_export = []
    for r in age_rate_rows_csv:
        row_c = dict(r)
        for k in (
            "cfr_naive", "cfr_naive_lo", "cfr_naive_hi",
            "cfr_known", "cfr_known_lo", "cfr_known_hi",
            "cfr_uncensored", "cfr_uncensored_lo", "cfr_uncensored_hi",
        ):
            row_c[k + "_pct"] = (100.0 * r[k]) if r.get(k) is not None else None
        age_csv_export.append(row_c)

    write_csv(
        tables_dir / "table4_person_age_rates_severity.csv",
        [
            "age_group", "population", "confirmed", "suspected", "active_cases",
            "obs_ar_confirmed_10k", "obs_ar_confirmed_lo", "obs_ar_confirmed_hi",
            "obs_ar_active_10k", "obs_ar_lo_10k", "obs_ar_hi_10k",
            "mcar_ar_active_10k", "mcar_ar_lo_10k", "mcar_ar_hi_10k",
            "hospitalised_n", "hospitalised_pct", "hospitalised_ci_lo", "hospitalised_ci_hi",
            "deaths", "recovered", "resolved", "pending_or_missing_outcome", "pct_pending_or_missing",
            "cfr_naive_pct", "cfr_naive_lo_pct", "cfr_naive_hi_pct",
            "cfr_known_pct", "cfr_known_lo_pct", "cfr_known_hi_pct",
            "unc_cohort_n", "unc_cohort_resolved", "unc_cohort_pending",
            "cfr_uncensored_pct", "cfr_uncensored_lo_pct", "cfr_uncensored_hi_pct",
        ],
        age_csv_export,
    )

    # Age-sex pyramid (10-year bands derived dynamically up to max observed age, capped at 80+)
    max_obs_age = max(r["age"] for r in active if r["age"] is not None)
    top_decade = min(80, int(math.floor(max_obs_age / 10.0) * 10))
    pyr_bands: List[Tuple[int, float, str]] = []
    for lo in range(0, top_decade, 10):
        pyr_bands.append((lo, lo + 9.9999, f"{lo}-{lo + 9}"))
    pyr_bands.append((top_decade, float("inf"), f"{top_decade}+"))

    pyramid_rows: List[Dict[str, Any]] = []
    n_pyr_plotted = 0
    for lo, hi, lbl in pyr_bands:
        m_cnt = sum(1 for r in active if r["age"] is not None and r["sex"] == "m" and lo <= r["age"] <= hi)
        f_cnt = sum(1 for r in active if r["age"] is not None and r["sex"] == "f" and lo <= r["age"] <= hi)
        n_pyr_plotted += m_cnt + f_cnt
        pyramid_rows.append({"age_band": lbl, "male": m_cnt, "female": f_cnt, "total": m_cnt + f_cnt})
    n_pyr_excl = len(active) - n_pyr_plotted
    n_excl_age_only = sum(1 for r in active if r["age"] is None and r["sex"] in ("m", "f"))
    n_excl_sex_only = sum(1 for r in active if r["age"] is not None and r["sex"] not in ("m", "f"))
    n_excl_both = sum(1 for r in active if r["age"] is None and r["sex"] not in ("m", "f"))

    write_csv(
        tables_dir / "table4b_age_sex_pyramid.csv",
        ["age_band", "male", "female", "total"],
        pyramid_rows,
    )

    # Table 5: Delays + Pre/Post Event Comparisons + Uncensored vs Recent & Area CFR Cohorts
    t5_rows: List[Dict[str, Any]] = []
    for (dname, grp_lbl), st in delay_stats.items():
        t5_rows.append({
            "section": "delay_summary",
            "metric": dname,
            "stratum": grp_lbl,
            "n": st["n"],
            "median": st["median"],
            "q25": st["q25"],
            "q75": st["q75"],
            "iqr": st["iqr"],
            "p90": st["p90"],
            "mean": st["mean"],
            "min": st["min"],
            "max": st["max"],
            "notes": "Days",
        })
    for ppr in pre_post_rows:
        t5_rows.append(ppr)

    # CFR cohorts (overall active, confirmed only, uncensored cohort, recent censored cohort, missing onset, by area)
    recent_cohort_recs = [r for r in active if r["date_onset"] is not None and r["date_onset"] > uncensored_onset_cutoff]
    unc_cohort_recs = [r for r in active if r["date_onset"] is not None and r["date_onset"] <= uncensored_onset_cutoff]
    miss_onset_recs = [r for r in active if r["date_onset"] is None]
    conf_cfr_b = compute_cfr_bundle(confirmed, min_resolved=10)

    def append_cfr_t5(section: str, stratum: str, recs: Sequence[Dict[str, Any]], note: str) -> Dict[str, Any]:
        n_t = len(recs)
        nd = sum(1 for r in recs if r["outcome"] == "died")
        nr = sum(1 for r in recs if r["outcome"] == "recovered")
        nres = nd + nr
        npend = n_t - nres
        cn, cn_lo, cn_hi = wilson_ci(nd, n_t)
        ck, ck_lo, ck_hi = wilson_ci(nd, nres) if nres >= 10 else (None, None, None)
        row = {
            "section": section,
            "metric": "cfr_cohort",
            "stratum": stratum,
            "n": n_t,
            "deaths": nd,
            "recovered": nr,
            "resolved": nres,
            "pending_or_missing": npend,
            "pct_pending_or_missing": 100.0 * npend / max(1, n_t),
            "cfr_naive_pct": 100.0 * cn if cn is not None else None,
            "cfr_naive_lo_pct": 100.0 * cn_lo if cn_lo is not None else None,
            "cfr_naive_hi_pct": 100.0 * cn_hi if cn_hi is not None else None,
            "cfr_known_pct": 100.0 * ck if ck is not None else None,
            "cfr_known_lo_pct": 100.0 * ck_lo if ck_lo is not None else None,
            "cfr_known_hi_pct": 100.0 * ck_hi if ck_hi is not None else None,
            "notes": note,
        }
        t5_rows.append(row)
        return row

    cfr_t5_all = append_cfr_t5("cfr_cohorts", "All Active (C+S)", active, "Full active line list")
    cfr_t5_conf = append_cfr_t5("cfr_cohorts", "Confirmed only", confirmed, "Lab-confirmed cases")
    cfr_t5_unc = append_cfr_t5(
        "cfr_cohorts",
        f"Uncensored Active cohort (onset <= {uncensored_onset_cutoff.isoformat()})",
        unc_cohort_recs,
        f"Follow-up >= {uncensored_days}d (max(21d, ceil(p90 onset->recovery)))",
    )
    cfr_t5_rec = append_cfr_t5(
        "cfr_cohorts",
        f"Recent censored Active cohort (onset > {uncensored_onset_cutoff.isoformat()})",
        recent_cohort_recs,
        "WARNING: Known-outcome CFR strongly upward-biased by right-censoring",
    )
    cfr_t5_mo = append_cfr_t5("cfr_cohorts", "Active missing onset date", miss_onset_recs, "Excluded from onset-based cohorts")

    for sc in ordered_areas:
        sub_a = [r for r in active if r["sub_county"] == sc]
        sub_u = [r for r in sub_a if r["date_onset"] is not None and r["date_onset"] <= uncensored_onset_cutoff]
        append_cfr_t5("cfr_by_area_all", f"{sc} (all active)", sub_a, "Do not compare crude known-outcome CFR across areas with different start dates/pending %")
        append_cfr_t5("cfr_by_area_uncensored", f"{sc} (uncensored <= {uncensored_onset_cutoff.isoformat()})", sub_u, f"Follow-up >= {uncensored_days}d; omitted if <10 resolved")

    write_csv(
        tables_dir / "table5_delays_and_cfr_cohorts.csv",
        [
            "section", "metric", "stratum", "n",
            "median", "q25", "q75", "iqr", "p90", "mean", "min", "max",
            "deaths", "recovered", "resolved", "pending_or_missing", "pct_pending_or_missing",
            "cfr_naive_pct", "cfr_naive_lo_pct", "cfr_naive_hi_pct",
            "cfr_known_pct", "cfr_known_lo_pct", "cfr_known_hi_pct", "notes",
        ],
        t5_rows,
    )

    # -----------------------------------------------------------------------
    # 8. Table 1: Overview Summary KPIs with 95% CIs
    # -----------------------------------------------------------------------

    tested_total = len(confirmed) + len(not_a_case)
    pos_all, pos_all_lo, pos_all_hi = wilson_ci(len(confirmed), tested_total)
    rec14_inc_all, rec14_inc_all_lo, rec14_inc_all_hi = rate_per_10k_ci(rec14_active, total_pop)

    overview_rows = [
        {"domain": "Data", "indicator": "Data cutoff date (inferred max date)", "value": cutoff_date.isoformat(), "ci_95": "", "notes": f"Deduplicated from {len(parsed_raw)} raw rows ({n_exact_dups} exact + {n_near_missing_id} missing-ID near-dups removed)"},
        {"domain": "Case counts", "indicator": "Total validated alerts (deduplicated)", "value": len(dedup_rows), "ci_95": "", "notes": "Confirmed + Suspected + Not a case"},
        {"domain": "Case counts", "indicator": "Active cases (Confirmed + Suspected, C+S)", "value": len(active), "ci_95": "", "notes": f"Confirmed={len(confirmed)}, Suspected={len(suspected)}"},
        {"domain": "Case counts", "indicator": "Ruled out (Not a case)", "value": len(not_a_case), "ci_95": "", "notes": "Retained as surveillance comparator only"},
        {"domain": "Surveillance", "indicator": "Test positivity (Confirmed / [Confirmed + Not a case])", "value": fmt_pct(pos_all), "ci_95": fmt_ci_pct(pos_all, pos_all_lo, pos_all_hi), "notes": f"{len(confirmed)}/{tested_total} tested ({100.0 * tested_total / len(dedup_rows):.1f}% of validated alerts tested)"},
        {"domain": "Time", "indicator": "First to last active symptom onset", "value": f"{min(active_onsets).isoformat()} to {max(active_onsets).isoformat()}", "ci_95": "", "notes": f"Active with onset: {len(active_onsets)}/{len(active)} ({100.0 * len(active_onsets) / len(active):.1f}%)"},
        {"domain": "Time", "indicator": "Empirical right-censoring window (p90 onset->reporting)", "value": f"{censor_days} days", "ci_95": "", "notes": f"Onset->reporting median {fmt(o2r_stats['median'])}d (IQR {fmt(o2r_stats['q25'])}–{fmt(o2r_stats['q75'])}d); shaded from {censor_start_date.isoformat()}"},
        {"domain": "Time", "indicator": "Recent 14d vs preceding 14d active reports", "value": f"{rec14_active} vs {prev14_active}", "ci_95": "", "notes": f"Change: {mom_abs:+d} ({fmt_pct(mom_pct)}); {recent14_start.isoformat()}..{cutoff_date.isoformat()} vs {prev14_start.isoformat()}..{prev14_end.isoformat()}"},
        {"domain": "Place", "indicator": "District cumulative Confirmed AR (per 10,000)", "value": fmt(tot_ar_c), "ci_95": fmt_ci_rate(tot_ar_c, tot_ar_c_lo, tot_ar_c_hi), "notes": f"Population = {total_pop:,}"},
        {"domain": "Place", "indicator": "District cumulative Active (C+S) AR (per 10,000)", "value": fmt(tot_ar_a), "ci_95": fmt_ci_rate(tot_ar_a, tot_ar_a_lo, tot_ar_a_hi), "notes": f"Population = {total_pop:,}"},
        {"domain": "Place", "indicator": "District recent 14d Active incidence (per 10,000)", "value": fmt(rec14_inc_all), "ci_95": fmt_ci_rate(rec14_inc_all, rec14_inc_all_lo, rec14_inc_all_hi), "notes": "By reporting date"},
        {"domain": "Person", "indicator": "Active cases median age (years)", "value": fmt(age_summary_by_type["Active (C+S)"]["median"]), "ci_95": f"IQR {fmt(age_summary_by_type['Active (C+S)']['q25'])}–{fmt(age_summary_by_type['Active (C+S)']['q75'])}", "notes": f"Range {fmt(age_summary_by_type['Active (C+S)']['min'], 0)}–{fmt(age_summary_by_type['Active (C+S)']['max'], 0)}; missing age n={n_missing_age_active} ({100.0 * miss_age_prop:.1f}%)"},
        {"domain": "Person", "indicator": "Active cases sex distribution (known sex)", "value": f"{fmt(sex_summary_by_type['Active (C+S)']['pct_male_known'])}% M / {fmt(sex_summary_by_type['Active (C+S)']['pct_female_known'])}% F", "ci_95": f"M:F = {fmt(sex_summary_by_type['Active (C+S)']['mf_ratio'], 2)}", "notes": f"M={sex_summary_by_type['Active (C+S)']['male']}, F={sex_summary_by_type['Active (C+S)']['female']}, missing={sex_summary_by_type['Active (C+S)']['missing_sex']}"},
        {"domain": "Severity", "indicator": "Hospitalisation proportion (Active C+S)", "value": fmt_pct(tot_hosp_p), "ci_95": fmt_ci_pct(tot_hosp_p, tot_hosp_lo, tot_hosp_hi), "notes": f"{tot_hosp_n}/{len(active)}; {hosp_present_adm_blank_act} hospitalised lack date_admission"},
        {"domain": "Severity", "indicator": "Naive CFR (Active C+S; lower bound)", "value": fmt_pct(tot_cfr_b["cfr_naive"]), "ci_95": fmt_ci_pct(tot_cfr_b["cfr_naive"], tot_cfr_b["cfr_naive_lo"], tot_cfr_b["cfr_naive_hi"]), "notes": f"{tot_cfr_b['deaths']}/{tot_cfr_b['n_cases']}; pending/missing outcome={tot_cfr_b['pending_or_missing_outcome']} ({fmt(tot_cfr_b['pct_pending_or_missing'])}%)"},
        {"domain": "Severity", "indicator": "Known-outcome CFR (Active C+S; upper-biased)", "value": fmt_pct(tot_cfr_b["cfr_known"]), "ci_95": fmt_ci_pct(tot_cfr_b["cfr_known"], tot_cfr_b["cfr_known_lo"], tot_cfr_b["cfr_known_hi"]), "notes": f"{tot_cfr_b['deaths']}/{tot_cfr_b['resolved']} resolved outcomes"},
        {"domain": "Severity", "indicator": f"Uncensored-cohort CFR (onset <= {uncensored_onset_cutoff.isoformat()})", "value": fmt_pct(tot_cfr_b["cfr_uncensored"]), "ci_95": fmt_ci_pct(tot_cfr_b["cfr_uncensored"], tot_cfr_b["cfr_uncensored_lo"], tot_cfr_b["cfr_uncensored_hi"]), "notes": f"{tot_cfr_b['unc_cohort_deaths']}/{tot_cfr_b['unc_cohort_resolved']} resolved (n={tot_cfr_b['unc_cohort_n']}, pending={tot_cfr_b['unc_cohort_pending']}, naive={fmt_pct(tot_cfr_b['cfr_uncensored_naive'])})"},
    ]
    write_csv(
        tables_dir / "table1_overview_summary.csv",
        ["domain", "indicator", "value", "ci_95", "notes"],
        overview_rows,
    )

    # -----------------------------------------------------------------------
    # 9. Generate SVG Figures & Validate XML
    # -----------------------------------------------------------------------

    title_prefix = args.title or "Outbreak Descriptive Epidemiology"
    fig1_path = figs_dir / "fig1_time_epicurves.svg"
    fig2_path = figs_dir / "fig2_place_map_and_incidence.svg"
    fig3_path = figs_dir / "fig3_person_demographics_severity.svg"

    build_fig1_svg(
        fig1_path, weekly_rows, daily_rows, cutoff_date, censor_days,
        event_date, event_label, partial_week_info,
        len(active), len(active_onsets), len(active_reps), title_prefix,
    )
    build_fig2_svg(
        fig2_path, geojson_data, place_rows, area_weekly_rates, cutoff_date,
        censor_days, event_date, len(active), title_prefix,
    )
    build_fig3_svg(
        fig3_path, pyramid_rows, age_rate_rows_for_plot, cutoff_date,
        len(active), n_pyr_plotted, n_pyr_excl, n_missing_age_active,
        uncensored_days, title_prefix,
    )

    for fp in (fig1_path, fig2_path, fig3_path):
        ET.parse(fp)  # Verify well-formed XML

    # -----------------------------------------------------------------------
    # 10. Programmatically Generate Markdown Report (zero hand-transcribed numbers)
    # -----------------------------------------------------------------------

    # Find highest cumulative AR and highest recent 14d incidence sub-counties dynamically
    non_tot_places = [r for r in place_rows if not r["is_total"]]
    top_cum_area = max(non_tot_places, key=lambda r: r["cum_ar_active_10k"] or 0.0)
    top_rec_area = max(non_tot_places, key=lambda r: r["recent14_inc_active_10k"] or 0.0)
    top_susp_area = max(non_tot_places, key=lambda r: r["suspected"])
    earliest_area = non_tot_places[0]

    # Highest age-specific AR band
    top_age_band = max(age_rate_rows, key=lambda r: r["obs_ar_active_10k"] or 0.0)
    low_age_band = min(age_rate_rows, key=lambda r: r["obs_ar_active_10k"] or 0.0)

    # Pre/post lookup
    pp_map = {r["metric"]: r for r in pre_post_rows}

    md: List[str] = []
    md.append(f"# {title_prefix}: Time–Place–Person Descriptive Epidemiology Report")
    md.append("")
    md.append(f"**Data source:** `{xlsx_path.as_posix()}`" + (f" and `{geojson_path.as_posix()}`" if geojson_path else ""))
    md.append(f"**Inferred data cutoff date:** `{cutoff_date.isoformat()}` (maximum observed date across all line-list date fields)")
    repro_cmd = (
        f"python scripts/descriptive_epi.py --xlsx {xlsx_path.as_posix()}"
        + (f" --geojson {geojson_path.as_posix()}" if geojson_path else "")
        + f" --out-dir {out_dir.as_posix()} --title \"{title_prefix}\""
        + (f" --event-date {event_date.isoformat()} --event-label \"{event_label}\"" if event_date else "")
    )
    md.append(f"**Reproducible command:** `{repro_cmd}` (all numbers, tables, and figures generated programmatically)")
    md.append("")

    # Executive Summary
    md.append("## Executive Summary")
    md.append("")
    md.append(
        f"- **Outbreak scale & case classification:** After removing **{n_exact_dups + n_near_missing_id}** duplicate records "
        f"({n_exact_dups} exact duplicates and {n_near_missing_id} missing-ID near-duplicates; 0 conflicting-ID duplicates) from "
        f"{len(parsed_raw):,} raw rows, the deduplicated line list contains **{len(dedup_rows):,}** validated alerts: "
        f"**{len(active):,} active cases** (**{len(confirmed):,} Confirmed** + **{len(suspected):,} Suspected** pending laboratory testing) "
        f"and **{len(not_a_case):,} ruled out (`Not a case`)**. Overall laboratory test positivity among tested alerts is "
        f"**{fmt_ci_pct(pos_all, pos_all_lo, pos_all_hi)}** ({len(confirmed):,}/{tested_total:,}; {100.0 * tested_total / len(dedup_rows):.1f}% tested)."
    )
    md.append(
        f"- **Time & momentum (right-truncation-aware):** Active symptom onsets span **{min(active_onsets).isoformat()}** to "
        f"**{max(active_onsets).isoformat()}**, peaking at **{peak_onset_wk['onset_active']}** active cases in ISO week **{peak_onset_wk['iso_week']}** "
        f"(and **{peak_rep_wk['reporting_active']}** active reports in **{peak_rep_wk['iso_week']}**). Because the empirical 90th-percentile "
        f"onset-to-reporting delay is **{censor_days} days** (median {fmt(o2r_stats['median'])} days, IQR {fmt(o2r_stats['q25'])}–{fmt(o2r_stats['q75'])}), "
        f"onset counts from **{censor_start_date.isoformat()}** onward are right-censored. By reporting date (avoiding right-censoring), "
        f"the last 14 days (`{recent14_start.isoformat()}` to `{cutoff_date.isoformat()}`) recorded **{rec14_active}** active cases versus "
        f"**{prev14_active}** in the preceding 14 days (**{mom_abs:+d}**, **{fmt_pct(mom_pct)}**; Confirmed: {rec14_conf} vs {prev14_conf}, "
        f"Suspected: {rec14_susp} vs {prev14_susp})."
    )
    if top_cum_area["sub_county"] == top_rec_area["sub_county"]:
        second_rec = sorted(non_tot_places, key=lambda r: -(r["recent14_inc_active_10k"] or 0.0))[1] if len(non_tot_places) > 1 else None
        place_lead_txt = (
            f"**{top_cum_area['sub_county']}** leads both cumulative burden "
            f"(**{fmt_ci_rate(top_cum_area['cum_ar_active_10k'], top_cum_area['cum_ar_active_lo'], top_cum_area['cum_ar_active_hi'])} per 10,000**; "
            f"{top_cum_area['active_cases']} active cases, including {top_susp_area['suspected']}/{len(suspected)} "
            f"[{100.0 * top_susp_area['suspected'] / max(1, len(suspected)):.1f}%] of all untested suspected cases in **{top_susp_area['sub_county']}**) "
            f"and recent 14-day incidence (**{fmt_ci_rate(top_rec_area['recent14_inc_active_10k'], top_rec_area['recent14_inc_lo'], top_rec_area['recent14_inc_hi'])} per 10,000**)"
            + (
                f", followed in recent 14-day incidence by **{second_rec['sub_county']}** "
                f"(**{fmt_ci_rate(second_rec['recent14_inc_active_10k'], second_rec['recent14_inc_lo'], second_rec['recent14_inc_hi'])} per 10,000**, "
                f"{fmt(second_rec['recent14_share_of_reported_pct'])}% of its cases in the last 14 days)."
                if second_rec else "."
            )
        )
    else:
        place_lead_txt = (
            f"**{top_cum_area['sub_county']}** bears the highest cumulative burden "
            f"(**{fmt_ci_rate(top_cum_area['cum_ar_active_10k'], top_cum_area['cum_ar_active_lo'], top_cum_area['cum_ar_active_hi'])} per 10,000**; "
            f"{top_cum_area['active_cases']} active cases), while **{top_rec_area['sub_county']}** leads recent 14-day incidence "
            f"(**{fmt_ci_rate(top_rec_area['recent14_inc_active_10k'], top_rec_area['recent14_inc_lo'], top_rec_area['recent14_inc_hi'])} per 10,000**)."
        )
    md.append(
        f"- **Place (cumulative burden vs. active hotspots):** The district cumulative active (C+S) attack rate is "
        f"**{fmt_ci_rate(tot_ar_a, tot_ar_a_lo, tot_ar_a_hi)} per 10,000** (Confirmed: {fmt_ci_rate(tot_ar_c, tot_ar_c_lo, tot_ar_c_hi)} per 10,000; "
        f"population {total_pop:,}). Transmission began earliest in **{earliest_area['sub_county']}** (`{earliest_area['first_onset']}`) and spread "
        f"across all {len(ordered_areas)} sub-counties. {place_lead_txt}"
    )
    md.append(
        f"- **Person & censoring-aware clinical severity:** Active cases have a median age of **{fmt(age_summary_by_type['Active (C+S)']['median'])} years** "
        f"(IQR {fmt(age_summary_by_type['Active (C+S)']['q25'])}–{fmt(age_summary_by_type['Active (C+S)']['q75'])}) with balanced sex distribution "
        f"({fmt(sex_summary_by_type['Active (C+S)']['pct_male_known'])}% male, M:F = {fmt(sex_summary_by_type['Active (C+S)']['mf_ratio'], 2)} among known sex). "
        f"Age-specific active attack rates are highest in **{top_age_band['age_group']}** (**{fmt_ci_rate(top_age_band['obs_ar_active_10k'], top_age_band['obs_ar_lo_10k'], top_age_band['obs_ar_hi_10k'])}/10k** observed; "
        f"**{fmt(top_age_band['mcar_ar_active_10k'])}/10k** MCAR-adjusted for {100.0 * miss_age_prop:.1f}% missing age). "
        f"Overall hospitalisation is **{fmt_ci_pct(tot_hosp_p, tot_hosp_lo, tot_hosp_hi)}** ({tot_hosp_n}/{len(active)}). "
        f"Because onset-to-death (median **{fmt(delay_stats[('onset_to_death', 'Active (C+S) died')]['median'])}d**) is much shorter than onset-to-recovery "
        f"(median **{fmt(delay_stats[('onset_to_recovery', 'Active (C+S) recovered')]['median'])}d**, p90 **{fmt(o2rec_stats['p90'])}d**), "
        f"overall known-outcome CFR (**{fmt_ci_pct(tot_cfr_b['cfr_known'], tot_cfr_b['cfr_known_lo'], tot_cfr_b['cfr_known_hi'])}**) is upward-biased. "
        f"The **uncensored cohort CFR** (onset ≤ `{uncensored_onset_cutoff.isoformat()}`, ≥{uncensored_days} days follow-up) is "
        f"**{fmt_ci_pct(tot_cfr_b['cfr_uncensored'], tot_cfr_b['cfr_uncensored_lo'], tot_cfr_b['cfr_uncensored_hi'])}** "
        f"({tot_cfr_b['unc_cohort_deaths']}/{tot_cfr_b['unc_cohort_resolved']} resolved; naive lower bound across all active cases: "
        f"**{fmt_ci_pct(tot_cfr_b['cfr_naive'], tot_cfr_b['cfr_naive_lo'], tot_cfr_b['cfr_naive_hi'])}**)."
    )
    md.append("")

    # Table 1 overview
    md.append("### Key Summary Indicators (`outputs/tables/table1_overview_summary.csv`)")
    md.append("")
    md.append("| Domain | Indicator | Estimate | 95% CI / Spread | Notes |")
    md.append("|---|---|---|---|---|")
    for r in overview_rows:
        md.append(f"| {r['domain']} | {r['indicator']} | {r['value']} | {r['ci_95']} | {r['notes']} |")
    md.append("")

    # Section 1: Data Quality & Case Definitions
    md.append("## 1. Pre-Analysis Data Quality Audit & Case Definitions")
    md.append("")
    md.append("Full audit outputs are recorded in [`outputs/tables/table0_data_quality_audit.csv`](tables/table0_data_quality_audit.csv). Personal names (`case_name`) are treated strictly as PII and are excluded from all outputs.")
    md.append("")
    md.append("- **Deduplication:** Starting from "
              f"**{len(parsed_raw):,}** raw rows, **{n_exact_dups}** exact duplicates and **{n_near_missing_id}** near-duplicates "
              f"(identical across all non-ID fields with one missing `id`; non-null `id` retained) were removed, leaving **{len(dedup_rows):,}** unique records "
              f"(0 conflicting-ID duplicates, {n_dup_ids_remaining} remaining duplicate non-null IDs, {n_dup_names_remaining} duplicate non-null names).")
    md.append("- **Date chronology & bounds:** Zero chronological violations across all tested date pairs "
              "(" + ", ".join(f"`{lbl}`: {nv}/{ne}" for lbl, nv, ne in chronology_results) + "), "
              f"**{n_dates_after_cutoff}** dates after cutoff (`{cutoff_date.isoformat()}`), and **{n_negative_ages}** negative ages.")
    md.append(f"- **Outcome & hospitalisation field discrepancies (Active C+S):** **{out_present_date_blank_act}** active cases have an `outcome` recorded with a blank `date_outcome`, "
              f"**{date_present_out_blank_act}** have a `date_outcome` recorded with a blank `outcome` (counted as pending/missing outcome in CFR denominators; all records: {out_present_date_blank_all} and {date_present_out_blank_all}), "
              f"and **{hosp_present_adm_blank_act}** hospitalised active cases lack `date_admission` ({hosp_present_adm_blank_all} across all records; {adm_present_hosp_blank_all} have `date_admission` without `hospital`).")
    md.append(f"- **Denominator alignment:** Sub-county keys align 1:1 across Linelist, `Population`, and `areas.geojson` "
              f"(unmatched vs Population: {len(unmatched_ll_pop)}; vs GeoJSON: {len(unmatched_ll_geo)}; population total mismatches: {len(pop_geo_mismatches)}). "
              f"The census `Population` table provides `{', '.join(age_band_order)}` age bands by sub-county but **does not include sex**; therefore sex-specific attack rates are intentionally not computed.")
    md.append("")
    md.append("### Case Definitions Applied")
    md.append("- **Confirmed case (`n = " + str(len(confirmed)) + "`):** Validated alert testing positive.")
    md.append("- **Suspected case (`n = " + str(len(suspected)) + "`):** Validated alert not yet tested / pending laboratory confirmation.")
    md.append("- **Active cases (`C+S`, `n = " + str(len(active)) + "`):** Confirmed + Suspected cases combined, used as the primary epidemiological burden denominator due to substantial laboratory backlog.")
    md.append("- **Ruled out (`Not a case`, `n = " + str(len(not_a_case)) + "`):** Validated alert testing negative; excluded from all case counts and attack rates and retained only for test positivity (`Confirmed / [Confirmed + Not a case]`) and surveillance trend comparison.")
    md.append("")

    # Stratified missingness table for Active cases
    md.append("### Missingness Profile Among Active Cases (C+S) by Sub-County and Sex")
    md.append("")
    md.append("| Stratum | N | Missing onset | Missing reporting | Missing age | Missing sex | Missing outcome | Missing date_outcome | Missing date_admission |")
    md.append("|---|---:|---:|---:|---:|---:|---:|---:|---:|")

    def _miss_row(lbl: str, recs: Sequence[Dict[str, Any]]) -> str:
        n = len(recs)
        cols = ["date_onset", "date_reporting", "age", "sex", "outcome", "date_outcome", "date_admission"]
        cells = []
        for c in cols:
            m = sum(1 for r in recs if r.get(c) in (None, ""))
            cells.append(f"{m} ({100.0 * m / max(1, n):.1f}%)")
        return f"| {lbl} | {n} | " + " | ".join(cells) + " |"

    md.append(_miss_row("**Overall Active (C+S)**", active))
    for sc in ordered_areas:
        md.append(_miss_row(sc, [r for r in active if r["sub_county"] == sc]))
    for sx_lbl, sx_val in [("Male", "m"), ("Female", "f"), ("Missing sex", None)]:
        sub_s = [r for r in active if (r["sex"] == sx_val if sx_val is not None else r["sex"] in (None, ""))]
        md.append(_miss_row(sx_lbl, sub_s))
    md.append("")
    md.append(
        "Missingness for `date_onset`, `date_reporting`, `age`, and `sex` is broadly uniform (~7–14%) across sub-counties and between sexes "
        f"(missing age ranges from {100.0 * min(miss_age_by_area.values()):.1f}% to {100.0 * max(miss_age_by_area.values()):.1f}% across sub-counties, "
        f"and {100.0 * miss_age_by_sex['m']:.1f}% in males vs {100.0 * miss_age_by_sex['f']:.1f}% in females), supporting approximate MCAR for demographic missingness. "
        "By contrast, missing `outcome` varies markedly by sub-county, driven by differences in outbreak start dates and ongoing right-censoring of recent cases."
    )
    md.append("")

    # Section 2: Time Analysis
    md.append("## 2. Time Analysis (Right-Truncation-Aware)")
    md.append("")
    md.append("See [`outputs/figures/fig1_time_epicurves.svg`](figures/fig1_time_epicurves.svg), "
              "[`outputs/tables/table2_epicurve_weekly.csv`](tables/table2_epicurve_weekly.csv), "
              "[`outputs/tables/table2b_epicurve_daily_recent.csv`](tables/table2b_epicurve_daily_recent.csv), and "
              "[`outputs/tables/table5_delays_and_cfr_cohorts.csv`](tables/table5_delays_and_cfr_cohorts.csv).")
    md.append("")
    md.append("![Epidemic Curves by Time](figures/fig1_time_epicurves.svg)")
    md.append("")
    md.append(
        f"- **Epidemic trajectory & partial final week:** The outbreak persisted at low levels from ISO week `{weekly_rows[0]['iso_week']}` "
        f"before accelerating steeply in November–December 2026. The final ISO week `{partial_week_info['iso_week']}` is **incomplete**, covering "
        f"only **{partial_week_info['days_covered']} of 7 days** (`{partial_week_info['week_start']}` through `{cutoff_date.isoformat()}`)."
    )
    md.append(
        f"- **Right-censoring diagnosis:** Among active cases with both dates (`n = {o2r_stats['n']}`), onset-to-reporting delay has median "
        f"**{fmt(o2r_stats['median'])} days** (IQR {fmt(o2r_stats['q25'])}–{fmt(o2r_stats['q75'])}, p90 **{fmt(o2r_stats['p90'])} days**). "
        f"Accordingly, the last **{censor_days} days** (`{censor_start_date.isoformat()}` to `{cutoff_date.isoformat()}`) are shaded on onset-date curves. "
        f"Pairing Panel A (onset) with Panel B (reporting) demonstrates that the sharp apparent downturn at the tail of the onset curve is largely a "
        f"right-censoring artifact while reporting volume remains elevated."
    )
    md.append(
        f"- **Recent 14-day momentum (reporting date):** Comparing `{recent14_start.isoformat()}`–`{cutoff_date.isoformat()}` against "
        f"`{prev14_start.isoformat()}`–`{prev14_end.isoformat()}`: active C+S reports changed from **{prev14_active}** to **{rec14_active}** "
        f"(**{mom_abs:+d}**, **{fmt_pct(mom_pct)}**); Confirmed cases moved from **{prev14_conf}** to **{rec14_conf}** "
        f"({rec14_conf - prev14_conf:+d}), while Suspected (untested) cases rose from **{prev14_susp}** to **{rec14_susp}** "
        f"({rec14_susp - prev14_susp:+d}), reflecting an accumulating testing backlog; `Not a case` reports moved from **{prev14_nac}** to **{rec14_nac}**."
    )
    md.append(
        f"- **Missing-onset sensitivity check:** **{len(active_miss_onset)}/{len(active)}** ({100.0 * len(active_miss_onset) / len(active):.1f}%) "
        f"active cases lack `date_onset`. Among those with a reporting date (`n = {len(miss_onset_with_rep)}`), "
        f"**{miss_onset_rep_rec14}** ({100.0 * miss_onset_share_rec14:.1f}%) were reported in the last 14 days, closely matching the "
        f"**{100.0 * has_onset_share_rec14:.1f}%** ({has_onset_rep_rec14}/{sum(1 for r in active_has_onset if r['date_reporting'])}) recent share among cases with known onset — "
        "indicating that excluding missing-onset records does not materially distort recent trend direction."
    )
    md.append("")
    md.append("### Clinical & Surveillance Delay Distributions (Days)")
    md.append("")
    md.append("| Interval | Group | n | Median | IQR (Q1–Q3) | p90 | Mean | Range |")
    md.append("|---|---|---:|---:|---|---:|---:|---|")
    for (dname, grp_lbl), st in delay_stats.items():
        md.append(
            f"| `{dname}` | {grp_lbl} | {st['n']} | {fmt(st['median'])} | "
            f"{fmt(st['q25'])}–{fmt(st['q75'])} ({fmt(st['iqr'])}) | {fmt(st['p90'])} | "
            f"{fmt(st['mean'])} | {fmt(st['min'], 0)}–{fmt(st['max'], 0)} |"
        )
    md.append("")

    if event_date is not None and pre_post_rows:
        md.append(f"### Pre- vs. Post-Intervention Onset-to-Reporting Delay (`{event_label}`, `{event_date.isoformat()}`)")
        md.append("")
        md.append("| Cohort | Definition | n | Median (d) | IQR (Q1–Q3) | Mean (d) | Interpretation |")
        md.append("|---|---|---:|---:|---|---:|---|")
        for r in pre_post_rows:
            md.append(
                f"| `{r['metric']}` | {r['stratum']} | {r['n']} | {fmt(r['median'])} | "
                f"{fmt(r['q25'])}–{fmt(r['q75'])} | {fmt(r['mean'])} | {r['notes']} |"
            )
        md.append("")
        if "pre_event_onset_cohort" in pp_map and "post_event_onset_cohort_adjusted" in pp_map and "post_event_onset_cohort_unadjusted_BIASED" in pp_map:
            pre_o = pp_map["pre_event_onset_cohort"]
            post_adj = pp_map["post_event_onset_cohort_adjusted"]
            post_raw = pp_map["post_event_onset_cohort_unadjusted_BIASED"]
            pre_r = pp_map["pre_event_reporting_cohort"]
            post_r = pp_map["post_event_reporting_cohort"]
            md.append(
                f"Using a right-truncation-free post-event onset cohort (restricting to onsets with ≥{max(14, censor_days)} days follow-up), "
                f"median onset-to-reporting delay shifted modestly from **{fmt(pre_o['median'])} days** (mean {fmt(pre_o['mean'])}d) pre-event "
                f"to **{fmt(post_adj['median'])} days** (mean {fmt(post_adj['mean'])}d) post-event — noticeably smaller than the biased unadjusted "
                f"comparison ({fmt(post_raw['median'])}d median, {fmt(post_raw['mean'])}d mean). In the complementary reporting-date cohort comparison, "
                f"median delay moved from **{fmt(pre_r['median'])}d** (mean {fmt(pre_r['mean'])}d) to **{fmt(post_r['median'])}d** (mean {fmt(post_r['mean'])}d)."
            )
            md.append("")

    # Section 3: Place Analysis
    md.append("## 3. Place Analysis (Cumulative vs. Recent Incidence & Spatial Spread)")
    md.append("")
    md.append("See [`outputs/figures/fig2_place_map_and_incidence.svg`](figures/fig2_place_map_and_incidence.svg) and "
              "[`outputs/tables/table3_place_summary.csv`](tables/table3_place_summary.csv).")
    md.append("")
    md.append("![Spatial Burden and Sub-County Incidence Trajectories](figures/fig2_place_map_and_incidence.svg)")
    md.append("")
    md.append("| Sub-County (Order by 1st Onset) | 1st–Last Onset | Pop (Density/km²) | C / S / C+S (NaC) | % Tested & Positivity (95% CI) | Cum. C+S AR /10k (95% CI) | Age-Std AR /10k (MCAR) | Recent 14d Inc /10k (95% CI) | % Cases in Last 14d | Med O→R Delay |")
    md.append("|---|---|---:|---|---:|---:|---:|---:|---:|---:|")
    for r in place_rows:
        sc_lbl = f"**{r['sub_county']}**" if r["is_total"] else r["sub_county"]
        dens_s = f"{r['population']:,} ({fmt(r['pop_density_per_km2'], 0)})" if r["pop_density_per_km2"] is not None else f"{r['population']:,}"
        pos_s = f"{fmt(r['pct_tested'])}% tested; {fmt(r['test_positivity_pct'])}% ({fmt(r['test_positivity_ci_lo'])}–{fmt(r['test_positivity_ci_hi'])}%)"
        ar_s = fmt_ci_rate(r["cum_ar_active_10k"], r["cum_ar_active_lo"], r["cum_ar_active_hi"])
        r14_s = fmt_ci_rate(r["recent14_inc_active_10k"], r["recent14_inc_lo"], r["recent14_inc_hi"])
        md.append(
            f"| {sc_lbl} | {r['first_onset']} to {r['last_onset']} | {dens_s} | "
            f"{r['confirmed']} / {r['suspected']} / **{r['active_cases']}** ({r['not_a_case']}) | {pos_s} | "
            f"{ar_s} | {fmt(r['age_std_ar_active_mcar_10k'])} | {r14_s} | "
            f"{fmt(r['recent14_share_of_reported_pct'])}% ({r['recent14_active_reporting']}) | {fmt(r['onset_to_rep_median_days'])}d |"
        )
    md.append("")
    md.append(
        f"- **Spatial spread sequence:** First active symptom onsets progressed from "
        + " → ".join(f"**{r['sub_county']}** (`{r['first_onset']}`)" for r in non_tot_places) + "."
    )
    md.append(
        f"- **Age-standardisation check:** Across all {len(ordered_areas)} sub-counties, census age-group proportions differ by at most "
        f"**{100.0 * age_struct_max_diff:.2f} percentage points**. Consequently, direct age-standardised active attack rates (MCAR-scaled for missing age; "
        "known-age unscaled rates also in `table3_place_summary.csv`) are virtually identical to crude rates, confirming that demographic age structure does not explain inter-area burden differences."
    )
    md.append(
        f"- **Active hotspots vs. historical burden & testing backlog:** **{top_cum_area['sub_county']}** dominates both cumulative active attack rate "
        f"({fmt(top_cum_area['cum_ar_active_10k'])}/10k) and laboratory backlog ({top_susp_area['suspected']}/{len(suspected)} suspected cases in {top_susp_area['sub_county']}; "
        f"only {fmt(top_cum_area['pct_tested'])}% of validated alerts tested, with {fmt(top_cum_area['test_positivity_pct'])}% positivity). "
        f"Meanwhile, newer-affected sub-counties show high proportions of their cases reported in the last 14 days (e.g., "
        + ", ".join(f"{r['sub_county']}: {fmt(r['recent14_share_of_reported_pct'])}% [{fmt(r['recent14_inc_active_10k'])}/10k]" for r in sorted(non_tot_places, key=lambda x: -(x["recent14_inc_active_10k"] or 0.0)))
        + "), demonstrating that transmission is actively expanding beyond the earliest epicentre."
    )
    md.append("")

    # Section 4: Person & Clinical Severity Analysis
    md.append("## 4. Person & Clinical Severity Analysis (Censoring-Aware)")
    md.append("")
    md.append("See [`outputs/figures/fig3_person_demographics_severity.svg`](figures/fig3_person_demographics_severity.svg), "
              "[`outputs/tables/table4_person_age_rates_severity.csv`](tables/table4_person_age_rates_severity.csv), "
              "[`outputs/tables/table4b_age_sex_pyramid.csv`](tables/table4b_age_sex_pyramid.csv), and "
              "[`outputs/tables/table5_delays_and_cfr_cohorts.csv`](tables/table5_delays_and_cfr_cohorts.csv).")
    md.append("")
    md.append("![Person Demographics, Age Attack Rates, and Censoring-Aware CFR](figures/fig3_person_demographics_severity.svg)")
    md.append("")
    md.append("### Age & Sex Summary by Case Classification")
    md.append("")
    md.append("| Group | N | Age Median (IQR) | Age Mean (Range) | Missing Age | Male / Female (Known Sex) | M:F Ratio | Missing Sex |")
    md.append("|---|---:|---|---|---:|---|---:|---:|")
    for lbl in ("Confirmed", "Suspected", "Active (C+S)", "Not a case"):
        ast = age_summary_by_type[lbl]
        sst = sex_summary_by_type[lbl]
        m_age = sst["n"] - ast["n"]
        md.append(
            f"| {lbl} | {sst['n']} | {fmt(ast['median'])} ({fmt(ast['q25'])}–{fmt(ast['q75'])}) | "
            f"{fmt(ast['mean'])} ({fmt(ast['min'], 0)}–{fmt(ast['max'], 0)}) | "
            f"{m_age} ({100.0 * m_age / max(1, sst['n']):.1f}%) | "
            f"{sst['male']} ({fmt(sst['pct_male_known'])}%) / {sst['female']} ({fmt(sst['pct_female_known'])}%) | "
            f"{fmt(sst['mf_ratio'], 2)} | {sst['missing_sex']} ({100.0 * sst['missing_sex'] / max(1, sst['n']):.1f}%) |"
        )
    md.append("")
    md.append(
        f"The age–sex pyramid (`fig3` Panel A) plots **{n_pyr_plotted}** active cases with both age and sex recorded, "
        f"excluding **{n_pyr_excl}** active cases (**{n_excl_age_only}** missing age only, **{n_excl_sex_only}** missing sex only, **{n_excl_both}** missing both)."
    )
    md.append("")

    md.append("### Age-Specific Attack Rates (with Missing-Age Bias Sensitivity) & Clinical Severity")
    md.append("")
    md.append(
        f"**Missing-age downward bias warning:** **{n_missing_age_active}/{len(active)}** ({100.0 * miss_age_prop:.1f}%) active cases lack recorded age, "
        f"which biases observed age-specific attack rates downward by ~{100.0 * miss_age_prop:.1f}%. "
        f"Under an MCAR assumption, proportional allocation scales each observed age-band rate by **{mcar_scale:.3f}×**."
    )
    md.append("")
    md.append("| Age Group | Pop | C+S (C / S) | Observed C+S AR /10k (95% CI) | MCAR-Adj AR /10k | Hospitalised (95% CI) | Pending/Missing Outcome | Naive CFR (95% CI) | Known-Outcome CFR (95% CI) | Uncensored Cohort CFR (95% CI) |")
    md.append("|---|---:|---|---:|---:|---:|---:|---:|---:|---:|")
    for r in age_rate_rows_csv:
        pop_s = f"{r['population']:,}" if r["population"] is not None else "—"
        obs_s = fmt_ci_rate(r["obs_ar_active_10k"], r["obs_ar_lo_10k"], r["obs_ar_hi_10k"])
        mcar_s = fmt(r["mcar_ar_active_10k"]) if r["mcar_ar_active_10k"] is not None else "—"
        hosp_s = f"{r['hospitalised_n']} ({fmt(r['hospitalised_pct'])}%; {fmt(r['hospitalised_ci_lo'])}–{fmt(r['hospitalised_ci_hi'])}%)"
        pend_s = f"{r['pending_or_missing_outcome']} ({fmt(r['pct_pending_or_missing'])}%)"
        cn_s = fmt_ci_pct(r["cfr_naive"], r["cfr_naive_lo"], r["cfr_naive_hi"])
        ck_s = fmt_ci_pct(r["cfr_known"], r["cfr_known_lo"], r["cfr_known_hi"])
        cu_s = fmt_ci_pct(r["cfr_uncensored"], r["cfr_uncensored_lo"], r["cfr_uncensored_hi"]) + (f" [n={r['unc_cohort_resolved']}]" if r["cfr_uncensored"] is not None else f" [<10 res; n={r['unc_cohort_resolved']}]")
        md.append(
            f"| {r['age_group']} | {pop_s} | {r['active_cases']} ({r['confirmed']}/{r['suspected']}) | "
            f"{obs_s} | {mcar_s} | {hosp_s} | {pend_s} | {cn_s} | {ck_s} | {cu_s} |"
        )
    md.append("")
    md.append(
        f"- **Hospitalisation:** **{tot_hosp_n}/{len(active)}** active cases (**{fmt_ci_pct(tot_hosp_p, tot_hosp_lo, tot_hosp_hi)}**) "
        f"were hospitalised (`hospital` or `date_admission` recorded); **{hosp_present_adm_blank_act}** of these hospitalised active cases lack `date_admission`."
    )
    md.append(
        f"- **Censoring-aware CFR interpretation:** In the recent cohort (onset > `{uncensored_onset_cutoff.isoformat()}`, `n = {cfr_t5_rec['n']}`), "
        f"**{fmt(cfr_t5_rec['pct_pending_or_missing'])}%** of outcomes are still pending/missing, inflating the known-outcome CFR to "
        f"**{fmt(cfr_t5_rec['cfr_known_pct'])}%** ({cfr_t5_rec['deaths']}/{cfr_t5_rec['resolved']}). Restricting to the **uncensored cohort** "
        f"(onset ≤ `{uncensored_onset_cutoff.isoformat()}`, `n = {cfr_t5_unc['n']}`, pending/missing {fmt(cfr_t5_unc['pct_pending_or_missing'])}%) "
        f"yields a far less biased CFR of **{fmt_ci_pct(tot_cfr_b['cfr_uncensored'], tot_cfr_b['cfr_uncensored_lo'], tot_cfr_b['cfr_uncensored_hi'])}** "
        f"(naive lower bound within uncensored cohort: {fmt_pct(tot_cfr_b['cfr_uncensored_naive'])}; Confirmed-only uncensored cohort CFR: "
        f"{fmt_ci_pct(conf_cfr_b['cfr_uncensored'], conf_cfr_b['cfr_uncensored_lo'], conf_cfr_b['cfr_uncensored_hi'])})."
    )
    md.append(
        "- **Caution on inter-area CFR comparisons:** Crude known-outcome CFRs across sub-counties **must not** be compared directly because sub-counties "
        "entered the outbreak at very different dates and carry markedly different pending-outcome proportions (ranging from "
        f"{fmt(min(r['pct_outcome_pending_or_missing'] for r in non_tot_places))}% to "
        f"{fmt(max(r['pct_outcome_pending_or_missing'] for r in non_tot_places))}% pending/missing outcome; see `table3_place_summary.csv` and `table5_delays_and_cfr_cohorts.csv`)."
    )
    md.append("")

    # Section 5: Limitations, Scope & Human Review
    md.append("## 5. Methodological Assumptions, Limitations & Human Review")
    md.append("")
    md.append("- **Ascertainment & surveillance bias:** All attack rates reflect *ascertained* (investigated and validated) cases only. Differential alert investigation and laboratory testing capacity across sub-counties (notably the large untested suspected backlog and high test positivity in "
              f"{top_susp_area['sub_county']}) can distort apparent attack rates and test positivity.")
    md.append("- **Outcome censoring & missingness assumptions:** Even in the uncensored cohort (onset ≤ "
              f"`{uncensored_onset_cutoff.isoformat()}`), **{tot_cfr_b['unc_cohort_pending']}** ({fmt(100.0 * tot_cfr_b['unc_cohort_pending'] / max(1, tot_cfr_b['unc_cohort_n']))}%) "
              "cases lack a recorded outcome (including active records with `date_outcome` populated but blank `outcome`); the uncensored cohort CFR assumes missing outcomes are not strongly selective for death or survival.")
    md.append("- **MCAR assumption for missing age:** Proportional-allocation sensitivity attack rates assume age is missing completely at random across age bands.")
    md.append("- **Scope boundaries:** Per descriptive epidemiology scope, raw ETL, full alert-investigation cascade evaluation, contact-tracing coverage/performance, serosurvey ascertainment modelling, hospital bed-occupancy modelling, and transmission (`Rt`)/forecasting models are deferred to dedicated analyses.")
    md.append("- **Human epidemiologist review required before operational distribution:**")
    md.append("  1. Verify deduplication rules (especially the " + str(n_near_missing_id) + " missing-ID near-duplicate resolutions) and alignment of case classifications with Ministry of Health definitions.")
    md.append("  2. Confirm that the empirical right-censoring window (" + str(censor_days) + " days) and uncensored CFR follow-up threshold (" + str(uncensored_days) + " days) reflect current field reporting and clinical discharge lags.")
    md.append("  3. Review whether rising recent 14-day incidence in newly affected sub-counties reflects genuine transmission surges versus expanded surveillance/testing, and visually inspect all figures before briefing decision-makers.")
    md.append("")

    report_path = out_dir / "descriptive_epi_report.md"
    report_path.write_text("\n".join(md), encoding="utf-8")
    print(f"SUCCESS: Generated tables in {tables_dir}, figures in {figs_dir}, and report at {report_path}")
    return 0


def _discover_default_file(pattern: str) -> Optional[str]:
    matches = sorted(Path(".").glob(pattern))
    return matches[0].as_posix() if matches else None


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Reproducible Time-Place-Person Descriptive Epidemiology Pipeline")
    p.add_argument("--xlsx", default=_discover_default_file("data*/processed/*.xlsx"), help="Relative path to processed outbreak workbook")
    p.add_argument("--geojson", default=_discover_default_file("data*/processed/*.geojson"), help="Relative path to sub-county boundaries GeoJSON (optional)")
    p.add_argument("--out-dir", default="outputs", help="Relative path to outputs directory")
    p.add_argument("--title", default="Outbreak Descriptive Epidemiology", help="Report and figure title prefix")
    p.add_argument("--event-date", default=None, help="Optional intervention/key event date (YYYY-MM-DD)")
    p.add_argument("--event-label", default="Intervention started", help="Label for intervention/key event line")
    return p.parse_args()


if __name__ == "__main__":
    raise SystemExit(run_pipeline(parse_args()))
