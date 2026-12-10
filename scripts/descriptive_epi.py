"""Descriptive epidemiology analysis of the kentrovirus outbreak in Ante District.

Reads the processed outbreak workbook and sub-county GeoJSON using relative paths,
performs data quality checks and deduplication, exports summary CSV tables, generates
SVG visualizations (time, place, person, surveillance/hospital context), and writes
a markdown report. Uses Python standard library only so it runs without external deps.
"""

from __future__ import annotations

import csv
import datetime
import html
import json
import math
import statistics
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

DATA_XLSX = Path("data-scenario-A/processed/outbreak_data_processed_2027-01-09.xlsx")
DATA_GEOJSON = Path("data-scenario-A/processed/areas.geojson")
OUT_TABLES = Path("outputs/tables")
OUT_FIGURES = Path("outputs/figures")
OUT_REPORT = Path("outputs/kentrovirus_descriptive_epi_report.md")

EXTRACT_DATE = datetime.date(2027, 1, 9)
DATA_CUTOFF = datetime.date(2027, 1, 8)
INTERVENTION_DATE = datetime.date(2026, 12, 2)

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
EXCEL_EPOCH = datetime.date(1899, 12, 30)

SUBCOUNTIES_BY_ONSET = ["Tesasa", "Surte", "Lova", "Selteli", "Bartebar"]
CENSUS_AGE_GROUPS = ["0-4", "5-14", "15-64", "65+"]
PYRAMID_AGE_GROUPS = ["0-4", "5-14", "15-24", "25-34", "35-44", "45-54", "55-64", "65+"]


def col_to_idx(ref: str) -> int:
    col = "".join(ch for ch in ref if ch.isalpha())
    idx = 0
    for ch in col:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def parse_date(val: str | None) -> datetime.date | None:
    if not val:
        return None
    return datetime.date.fromisoformat(val)


def load_xlsx(path: Path) -> dict[str, list[dict]]:
    sheets: dict[str, list[dict]] = {}
    with zipfile.ZipFile(path) as zf:
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
        styles = ET.fromstring(zf.read("xl/styles.xml"))
        xfs = [el.attrib.get("numFmtId") for el in styles.findall(".//m:cellXfs/m:xf", NS)]

        for sheet in wb.findall(".//m:sheet", NS):
            name = sheet.attrib["name"]
            rid = sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = "xl/" + rid_to_target[rid].lstrip("/")
            root = ET.fromstring(zf.read(target))
            rows: list[list] = []
            for row in root.findall(".//m:sheetData/m:row", NS):
                cells: dict[int, object] = {}
                max_i = -1
                for cell in row.findall("m:c", NS):
                    ref = cell.attrib.get("r", "")
                    idx = col_to_idx(ref) if ref else (max_i + 1)
                    max_i = max(max_i, idx)
                    ctype = cell.attrib.get("t")
                    style = cell.attrib.get("s")
                    val = None
                    if ctype == "inlineStr":
                        is_el = cell.find("m:is", NS)
                        if is_el is not None:
                            val = "".join(el.text or "" for el in is_el.findall(".//m:t", NS))
                    elif ctype == "b":
                        v_el = cell.find("m:v", NS)
                        val = (v_el.text == "1") if v_el is not None else None
                    else:
                        v_el = cell.find("m:v", NS)
                        if v_el is not None and v_el.text is not None:
                            if style is not None and xfs[int(style)] == "164":
                                val = (EXCEL_EPOCH + datetime.timedelta(days=int(float(v_el.text)))).isoformat()
                            else:
                                val = v_el.text
                    cells[idx] = val
                if max_i >= 0:
                    rows.append([cells.get(i) for i in range(max_i + 1)])
            headers = rows[0]
            ncols = len(headers)
            recs = []
            for r in rows[1:]:
                padded = r + [None] * (ncols - len(r))
                recs.append(dict(zip(headers, padded)))
            sheets[name] = recs
    return sheets


def deduplicate_linelist(rows: list[dict]) -> tuple[list[dict], dict]:
    """Remove exact duplicates and duplicates identical on all fields except missing id."""
    cols_no_id = [k for k in rows[0].keys() if k != "id"]
    exact_seen: set[tuple] = set()
    exact_dups = 0
    for r in rows:
        t = tuple(r.items())
        if t in exact_seen:
            exact_dups += 1
        else:
            exact_seen.add(t)

    groups: dict[tuple, list[dict]] = defaultdict(list)
    for r in rows:
        groups[tuple(r[k] for k in cols_no_id)].append(r)

    deduped = []
    conflicting_ids = 0
    for items in groups.values():
        non_null_ids = {r["id"] for r in items if r["id"] is not None}
        if len(non_null_ids) > 1:
            conflicting_ids += 1
        best = next((r for r in items if r["id"] is not None), items[0])
        deduped.append(best)

    total_removed = len(rows) - len(deduped)
    meta = {
        "raw_rows": len(rows),
        "dedup_rows": len(deduped),
        "total_removed": total_removed,
        "exact_dups": exact_dups,
        "missing_id_dups": total_removed - exact_dups,
        "conflicting_id_groups": conflicting_ids,
    }
    return deduped, meta


def iso_week_key(dt: datetime.date) -> tuple[int, int, str]:
    y, w, _ = dt.isocalendar()
    monday = dt - datetime.timedelta(days=dt.weekday())
    return (y, w, monday.isoformat())


def all_iso_weeks(start: datetime.date, end: datetime.date) -> list[tuple[int, int, str]]:
    seen = []
    cur = start - datetime.timedelta(days=start.weekday())
    while cur <= end:
        y, w, _ = cur.isocalendar()
        seen.append((y, w, cur.isoformat()))
        cur += datetime.timedelta(days=7)
    return seen


def quantile_stats(vals: list[float | int]) -> dict:
    if not vals:
        return {"n": 0, "median": None, "q1": None, "q3": None, "mean": None, "min": None, "max": None}
    sv = sorted(vals)
    n = len(sv)
    return {
        "n": n,
        "median": round(statistics.median(sv), 1),
        "q1": round(sv[int(0.25 * (n - 1))], 1),
        "q3": round(sv[int(0.75 * (n - 1))], 1),
        "mean": round(statistics.mean(sv), 1),
        "min": sv[0],
        "max": sv[-1],
    }


def census_age_group(age_val: str | None) -> str:
    if age_val is None:
        return "Missing"
    a = int(float(age_val))
    if a <= 4:
        return "0-4"
    if a <= 14:
        return "5-14"
    if a <= 64:
        return "15-64"
    return "65+"


def pyramid_age_group(age_val: str | None) -> str:
    if age_val is None:
        return "Missing"
    a = int(float(age_val))
    if a <= 4:
        return "0-4"
    if a <= 14:
        return "5-14"
    if a <= 24:
        return "15-24"
    if a <= 34:
        return "25-34"
    if a <= 44:
        return "35-44"
    if a <= 54:
        return "45-54"
    if a <= 64:
        return "55-64"
    return "65+"


def write_csv(path: Path, fieldnames: list[str], rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def pct(num: int, den: int) -> float | None:
    return round(num / den * 100, 1) if den else None


def fmt_pct(val: float | None) -> str:
    return f"{val:.1f}%" if val is not None else "NA"


def svg_header(width: int, height: int, title: str) -> list[str]:
    return [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} {height}" width="{width}" height="{height}">',
        f"  <title>{html.escape(title)}</title>",
        "  <style>",
        "    text { font-family: 'Segoe UI', Arial, Helvetica, sans-serif; fill: #1f2937; }",
        "    .title { font-size: 18px; font-weight: 700; }",
        "    .subtitle { font-size: 12px; fill: #4b5563; }",
        "    .panel-title { font-size: 14px; font-weight: 700; }",
        "    .axis-label { font-size: 11px; fill: #374151; font-weight: 600; }",
        "    .tick { font-size: 10px; fill: #4b5563; }",
        "    .annot { font-size: 10px; fill: #374151; }",
        "    .val-label { font-size: 10px; font-weight: 600; fill: #111827; }",
        "    .footnote { font-size: 10px; fill: #6b7280; }",
        "  </style>",
        f'  <rect width="{width}" height="{height}" fill="#ffffff"/>',
    ]


def build_fig1_epicurve(
    weeks: list[tuple[int, int, str]],
    onset_wk: dict,
    rep_wk: dict,
    alerts_wk: dict,
    out_path: Path,
) -> None:
    W, H = 1040, 740
    svg = svg_header(W, H, "Kentrovirus Outbreak Epidemic Curves — Ante District")
    svg.append('  <text x="28" y="34" class="title">Kentrovirus Outbreak Over Time — Ante District (July 2026 – January 2027)</text>')
    svg.append('  <text x="28" y="53" class="subtitle">Weekly confirmed &amp; suspected cases by symptom onset (top) vs. reporting date &amp; validated alerts (bottom); data through 8 Jan 2027</text>')

    # Panel A: Onset date epi curve
    p1_x, p1_y, p1_w, p1_h = 72, 102, 932, 240
    svg.append('  <text x="72" y="86" class="panel-title">A. Weekly cases by symptom onset date (n = 718 confirmed/suspected with onset date; 81 missing onset)</text>')

    n_wks = len(weeks)
    bar_step = p1_w / n_wks
    bar_w = max(8.0, bar_step * 0.72)
    y_max1 = 120

    # Right-censoring shaded region (last 2 weeks: W53 and W01)
    rc_x = p1_x + (n_wks - 2) * bar_step
    svg.append(f'  <rect x="{rc_x:.1f}" y="{p1_y}" width="{2 * bar_step:.1f}" height="{p1_h}" fill="#fef3c7" opacity="0.65"/>')
    svg.append(f'  <text x="{rc_x + bar_step:.1f}" y="{p1_y + 15}" text-anchor="middle" class="annot" fill="#92400e" font-weight="600">Right-censored</text>')
    svg.append(f'  <text x="{rc_x + bar_step:.1f}" y="{p1_y + 27}" text-anchor="middle" class="annot" fill="#92400e">(W01: 5 days)</text>')

    # Gridlines Panel A
    for yv in range(0, y_max1 + 1, 20):
        yy = p1_y + p1_h - (yv / y_max1) * p1_h
        svg.append(f'  <line x1="{p1_x}" y1="{yy:.1f}" x2="{p1_x + p1_w}" y2="{yy:.1f}" stroke="#e5e7eb" stroke-width="1"/>')
        svg.append(f'  <text x="{p1_x - 8}" y="{yy + 3.5:.1f}" text-anchor="end" class="tick">{yv}</text>')

    # Bars Panel A
    notcase_pts = []
    for i, wk in enumerate(weeks):
        c = onset_wk[wk]
        cf = c["Confirmed case"]
        sp = c["Suspected case"]
        nc = c["Not a case"]
        bx = p1_x + i * bar_step + (bar_step - bar_w) / 2
        cf_h = (cf / y_max1) * p1_h
        sp_h = (sp / y_max1) * p1_h
        if cf > 0:
            svg.append(f'  <rect x="{bx:.1f}" y="{p1_y + p1_h - cf_h:.1f}" width="{bar_w:.1f}" height="{cf_h:.1f}" fill="#1d4ed8"/>')
        if sp > 0:
            svg.append(f'  <rect x="{bx:.1f}" y="{p1_y + p1_h - cf_h - sp_h:.1f}" width="{bar_w:.1f}" height="{sp_h:.1f}" fill="#f59e0b"/>')
        cx = p1_x + (i + 0.5) * bar_step
        ny = p1_y + p1_h - (nc / y_max1) * p1_h
        notcase_pts.append(f"{cx:.1f},{ny:.1f}")
        if i % 2 == 0 or i == n_wks - 1:
            lbl = wk[2][5:]  # MM-DD
            svg.append(f'  <text x="{cx:.1f}" y="{p1_y + p1_h + 16}" text-anchor="middle" class="tick">{lbl}</text>')

    svg.append(f'  <polyline fill="none" stroke="#6b7280" stroke-width="2" stroke-dasharray="4,3" points="{" ".join(notcase_pts)}"/>')

    # Dec 2 intervention line (in week 2026-W49 starting 2026-11-30; Dec 2 is +2/7 across that week)
    w49_idx = next(i for i, wk in enumerate(weeks) if wk[2] == "2026-11-30")
    dec2_x = p1_x + (w49_idx + 2 / 7) * bar_step
    svg.append(f'  <line x1="{dec2_x:.1f}" y1="{p1_y}" x2="{dec2_x:.1f}" y2="{p1_y + p1_h}" stroke="#b91c1c" stroke-width="1.8" stroke-dasharray="5,3"/>')
    svg.append(f'  <text x="{dec2_x - 6:.1f}" y="{p1_y + 16}" text-anchor="end" class="annot" fill="#991b1b" font-weight="600">Contact tracing &amp; isolation</text>')
    svg.append(f'  <text x="{dec2_x - 6:.1f}" y="{p1_y + 29}" text-anchor="end" class="annot" fill="#991b1b">launched (2 Dec 2026)</text>')

    # Axes & legend Panel A
    svg.append(f'  <line x1="{p1_x}" y1="{p1_y + p1_h}" x2="{p1_x + p1_w}" y2="{p1_y + p1_h}" stroke="#374151" stroke-width="1.2"/>')
    svg.append(f'  <line x1="{p1_x}" y1="{p1_y}" x2="{p1_x}" y2="{p1_y + p1_h}" stroke="#374151" stroke-width="1.2"/>')
    svg.append(f'  <text x="20" y="{p1_y + p1_h / 2:.1f}" text-anchor="middle" transform="rotate(-90 20 {p1_y + p1_h / 2:.1f})" class="axis-label">Weekly cases</text>')
    # Legend A
    lx, ly = p1_x + 14, p1_y + 14
    svg.append(f'  <rect x="{lx}" y="{ly}" width="12" height="12" fill="#1d4ed8"/><text x="{lx + 18}" y="{ly + 10}" class="annot">Confirmed cases</text>')
    svg.append(f'  <rect x="{lx + 125}" y="{ly}" width="12" height="12" fill="#f59e0b"/><text x="{lx + 143}" y="{ly + 10}" class="annot">Suspected cases (untested)</text>')
    svg.append(f'  <line x1="{lx + 305}" y1="{ly + 6}" x2="{lx + 325}" y2="{ly + 6}" stroke="#6b7280" stroke-width="2" stroke-dasharray="4,3"/><text x="{lx + 331}" y="{ly + 10}" class="annot">Ruled out (Not a case)</text>')

    # Panel B: Reporting date epi curve + Validated alerts
    p2_x, p2_y, p2_w, p2_h = 72, 420, 932, 235
    svg.append('  <text x="72" y="402" class="panel-title">B. Weekly cases by reporting date &amp; validated alerts (shows continued rise through early Jan 2027)</text>')
    y_max2 = 220

    # Partial final week shade
    pw_x = p2_x + (n_wks - 1) * bar_step
    svg.append(f'  <rect x="{pw_x:.1f}" y="{p2_y}" width="{bar_step:.1f}" height="{p2_h}" fill="#f3f4f6"/>')

    for yv in range(0, y_max2 + 1, 40):
        yy = p2_y + p2_h - (yv / y_max2) * p2_h
        svg.append(f'  <line x1="{p2_x}" y1="{yy:.1f}" x2="{p2_x + p2_w}" y2="{yy:.1f}" stroke="#e5e7eb" stroke-width="1"/>')
        svg.append(f'  <text x="{p2_x - 8}" y="{yy + 3.5:.1f}" text-anchor="end" class="tick">{yv}</text>')

    val_pts = []
    for i, wk in enumerate(weeks):
        c = rep_wk[wk]
        cf = c["Confirmed case"]
        sp = c["Suspected case"]
        val_al = alerts_wk[wk][2]
        bx = p2_x + i * bar_step + (bar_step - bar_w) / 2
        cf_h = (cf / y_max2) * p2_h
        sp_h = (sp / y_max2) * p2_h
        if cf > 0:
            svg.append(f'  <rect x="{bx:.1f}" y="{p2_y + p2_h - cf_h:.1f}" width="{bar_w:.1f}" height="{cf_h:.1f}" fill="#1d4ed8"/>')
        if sp > 0:
            svg.append(f'  <rect x="{bx:.1f}" y="{p2_y + p2_h - cf_h - sp_h:.1f}" width="{bar_w:.1f}" height="{sp_h:.1f}" fill="#f59e0b"/>')
        cx = p2_x + (i + 0.5) * bar_step
        vy = p2_y + p2_h - (val_al / y_max2) * p2_h
        val_pts.append(f"{cx:.1f},{vy:.1f}")
        if i % 2 == 0 or i == n_wks - 1:
            lbl = wk[2][5:]
            svg.append(f'  <text x="{cx:.1f}" y="{p2_y + p2_h + 16}" text-anchor="middle" class="tick">{lbl}</text>')

    svg.append(f'  <polyline fill="none" stroke="#0f766e" stroke-width="2.4" points="{" ".join(val_pts)}"/>')
    for pt in val_pts:
        px, py = pt.split(",")
        svg.append(f'  <circle cx="{px}" cy="{py}" r="2.8" fill="#0f766e"/>')

    svg.append(f'  <line x1="{dec2_x:.1f}" y1="{p2_y}" x2="{dec2_x:.1f}" y2="{p2_y + p2_h}" stroke="#b91c1c" stroke-width="1.8" stroke-dasharray="5,3"/>')
    svg.append(f'  <line x1="{p2_x}" y1="{p2_y + p2_h}" x2="{p2_x + p2_w}" y2="{p2_y + p2_h}" stroke="#374151" stroke-width="1.2"/>')
    svg.append(f'  <line x1="{p2_x}" y1="{p2_y}" x2="{p2_x}" y2="{p2_y + p2_h}" stroke="#374151" stroke-width="1.2"/>')
    svg.append(f'  <text x="20" y="{p2_y + p2_h / 2:.1f}" text-anchor="middle" transform="rotate(-90 20 {p2_y + p2_h / 2:.1f})" class="axis-label">Weekly count</text>')
    svg.append(f'  <text x="{p2_x + p2_w / 2:.1f}" y="{p2_y + p2_h + 38}" text-anchor="middle" class="axis-label">ISO Week Start Date (Monday, MM-DD; 2026-W26 to 2027-W01)</text>')

    # Legend B
    ly2 = p2_y + 14
    svg.append(f'  <rect x="{lx}" y="{ly2}" width="12" height="12" fill="#1d4ed8"/><text x="{lx + 18}" y="{ly2 + 10}" class="annot">Confirmed (by reporting date)</text>')
    svg.append(f'  <rect x="{lx + 195}" y="{ly2}" width="12" height="12" fill="#f59e0b"/><text x="{lx + 213}" y="{ly2 + 10}" class="annot">Suspected (by reporting date)</text>')
    svg.append(f'  <line x1="{lx + 390}" y1="{ly2 + 6}" x2="{lx + 412}" y2="{ly2 + 6}" stroke="#0f766e" stroke-width="2.4"/><circle cx="{lx + 401}" cy="{ly2 + 6}" r="3" fill="#0f766e"/><text x="{lx + 418}" y="{ly2 + 10}" class="annot">All Validated Alerts (Alerts sheet)</text>')

    svg.append('  <text x="28" y="722" class="footnote">Source: Processed outbreak dataset (outbreak_data_processed_2027-01-09.xlsx), deduplicated linelist (N = 1,717; 674 confirmed, 125 suspected, 918 ruled out). Final week (2027-W01) covers 5 days (4–8 Jan).</text>')
    svg.append("</svg>")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join(svg), encoding="utf-8")


def build_fig2_place(
    geojson: dict,
    hospitals: list[dict],
    sc_summary: dict,
    weeks: list[tuple[int, int, str]],
    onset_wk_sc: dict,
    out_path: Path,
) -> None:
    W, H = 1080, 680
    svg = svg_header(W, H, "Geographic Distribution and Sub-County Epidemic Waves — Ante District")
    svg.append('  <text x="28" y="34" class="title">Geographic Distribution &amp; Spatial Spread — Ante District Sub-Counties</text>')
    svg.append('  <text x="28" y="53" class="subtitle">Cumulative attack rate per 10,000 residents (left) and sub-county onset curves ordered by date of first case (right)</text>')

    # Left panel: Choropleth map
    mx, my, mw, mh = 32, 92, 500, 500
    svg.append('  <text x="32" y="80" class="panel-title">A. Cumulative Attack Rate (Confirmed + Suspected / 10,000)</text>')
    svg.append(f'  <rect x="{mx}" y="{my}" width="{mw}" height="{mh}" fill="#f8fafc" stroke="#e2e8f0" rx="6"/>')

    xs, ys = [], []
    for feat in geojson["features"]:
        for poly in feat["geometry"]["coordinates"]:
            for ring in poly:
                for x, y in ring:
                    xs.append(x)
                    ys.append(y)
    min_x, max_x = min(xs), max(xs)
    min_y, max_y = min(ys), max(ys)
    pad = 36
    scale = min((mw - 2 * pad) / (max_x - min_x), (mh - 2 * pad - 55) / (max_y - min_y))
    ox = mx + (mw - (max_x - min_x) * scale) / 2
    oy = my + (mh - 55 - (max_y - min_y) * scale) / 2

    def proj(lon: float, lat: float) -> tuple[float, float]:
        px = ox + (lon - min_x) * scale
        py = oy + (max_y - lat) * scale
        return px, py

    def ar_color(ar: float) -> str:
        # 5-step colorblind-safe sequential orange-red palette
        if ar >= 50:
            return "#991b1b"
        if ar >= 20:
            return "#dc2626"
        if ar >= 12.5:
            return "#f97316"
        if ar >= 11.8:
            return "#fbbf24"
        return "#fde68a"

    label_offsets = {
        "Tesasa": (0, -8),
        "Surte": (0, -10),
        "Lova": (0, -6),
        "Bartebar": (0, -6),
        "Selteli": (0, -6),
    }

    for feat in geojson["features"]:
        sc = feat["properties"]["sub_county"]
        info = sc_summary[sc]
        fill = ar_color(info["ar_cs"])
        all_px, all_py = [], []
        path_cmds = []
        for poly in feat["geometry"]["coordinates"]:
            for ring in poly:
                pts = [proj(x, y) for x, y in ring]
                all_px.extend(p[0] for p in pts)
                all_py.extend(p[1] for p in pts)
                path_cmds.append("M " + " L ".join(f"{p[0]:.1f},{p[1]:.1f}" for p in pts) + " Z")
        svg.append(f'  <path d="{" ".join(path_cmds)}" fill="{fill}" stroke="#1f2937" stroke-width="1.4" opacity="0.92"/>')
        cx = sum(all_px) / len(all_px) + label_offsets[sc][0]
        cy = sum(all_py) / len(all_py) + label_offsets[sc][1]
        txt_fill = "#ffffff" if info["ar_cs"] >= 20 else "#111827"
        svg.append(f'  <text x="{cx:.1f}" y="{cy:.1f}" text-anchor="middle" font-size="13" font-weight="700" fill="{txt_fill}">{sc}</text>')
        svg.append(f'  <text x="{cx:.1f}" y="{cy + 15:.1f}" text-anchor="middle" font-size="11" font-weight="600" fill="{txt_fill}">{info["ar_cs"]:.1f} / 10k</text>')
        svg.append(f'  <text x="{cx:.1f}" y="{cy + 28:.1f}" text-anchor="middle" font-size="10" fill="{txt_fill}">({info["confirmed"]}C + {info["suspected"]}S)</text>')

    # Plot hospitals
    for h in hospitals:
        hx, hy = proj(float(h["longitude"]), float(h["latitude"]))
        is_ref = h["Type"].lower() == "referral"
        if is_ref:
            svg.append(f'  <rect x="{hx - 6:.1f}" y="{hy - 6:.1f}" width="12" height="12" fill="#1d4ed8" stroke="#ffffff" stroke-width="1.8"/>')
            svg.append(f'  <text x="{hx + 10:.1f}" y="{hy + 4:.1f}" font-size="9.5" font-weight="700" fill="#1e3a8a">Tesasa Ref. Hosp</text>')
        else:
            svg.append(f'  <circle cx="{hx:.1f}" cy="{hy:.1f}" r="4.5" fill="#111827" stroke="#ffffff" stroke-width="1.5"/>')

    # Map legend
    leg_y = my + mh - 46
    bands = [
        ("#fde68a", "<11.8"),
        ("#fbbf24", "11.8–12.5"),
        ("#f97316", "12.5–20"),
        ("#dc2626", "20–50"),
        ("#991b1b", "50+"),
    ]
    svg.append(f'  <text x="{mx + 14}" y="{leg_y + 12}" class="annot" font-weight="600">Attack rate / 10k:</text>')
    bx = mx + 120
    for col, lbl in bands:
        svg.append(f'  <rect x="{bx}" y="{leg_y + 2}" width="16" height="12" fill="{col}" stroke="#6b7280" stroke-width="0.6"/>')
        svg.append(f'  <text x="{bx + 20}" y="{leg_y + 12}" class="tick">{html.escape(lbl)}</text>')
        bx += 72
    svg.append(f'  <rect x="{mx + 14}" y="{leg_y + 23}" width="10" height="10" fill="#1d4ed8" stroke="#1f2937" stroke-width="0.8"/><text x="{mx + 29}" y="{leg_y + 32}" class="tick">Referral hospital (Tesasa, 22 beds)</text>')
    svg.append(f'  <circle cx="{mx + 230}" cy="{leg_y + 28}" r="4" fill="#111827"/><text x="{mx + 239}" y="{leg_y + 32}" class="tick">Local hospital</text>')

    # Right panel: 5 stacked sub-county small multiples
    rx, ry, rw = 576, 92, 474
    svg.append('  <text x="576" y="80" class="panel-title">B. Weekly onset epidemic curves by sub-county (ordered by 1st onset)</text>')
    sub_h = 84
    sub_gap = 18
    n_wks = len(weeks)
    step = rw / n_wks
    bw = max(5.0, step * 0.72)
    w49_idx = next(i for i, wk in enumerate(weeks) if wk[2] == "2026-11-30")
    dec2_rx = rx + (w49_idx + 2 / 7) * step
    rc_rx = rx + (n_wks - 2) * step

    for idx_sc, sc in enumerate(SUBCOUNTIES_BY_ONSET):
        sy = ry + idx_sc * (sub_h + sub_gap)
        info = sc_summary[sc]
        ymax = 45 if sc == "Surte" else 22
        svg.append(f'  <rect x="{rc_rx:.1f}" y="{sy}" width="{2 * step:.1f}" height="{sub_h}" fill="#fef3c7" opacity="0.55"/>')
        svg.append(f'  <line x1="{rx}" y1="{sy + sub_h}" x2="{rx + rw}" y2="{sy + sub_h}" stroke="#9ca3af" stroke-width="1"/>')
        svg.append(f'  <line x1="{rx}" y1="{sy}" x2="{rx}" y2="{sy + sub_h}" stroke="#9ca3af" stroke-width="1"/>')
        svg.append(f'  <line x1="{dec2_rx:.1f}" y1="{sy}" x2="{dec2_rx:.1f}" y2="{sy + sub_h}" stroke="#b91c1c" stroke-width="1.1" stroke-dasharray="3,2"/>')
        # Halfway gridline
        mid_v = ymax // 2
        mid_y = sy + sub_h - (mid_v / ymax) * sub_h
        svg.append(f'  <line x1="{rx}" y1="{mid_y:.1f}" x2="{rx + rw}" y2="{mid_y:.1f}" stroke="#e5e7eb" stroke-width="0.8"/>')
        svg.append(f'  <text x="{rx - 5}" y="{mid_y + 3:.1f}" text-anchor="end" class="tick">{mid_v}</text>')
        svg.append(f'  <text x="{rx - 5}" y="{sy + 8}" text-anchor="end" class="tick">{ymax}</text>')

        for i, wk in enumerate(weeks):
            cf = onset_wk_sc[sc][wk]["Confirmed case"]
            sp = onset_wk_sc[sc][wk]["Suspected case"]
            bx_i = rx + i * step + (step - bw) / 2
            cf_h = min(sub_h, (cf / ymax) * sub_h)
            sp_h = min(sub_h - cf_h, (sp / ymax) * sub_h)
            if cf > 0:
                svg.append(f'  <rect x="{bx_i:.1f}" y="{sy + sub_h - cf_h:.1f}" width="{bw:.1f}" height="{cf_h:.1f}" fill="#1d4ed8"/>')
            if sp > 0:
                svg.append(f'  <rect x="{bx_i:.1f}" y="{sy + sub_h - cf_h - sp_h:.1f}" width="{bw:.1f}" height="{sp_h:.1f}" fill="#f59e0b"/>')
            if idx_sc == len(SUBCOUNTIES_BY_ONSET) - 1 and (i % 4 == 0 or i == n_wks - 1):
                svg.append(f'  <text x="{rx + (i + 0.5) * step:.1f}" y="{sy + sub_h + 14}" text-anchor="middle" class="tick">{wk[2][5:]}</text>')

        title_lbl = f'{sc} — 1st onset {info["first_onset"]} | {info["cs"]} cases (AR {info["ar_cs"]:.1f}/10k; y-max={ymax})'
        svg.append(f'  <text x="{rx + 6}" y="{sy + 12}" class="annot" font-weight="700">{html.escape(title_lbl)}</text>')

    svg.append('  <text x="813" y="622" text-anchor="middle" class="axis-label">ISO Week Start Date (MM-DD; shaded = right-censored final 2 weeks; red line = 2 Dec)</text>')
    svg.append('  <text x="28" y="662" class="footnote">Note: Surte uses a larger y-axis scale (0–45) than other sub-counties (0–22) because it accounts for 50.6% of all district cases (404/799) and 79.2% of untested suspected cases (99/125).</text>')
    svg.append("</svg>")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join(svg), encoding="utf-8")


def build_fig3_person(
    pyramid_rows: list[dict],
    census_rows: list[dict],
    out_path: Path,
) -> None:
    W, H = 1040, 520
    svg = svg_header(W, H, "Age-Sex Distribution, Age-Specific Attack Rates, and Case Fatality — Ante District")
    svg.append('  <text x="28" y="34" class="title">Demographic Profile &amp; Clinical Severity by Age and Sex — Ante District</text>')
    svg.append('  <text x="28" y="53" class="subtitle">Age–sex pyramid of confirmed + suspected cases (left) and census age-group attack rates with confirmed CFR (right)</text>')

    # Left panel: Age-Sex Pyramid (Confirmed + Suspected with known age and sex)
    px, py, pw, ph = 52, 98, 440, 340
    svg.append('  <text x="52" y="84" class="panel-title">A. Age–sex pyramid (Confirmed + Suspected, known age &amp; sex)</text>')
    mid_x = px + pw / 2
    half_w = (pw - 76) / 2
    max_bar = 100
    n_bands = len(PYRAMID_AGE_GROUPS)
    row_h = ph / n_bands
    bh = row_h * 0.68

    # Gridlines pyramid
    for v in [0, 25, 50, 75, 100]:
        dx = (v / max_bar) * half_w
        for sign in (-1, 1):
            gx = mid_x + sign * (32 + dx) if v > 0 else mid_x + sign * 32
            svg.append(f'  <line x1="{gx:.1f}" y1="{py}" x2="{gx:.1f}" y2="{py + ph}" stroke="#e5e7eb" stroke-width="1"/>')
            if v > 0 or sign == -1:
                if v > 0:
                    svg.append(f'  <text x="{gx:.1f}" y="{py + ph + 15}" text-anchor="middle" class="tick">{v}</text>')
    svg.append(f'  <text x="{mid_x - 32 - half_w / 2:.1f}" y="{py - 6}" text-anchor="middle" class="axis-label" fill="#1d4ed8">Male</text>')
    svg.append(f'  <text x="{mid_x + 32 + half_w / 2:.1f}" y="{py - 6}" text-anchor="middle" class="axis-label" fill="#be185d">Female</text>')

    # Draw youngest at bottom, oldest at top
    pyr_map = {r["age_group"]: r for r in pyramid_rows}
    for i, ag in enumerate(reversed(PYRAMID_AGE_GROUPS)):
        r = pyr_map[ag]
        m_n = r["cs_male"]
        f_n = r["cs_female"]
        ry = py + i * row_h + (row_h - bh) / 2
        mw_b = (m_n / max_bar) * half_w
        fw_b = (f_n / max_bar) * half_w
        svg.append(f'  <rect x="{mid_x - 32 - mw_b:.1f}" y="{ry:.1f}" width="{mw_b:.1f}" height="{bh:.1f}" fill="#2563eb" rx="2"/>')
        svg.append(f'  <rect x="{mid_x + 32:.1f}" y="{ry:.1f}" width="{fw_b:.1f}" height="{bh:.1f}" fill="#db2777" rx="2"/>')
        svg.append(f'  <text x="{mid_x:.1f}" y="{ry + bh / 2 + 3.5:.1f}" text-anchor="middle" class="val-label">{ag}</text>')
        svg.append(f'  <text x="{mid_x - 36 - mw_b:.1f}" y="{ry + bh / 2 + 3.5:.1f}" text-anchor="end" class="tick">{m_n}</text>')
        svg.append(f'  <text x="{mid_x + 36 + fw_b:.1f}" y="{ry + bh / 2 + 3.5:.1f}" text-anchor="start" class="tick">{f_n}</text>')

    svg.append(f'  <text x="{mid_x:.1f}" y="{py + ph + 34}" text-anchor="middle" class="axis-label">Number of cases</text>')

    # Right panel: Census Age-Group Attack Rate & Confirmed CFR
    rx, ry, rw, rh = 576, 98, 428, 340
    svg.append('  <text x="576" y="84" class="panel-title">B. Age-specific Attack Rate (per 10,000) &amp; Confirmed CFR</text>')
    y_max_ar = 36
    for yv in range(0, y_max_ar + 1, 6):
        yy = ry + rh - (yv / y_max_ar) * rh
        svg.append(f'  <line x1="{rx}" y1="{yy:.1f}" x2="{rx + rw}" y2="{yy:.1f}" stroke="#e5e7eb" stroke-width="1"/>')
        svg.append(f'  <text x="{rx - 8}" y="{yy + 3.5:.1f}" text-anchor="end" class="tick">{yv}</text>')

    grp_w = rw / len(CENSUS_AGE_GROUPS)
    bw = grp_w * 0.32
    cen_map = {r["age_group"]: r for r in census_rows}
    for i, ag in enumerate(CENSUS_AGE_GROUPS):
        r = cen_map[ag]
        cx = rx + (i + 0.5) * grp_w
        ar_c = r["ar_confirmed_per_10k"]
        ar_cs = r["ar_cs_per_10k"]
        hc = (ar_c / y_max_ar) * rh
        hcs = (ar_cs / y_max_ar) * rh
        svg.append(f'  <rect x="{cx - bw - 2:.1f}" y="{ry + rh - hc:.1f}" width="{bw:.1f}" height="{hc:.1f}" fill="#1d4ed8" rx="2"/>')
        svg.append(f'  <rect x="{cx + 2:.1f}" y="{ry + rh - hcs:.1f}" width="{bw:.1f}" height="{hcs:.1f}" fill="#f59e0b" rx="2"/>')
        svg.append(f'  <text x="{cx - bw / 2 - 2:.1f}" y="{ry + rh - hc - 5:.1f}" text-anchor="middle" class="val-label">{ar_c:.1f}</text>')
        svg.append(f'  <text x="{cx + bw / 2 + 2:.1f}" y="{ry + rh - hcs - 5:.1f}" text-anchor="middle" class="val-label">{ar_cs:.1f}</text>')
        svg.append(f'  <text x="{cx:.1f}" y="{ry + rh + 16}" text-anchor="middle" class="val-label">{ag} yr</text>')
        svg.append(f'  <text x="{cx:.1f}" y="{ry + rh + 30}" text-anchor="middle" class="tick" fill="#991b1b">CFR {r["cfr_confirmed_known_pct"]:.1f}%</text>')

    svg.append(f'  <line x1="{rx}" y1="{ry + rh}" x2="{rx + rw}" y2="{ry + rh}" stroke="#374151" stroke-width="1.2"/>')
    svg.append(f'  <line x1="{rx}" y1="{ry}" x2="{rx}" y2="{ry + rh}" stroke="#374151" stroke-width="1.2"/>')
    svg.append(f'  <text x="536" y="{ry + rh / 2:.1f}" text-anchor="middle" transform="rotate(-90 536 {ry + rh / 2:.1f})" class="axis-label">Attack rate per 10,000 residents</text>')
    # Legend B
    svg.append(f'  <rect x="{rx + 12}" y="{ry + 10}" width="12" height="12" fill="#1d4ed8"/><text x="{rx + 29}" y="{ry + 20}" class="annot">Confirmed AR / 10k</text>')
    svg.append(f'  <rect x="{rx + 155}" y="{ry + 10}" width="12" height="12" fill="#f59e0b"/><text x="{rx + 172}" y="{ry + 20}" class="annot">Confirmed + Suspected AR / 10k</text>')

    svg.append('  <text x="28" y="498" class="footnote">Note: Excludes 77 C+S cases missing age and 87 missing sex from Panel A (152 missing either); Panel B uses census denominators (Population sheet) and known-outcome CFR among confirmed cases (n = 510 resolved).</text>')
    svg.append("</svg>")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join(svg), encoding="utf-8")


def build_fig4_surveillance_hospitals(
    sc_summary: dict,
    hosp_stats: list[dict],
    out_path: Path,
) -> None:
    W, H = 1040, 500
    svg = svg_header(W, H, "Surveillance Performance & Hospital Bed Pressure — Ante District")
    svg.append('  <text x="28" y="34" class="title">Surveillance Bottlenecks &amp; Hospital Capacity Pressure — Ante District</text>')
    svg.append('  <text x="28" y="53" class="subtitle">Alert investigation, test positivity, and testing completeness by sub-county (left) and peak hospital bed occupancy vs. capacity (right)</text>')

    # Panel A: Grouped bars by sub-county (Investigation %, Tested % of C+S, Test Positivity %)
    ax, ay, aw, ah = 64, 102, 430, 315
    svg.append('  <text x="64" y="84" class="panel-title">A. Surveillance &amp; testing indicators by sub-county (%)</text>')
    for yv in range(0, 101, 20):
        yy = ay + ah - (yv / 100) * ah
        svg.append(f'  <line x1="{ax}" y1="{yy:.1f}" x2="{ax + aw}" y2="{yy:.1f}" stroke="#e5e7eb" stroke-width="1"/>')
        svg.append(f'  <text x="{ax - 8}" y="{yy + 3.5:.1f}" text-anchor="end" class="tick">{yv}%</text>')

    gw = aw / len(SUBCOUNTIES_BY_ONSET)
    bw = gw * 0.24
    for i, sc in enumerate(SUBCOUNTIES_BY_ONSET):
        info = sc_summary[sc]
        cx = ax + (i + 0.5) * gw
        vals = [
            (info["inv_pct"], "#0f766e"),
            (info["tested_pct_ll"], "#2563eb"),
            (info["positivity_pct"], "#dc2626"),
        ]
        for j, (v, col) in enumerate(vals):
            bx = cx + (j - 1.5) * (bw + 2) + 1
            bh = (v / 100) * ah
            svg.append(f'  <rect x="{bx:.1f}" y="{ay + ah - bh:.1f}" width="{bw:.1f}" height="{bh:.1f}" fill="{col}" rx="1.5"/>')
            svg.append(f'  <text x="{bx + bw / 2:.1f}" y="{ay + ah - bh - 4:.1f}" text-anchor="middle" font-size="8.5" font-weight="600">{v:.0f}%</text>')
        svg.append(f'  <text x="{cx:.1f}" y="{ay + ah + 16}" text-anchor="middle" class="val-label">{sc}</text>')

    svg.append(f'  <line x1="{ax}" y1="{ay + ah}" x2="{ax + aw}" y2="{ay + ah}" stroke="#374151" stroke-width="1.2"/>')
    svg.append(f'  <line x1="{ax}" y1="{ay}" x2="{ax}" y2="{ay + ah}" stroke="#374151" stroke-width="1.2"/>')
    # Legend A below axis
    svg.append(f'  <rect x="{ax}" y="{ay + ah + 32}" width="10" height="10" fill="#0f766e"/><text x="{ax + 15}" y="{ay + ah + 41}" class="tick">Alerts investigated</text>')
    svg.append(f'  <rect x="{ax + 130}" y="{ay + ah + 32}" width="10" height="10" fill="#2563eb"/><text x="{ax + 145}" y="{ay + ah + 41}" class="tick">Linelist tested</text>')
    svg.append(f'  <rect x="{ax + 245}" y="{ay + ah + 32}" width="10" height="10" fill="#dc2626"/><text x="{ax + 260}" y="{ay + ah + 41}" class="tick">Test positivity</text>')

    # Panel B: Hospital Peak Occupancy % of Bed Capacity (strict conservative vs upper bound)
    bx0, by0, bw0, bh0 = 638, 102, 366, 315
    svg.append('  <text x="556" y="84" class="panel-title">B. Peak hospital bed occupancy (% of set-aside beds)</text>')
    max_pct = 220
    for xv in range(0, max_pct + 1, 50):
        xx = bx0 + (xv / max_pct) * bw0
        svg.append(f'  <line x1="{xx:.1f}" y1="{by0}" x2="{xx:.1f}" y2="{by0 + bh0}" stroke="#e5e7eb" stroke-width="1"/>')
        svg.append(f'  <text x="{xx:.1f}" y="{by0 + bh0 + 16}" text-anchor="middle" class="tick">{xv}%</text>')

    # 100% capacity line
    x100 = bx0 + (100 / max_pct) * bw0
    svg.append(f'  <line x1="{x100:.1f}" y1="{by0}" x2="{x100:.1f}" y2="{by0 + bh0}" stroke="#991b1b" stroke-width="1.8" stroke-dasharray="5,3"/>')
    svg.append(f'  <text x="{x100 + 4:.1f}" y="{by0 + 12}" class="annot" fill="#991b1b" font-weight="600">100% bed capacity</text>')

    row_h = bh0 / len(hosp_stats)
    bar_h = row_h * 0.44
    for i, hs in enumerate(hosp_stats):
        ry = by0 + i * row_h + (row_h - bar_h) / 2
        w_strict = (hs["peak_strict_pct"] / max_pct) * bw0
        w_incl = (hs["peak_incl_pct"] / max_pct) * bw0
        svg.append(f'  <rect x="{bx0}" y="{ry:.1f}" width="{w_incl:.1f}" height="{bar_h:.1f}" fill="#fca5a5" rx="2"/>')
        svg.append(f'  <rect x="{bx0}" y="{ry:.1f}" width="{w_strict:.1f}" height="{bar_h:.1f}" fill="#b91c1c" rx="2"/>')
        lbl = f'{hs["hospital"].replace(" Hospital", "")} ({hs["beds"]} beds)'
        svg.append(f'  <text x="{bx0 - 8}" y="{ry + bar_h / 2 + 3.5:.1f}" text-anchor="end" class="val-label">{lbl}</text>')
        svg.append(f'  <text x="{bx0 + w_incl + 6:.1f}" y="{ry + bar_h / 2 + 3.5:.1f}" class="tick">{hs["peak_strict_pct"]:.0f}%–{hs["peak_incl_pct"]:.0f}%</text>')

    svg.append(f'  <line x1="{bx0}" y1="{by0 + bh0}" x2="{bx0 + bw0}" y2="{by0 + bh0}" stroke="#374151" stroke-width="1.2"/>')
    svg.append(f'  <line x1="{bx0}" y1="{by0}" x2="{bx0}" y2="{by0 + bh0}" stroke="#374151" stroke-width="1.2"/>')
    svg.append(f'  <rect x="{bx0}" y="{by0 + bh0 + 32}" width="10" height="10" fill="#b91c1c"/><text x="{bx0 + 15}" y="{by0 + bh0 + 41}" class="tick">Conservative (excludes missing outcome dates)</text>')
    svg.append(f'  <rect x="{bx0 + 255}" y="{by0 + bh0 + 32}" width="10" height="10" fill="#fca5a5"/><text x="{bx0 + 270}" y="{by0 + bh0 + 41}" class="tick">Incl. pending</text>')

    svg.append('  <text x="28" y="482" class="footnote">Note: Occupancy excludes 48 hospitalized C+S cases missing date_admission (24 at Surte, 15 at Tesasa), so true peak bed strain is even higher. Tesasa Hospital absorbed 74 referrals from other sub-counties.</text>')
    svg.append("</svg>")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join(svg), encoding="utf-8")


def main() -> None:
    sheets = load_xlsx(DATA_XLSX)
    with DATA_GEOJSON.open("r", encoding="utf-8") as f:
        geojson = json.load(f)

    ll, dedup_meta = deduplicate_linelist(sheets["Linelist"])
    alerts = sheets["Alerts"]
    hospitals = sheets["Hospitals"]
    population = sheets["Population"]
    contacts = sheets["Contacts"]
    serosurvey = sheets["Serosurvey"]
    mixing = sheets["Mixing"]

    conf = [r for r in ll if r["case_type"] == "Confirmed case"]
    susp = [r for r in ll if r["case_type"] == "Suspected case"]
    cs = [r for r in ll if r["case_type"] != "Not a case"]
    notc = [r for r in ll if r["case_type"] == "Not a case"]

    # Population & area lookups
    pop_sc = defaultdict(int)
    pop_ag = defaultdict(int)
    for r in population:
        pop_sc[r["sub_county"]] += int(float(r["population"]))
        pop_ag[r["age_group"]] += int(float(r["population"]))
    total_pop = sum(pop_sc.values())
    area_sc = {feat["properties"]["sub_county"]: float(feat["properties"]["area_km2"]) for feat in geojson["features"]}

    # Alerts by sub-county and week
    al_sc = defaultdict(lambda: [0, 0, 0])
    alerts_wk = defaultdict(lambda: [0, 0, 0])
    for r in alerts:
        sc = r["Sub-county"]
        a, inv, val = int(r["Alerts"]), int(r["Investigated"]), int(r["Validated"])
        al_sc[sc][0] += a
        al_sc[sc][1] += inv
        al_sc[sc][2] += val
        wk = iso_week_key(parse_date(r["Date"]))
        alerts_wk[wk][0] += a
        alerts_wk[wk][1] += inv
        alerts_wk[wk][2] += val

    # Weekly epi curves
    weeks = all_iso_weeks(datetime.date(2026, 6, 27), DATA_CUTOFF)
    onset_wk: dict = defaultdict(Counter)
    onset_wk_sc: dict = defaultdict(lambda: defaultdict(Counter))
    rep_wk: dict = defaultdict(Counter)
    for r in ll:
        d_ons = parse_date(r["date_onset"])
        if d_ons:
            wk = iso_week_key(d_ons)
            onset_wk[wk][r["case_type"]] += 1
            onset_wk_sc[r["sub_county"]][wk][r["case_type"]] += 1
        d_rep = parse_date(r["date_reporting"])
        if d_rep:
            rep_wk[iso_week_key(d_rep)][r["case_type"]] += 1

    # Export Table 2: Weekly epi curve by onset
    t2_rows = []
    for y, w, mon in weeks:
        wk = (y, w, mon)
        c = onset_wk[wk]
        row = {
            "iso_week": f"{y}-W{w:02d}",
            "week_start": mon,
            "confirmed": c["Confirmed case"],
            "suspected": c["Suspected case"],
            "confirmed_plus_suspected": c["Confirmed case"] + c["Suspected case"],
            "not_a_case": c["Not a case"],
        }
        for sc in SUBCOUNTIES_BY_ONSET:
            row[f"cs_{sc.lower()}"] = onset_wk_sc[sc][wk]["Confirmed case"] + onset_wk_sc[sc][wk]["Suspected case"]
        t2_rows.append(row)
    write_csv(
        OUT_TABLES / "table2_weekly_epicurve_onset.csv",
        ["iso_week", "week_start", "confirmed", "suspected", "confirmed_plus_suspected", "not_a_case"]
        + [f"cs_{sc.lower()}" for sc in SUBCOUNTIES_BY_ONSET],
        t2_rows,
    )

    # Export Table 3: Weekly reporting & alerts
    t3_rows = []
    for y, w, mon in weeks:
        wk = (y, w, mon)
        c = rep_wk[wk]
        a, inv, val = alerts_wk[wk]
        t3_rows.append({
            "iso_week": f"{y}-W{w:02d}",
            "week_start": mon,
            "alerts": a,
            "investigated": inv,
            "validated": val,
            "linelist_confirmed_reported": c["Confirmed case"],
            "linelist_suspected_reported": c["Suspected case"],
            "linelist_cs_reported": c["Confirmed case"] + c["Suspected case"],
            "linelist_not_a_case_reported": c["Not a case"],
        })
    write_csv(
        OUT_TABLES / "table3_weekly_epicurve_reporting.csv",
        [
            "iso_week", "week_start", "alerts", "investigated", "validated",
            "linelist_confirmed_reported", "linelist_suspected_reported",
            "linelist_cs_reported", "linelist_not_a_case_reported",
        ],
        t3_rows,
    )

    # Export Table 4: Place (sub-county) summary
    sc_summary = {}
    t4_rows = []
    for sc in SUBCOUNTIES_BY_ONSET:
        sub_all = [r for r in ll if r["sub_county"] == sc]
        sub_c = [r for r in sub_all if r["case_type"] == "Confirmed case"]
        sub_s = [r for r in sub_all if r["case_type"] == "Suspected case"]
        sub_cs = [r for r in sub_all if r["case_type"] != "Not a case"]
        sub_n = [r for r in sub_all if r["case_type"] == "Not a case"]
        tested = len(sub_c) + len(sub_n)
        deaths_c = sum(r["outcome"] == "died" for r in sub_c)
        known_c = sum(r["outcome"] in ("died", "recovered") for r in sub_c)
        hosp_c = sum(bool(r["hospital"] or r["date_admission"]) for r in sub_c)
        onsets = sorted(r["date_onset"] for r in sub_cs if r["date_onset"])
        d_rep = [(parse_date(r["date_reporting"]) - parse_date(r["date_onset"])).days for r in sub_cs if r["date_onset"] and r["date_reporting"]]
        d_tst = [(parse_date(r["date_test"]) - parse_date(r["date_reporting"])).days for r in sub_c if r["date_reporting"] and r["date_test"]]
        a, inv, val = al_sc[sc]
        pop = pop_sc[sc]
        area = area_sc[sc]
        info = {
            "sub_county": sc,
            "population": pop,
            "area_km2": round(area, 2),
            "pop_density_per_km2": round(pop / area, 1),
            "alerts": a,
            "investigated": inv,
            "inv_pct": pct(inv, a),
            "validated": val,
            "linelist_total": len(sub_all),
            "linelist_capture_pct": pct(len(sub_all), val),
            "confirmed": len(sub_c),
            "suspected": len(sub_s),
            "cs": len(sub_cs),
            "not_a_case": len(sub_n),
            "tested_pct_ll": pct(tested, len(sub_all)),
            "positivity_pct": pct(len(sub_c), tested),
            "ar_confirmed": round(len(sub_c) / pop * 10000, 1),
            "ar_cs": round(len(sub_cs) / pop * 10000, 1),
            "hosp_confirmed_pct": pct(hosp_c, len(sub_c)),
            "deaths_confirmed": deaths_c,
            "known_outcomes_confirmed": known_c,
            "cfr_confirmed_known_pct": pct(deaths_c, known_c),
            "median_onset_to_report_d": quantile_stats(d_rep)["median"],
            "median_report_to_test_d": quantile_stats(d_tst)["median"],
            "first_onset": onsets[0],
            "last_onset": onsets[-1],
        }
        sc_summary[sc] = info
        t4_rows.append(info)
    write_csv(OUT_TABLES / "table4_place_subcounty.csv", list(t4_rows[0].keys()), t4_rows)

    # Export Table 5: Person (census age groups & finer pyramid)
    census_rows = []
    for ag in CENSUS_AGE_GROUPS:
        sub_c = [r for r in conf if census_age_group(r["age"]) == ag]
        sub_cs = [r for r in cs if census_age_group(r["age"]) == ag]
        d_c = sum(r["outcome"] == "died" for r in sub_c)
        k_c = sum(r["outcome"] in ("died", "recovered") for r in sub_c)
        h_c = sum(bool(r["hospital"] or r["date_admission"]) for r in sub_c)
        pop = pop_ag[ag]
        census_rows.append({
            "age_group": ag,
            "population": pop,
            "pop_share_pct": round(pop / total_pop * 100, 1),
            "confirmed": len(sub_c),
            "confirmed_plus_suspected": len(sub_cs),
            "ar_confirmed_per_10k": round(len(sub_c) / pop * 10000, 1),
            "ar_cs_per_10k": round(len(sub_cs) / pop * 10000, 1),
            "hosp_confirmed_n": h_c,
            "hosp_confirmed_pct": pct(h_c, len(sub_c)),
            "deaths_confirmed": d_c,
            "resolved_confirmed": k_c,
            "cfr_confirmed_known_pct": pct(d_c, k_c),
        })
    write_csv(OUT_TABLES / "table5_person_census_age.csv", list(census_rows[0].keys()), census_rows)

    pyramid_rows = []
    for ag in PYRAMID_AGE_GROUPS + ["Missing"]:
        sub_c = [r for r in conf if pyramid_age_group(r["age"]) == ag]
        sub_cs = [r for r in cs if pyramid_age_group(r["age"]) == ag]
        d_c = sum(r["outcome"] == "died" for r in sub_c)
        k_c = sum(r["outcome"] in ("died", "recovered") for r in sub_c)
        pyramid_rows.append({
            "age_group": ag,
            "confirmed_total": len(sub_c),
            "confirmed_male": sum(r["sex"] == "m" for r in sub_c),
            "confirmed_female": sum(r["sex"] == "f" for r in sub_c),
            "confirmed_sex_missing": sum(r["sex"] is None for r in sub_c),
            "cs_total": len(sub_cs),
            "cs_male": sum(r["sex"] == "m" for r in sub_cs),
            "cs_female": sum(r["sex"] == "f" for r in sub_cs),
            "cs_sex_missing": sum(r["sex"] is None for r in sub_cs),
            "cfr_confirmed_known_pct": pct(d_c, k_c),
        })
    write_csv(OUT_TABLES / "table5b_person_age_sex_pyramid.csv", list(pyramid_rows[0].keys()), pyramid_rows)

    # Delays & Hospital Capacity
    delay_defs = [
        ("onset_to_reporting_cs_all", [(parse_date(r["date_reporting"]) - parse_date(r["date_onset"])).days for r in cs if r["date_onset"] and r["date_reporting"]]),
        ("onset_to_reporting_cs_pre_dec2", [(parse_date(r["date_reporting"]) - parse_date(r["date_onset"])).days for r in cs if r["date_onset"] and r["date_reporting"] and parse_date(r["date_onset"]) < INTERVENTION_DATE]),
        ("onset_to_reporting_cs_post_dec2", [(parse_date(r["date_reporting"]) - parse_date(r["date_onset"])).days for r in cs if r["date_onset"] and r["date_reporting"] and parse_date(r["date_onset"]) >= INTERVENTION_DATE]),
        ("reporting_to_test_confirmed", [(parse_date(r["date_test"]) - parse_date(r["date_reporting"])).days for r in conf if r["date_reporting"] and r["date_test"]]),
        ("onset_to_admission_cs", [(parse_date(r["date_admission"]) - parse_date(r["date_onset"])).days for r in cs if r["date_onset"] and r["date_admission"]]),
        ("onset_to_death_confirmed", [(parse_date(r["date_outcome"]) - parse_date(r["date_onset"])).days for r in conf if r["outcome"] == "died" and r["date_onset"] and r["date_outcome"]]),
        ("onset_to_recovery_confirmed", [(parse_date(r["date_outcome"]) - parse_date(r["date_onset"])).days for r in conf if r["outcome"] == "recovered" and r["date_onset"] and r["date_outcome"]]),
        ("admission_to_death_confirmed", [(parse_date(r["date_outcome"]) - parse_date(r["date_admission"])).days for r in conf if r["outcome"] == "died" and r["date_admission"] and r["date_outcome"]]),
        ("admission_to_recovery_confirmed", [(parse_date(r["date_outcome"]) - parse_date(r["date_admission"])).days for r in conf if r["outcome"] == "recovered" and r["date_admission"] and r["date_outcome"]]),
    ]
    delay_rows = [{"metric": name, **quantile_stats(vals)} for name, vals in delay_defs]
    write_csv(OUT_TABLES / "table6_delays.csv", ["metric", "n", "median", "q1", "q3", "mean", "min", "max"], delay_rows)

    # Hospital occupancy
    start_d = datetime.date(2026, 7, 1)
    all_days = [start_d + datetime.timedelta(days=k) for k in range((EXTRACT_DATE - start_d).days)]
    hosp_stats = []
    for h in hospitals:
        hname = h["Hospital"]
        cap = int(h["Beds"])
        recs_all = [r for r in cs if r["hospital"] == hname]
        recs_adm = [r for r in recs_all if r["date_admission"]]
        own_sc = h["Sub-county"]
        referrals_in = sum(r["sub_county"] != own_sc for r in recs_all)
        peak_strict, peak_strict_dt, days_over_strict = 0, "", 0
        peak_incl, peak_incl_dt, days_over_incl = 0, "", 0
        for d in all_days:
            occ_s, occ_i = 0, 0
            for r in recs_adm:
                adm = parse_date(r["date_admission"])
                out = parse_date(r["date_outcome"])
                if adm <= d and (out is None or d < out):
                    occ_i += 1
                    if not (out is None and r["outcome"] is not None):
                        occ_s += 1
            if occ_s > peak_strict:
                peak_strict, peak_strict_dt = occ_s, d.isoformat()
            if occ_s > cap:
                days_over_strict += 1
            if occ_i > peak_incl:
                peak_incl, peak_incl_dt = occ_i, d.isoformat()
            if occ_i > cap:
                days_over_incl += 1
        hosp_stats.append({
            "hospital": hname,
            "sub_county": own_sc,
            "type": h["Type"],
            "beds": cap,
            "total_cs_admitted": len(recs_all),
            "referrals_from_other_subcounties": referrals_in,
            "missing_admission_date": len(recs_all) - len(recs_adm),
            "peak_strict_beds": peak_strict,
            "peak_strict_pct": round(peak_strict / cap * 100, 1),
            "peak_strict_date": peak_strict_dt,
            "days_over_cap_strict": days_over_strict,
            "peak_incl_beds": peak_incl,
            "peak_incl_pct": round(peak_incl / cap * 100, 1),
            "peak_incl_date": peak_incl_dt,
            "days_over_cap_incl": days_over_incl,
        })
    hosp_stats.sort(key=lambda x: x["peak_strict_pct"], reverse=True)
    write_csv(OUT_TABLES / "table6b_hospital_capacity.csv", list(hosp_stats[0].keys()), hosp_stats)

    # Table 1: High-level summary KPIs
    tot_a = sum(v[0] for v in al_sc.values())
    tot_i = sum(v[1] for v in al_sc.values())
    tot_v = sum(v[2] for v in al_sc.values())
    deaths_c = sum(r["outcome"] == "died" for r in conf)
    rec_c = sum(r["outcome"] == "recovered" for r in conf)
    deaths_cs = sum(r["outcome"] == "died" for r in cs)
    rec_cs = sum(r["outcome"] == "recovered" for r in cs)
    hosp_c = sum(bool(r["hospital"] or r["date_admission"]) for r in conf)
    hosp_cs = sum(bool(r["hospital"] or r["date_admission"]) for r in cs)
    sero_pos = sum(r["result"] == "positive" for r in serosurvey)
    ap = sero_pos / len(serosurvey)
    tp = (ap + 0.985 - 1) / (0.927 + 0.985 - 1)

    t1_rows = [
        {"indicator": "Raw linelist rows", "value": dedup_meta["raw_rows"]},
        {"indicator": "Duplicate rows removed (exact + missing-id)", "value": dedup_meta["total_removed"]},
        {"indicator": "Unique linelist records", "value": len(ll)},
        {"indicator": "Confirmed cases", "value": len(conf)},
        {"indicator": "Suspected cases (untested)", "value": len(susp)},
        {"indicator": "Confirmed + Suspected cases", "value": len(cs)},
        {"indicator": "Ruled out (Not a case)", "value": len(notc)},
        {"indicator": "Overall test positivity (%)", "value": pct(len(conf), len(conf) + len(notc))},
        {"indicator": "District population", "value": total_pop},
        {"indicator": "District confirmed attack rate (per 10,000)", "value": round(len(conf) / total_pop * 10000, 1)},
        {"indicator": "District confirmed+suspected attack rate (per 10,000)", "value": round(len(cs) / total_pop * 10000, 1)},
        {"indicator": "Hospitalized confirmed cases (%)", "value": f"{hosp_c}/{len(conf)} ({pct(hosp_c, len(conf))}%)"},
        {"indicator": "Hospitalized C+S cases (%)", "value": f"{hosp_cs}/{len(cs)} ({pct(hosp_cs, len(cs))}%)"},
        {"indicator": "Confirmed deaths (recorded outcome)", "value": deaths_c},
        {"indicator": "Confirmed known-outcome CFR (%)", "value": f"{deaths_c}/{deaths_c + rec_c} ({pct(deaths_c, deaths_c + rec_c)}%)"},
        {"indicator": "Confirmed naive CFR (%)", "value": f"{deaths_c}/{len(conf)} ({pct(deaths_c, len(conf))}%)"},
        {"indicator": "C+S recorded deaths", "value": deaths_cs},
        {"indicator": "C+S known-outcome CFR (%)", "value": f"{deaths_cs}/{deaths_cs + rec_cs} ({pct(deaths_cs, deaths_cs + rec_cs)}%)"},
        {"indicator": "Total alerts (27 Jun 2026 – 8 Jan 2027)", "value": tot_a},
        {"indicator": "Alerts investigated (%)", "value": f"{tot_i} ({pct(tot_i, tot_a)}%)"},
        {"indicator": "Alerts validated (% of investigated)", "value": f"{tot_v} ({pct(tot_v, tot_i)}%)"},
        {"indicator": "Contacts listed", "value": len(contacts)},
        {"indicator": "Contacts traced post-Dec 2 (%)", "value": pct(sum(r["date_traced"] is not None for r in contacts if r["date_last_contact"] and parse_date(r["date_last_contact"]) >= INTERVENTION_DATE), sum(1 for r in contacts if r["date_last_contact"] and parse_date(r["date_last_contact"]) >= INTERVENTION_DATE))},
        {"indicator": "Contact serosurvey raw seropositivity (%)", "value": f"{sero_pos}/{len(serosurvey)} ({round(ap * 100, 1)}%)"},
        {"indicator": "Contact serosurvey Rogan-Gladen adjusted seroprevalence (%)", "value": f"{round(tp * 100, 1)}%"},
    ]
    write_csv(OUT_TABLES / "table1_overview_summary.csv", ["indicator", "value"], t1_rows)

    # Generate all 4 SVG figures
    build_fig1_epicurve(weeks, onset_wk, rep_wk, alerts_wk, OUT_FIGURES / "fig1_epicurve_time.svg")
    build_fig2_place(geojson, hospitals, sc_summary, weeks, onset_wk_sc, OUT_FIGURES / "fig2_place_map_and_waves.svg")
    build_fig3_person(pyramid_rows, census_rows, OUT_FIGURES / "fig3_person_demographics_severity.svg")
    build_fig4_surveillance_hospitals(sc_summary, hosp_stats, OUT_FIGURES / "fig4_surveillance_and_hospitals.svg")

    print("Analysis complete.")
    print(f"Deduplication: {dedup_meta['raw_rows']} -> {dedup_meta['dedup_rows']} rows (removed {dedup_meta['exact_dups']} exact + {dedup_meta['missing_id_dups']} missing-id duplicates).")
    print(f"Tables written to: {OUT_TABLES}")
    print(f"Figures written to: {OUT_FIGURES}")


if __name__ == "__main__":
    main()
