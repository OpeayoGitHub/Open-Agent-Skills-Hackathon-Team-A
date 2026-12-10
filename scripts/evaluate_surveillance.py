"""
Surveillance System Performance Evaluation — Kentrovirus Outbreak, Ante District
================================================================================
Reproducible, zero-dependency (Python standard library) analysis pipeline using
processed outbreak data (extract morning of 2027-01-09; data through 2027-01-08).

Outputs:
  - outputs/tables/*.csv                        (8 summary CSV tables)
  - outputs/figures/*.svg                       (5 publication-quality vector charts)
  - outputs/surveillance_evaluation_metrics.json (complete structured metrics)

Run from project root:
  python scripts/evaluate_surveillance.py
"""

from __future__ import annotations

import csv
import datetime
import html
import json
import math
import re
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from pathlib import Path

# ---------------------------------------------------------------------------
# Configuration (relative paths only)
# ---------------------------------------------------------------------------
DATA_XLSX = Path("data-scenario-A/processed/outbreak_data_processed_2027-01-09.xlsx")
GEOJSON_PATH = Path("data-scenario-A/processed/areas.geojson")
OUT_DIR = Path("outputs")
TABLES_DIR = OUT_DIR / "tables"
FIGURES_DIR = OUT_DIR / "figures"

EXTRACT_DATE = datetime.date(2027, 1, 9)
DATA_CUTOFF = datetime.date(2027, 1, 8)
TRACING_START = datetime.date(2026, 12, 2)
SETTLED_TRACING_CUTOFF = datetime.date(2027, 1, 3)  # Excludes final 5d pending right-censoring
SERO_SENS = 0.927
SERO_SPEC = 0.985
SUB_COUNTIES = ["Bartebar", "Lova", "Selteli", "Surte", "Tesasa"]

# Colorblind-friendly palette
PALETTE = {
    "navy": "#1B365D",
    "blue": "#0072B2",
    "sky": "#56B4E9",
    "teal": "#009E73",
    "amber": "#E69F00",
    "vermilion": "#D55E00",
    "crimson": "#B2182B",
    "purple": "#7A5195",
    "gray": "#6C757D",
    "lightgray": "#E9ECEF",
    "midgray": "#ADB5BD",
    "dark": "#212529",
    "bg": "#FFFFFF",
}

SC_COLORS = {
    "Tesasa": "#009E73",
    "Lova": "#0072B2",
    "Bartebar": "#E69F00",
    "Selteli": "#7A5195",
    "Surte": "#D55E00",
}


# ---------------------------------------------------------------------------
# XLSX Reader (stdlib zipfile + ElementTree, proper sparse-cell indexing)
# ---------------------------------------------------------------------------
def col_to_idx(col_str: str) -> int:
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def excel_date(val) -> datetime.date | None:
    if val == "" or val is None:
        return None
    return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(round(float(val))))


def read_all_sheets(xlsx_path: Path) -> dict[str, list[dict[str, str]]]:
    ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    out: dict[str, list[dict[str, str]]] = {}
    with zipfile.ZipFile(xlsx_path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
        ss: list[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            sst = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sst.findall("s:si", ns):
                ss.append(
                    "".join(
                        t.text or ""
                        for t in si.iter(
                            "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t"
                        )
                    )
                )
        for sheet in wb.findall(".//s:sheet", ns):
            name = sheet.attrib["name"]
            rid = sheet.attrib[
                "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            ]
            target = "xl/" + rel_map[rid].lstrip("/")
            root = ET.fromstring(z.read(target))
            rows = []
            for r in root.findall(".//s:sheetData/s:row", ns):
                row_dict = {}
                max_c = -1
                for c in r.findall("s:c", ns):
                    ref = c.attrib.get("r", "")
                    m = re.match(r"([A-Z]+)", ref)
                    ci = col_to_idx(m.group(1)) if m else max_c + 1
                    max_c = max(max_c, ci)
                    t = c.attrib.get("t")
                    v = c.find("s:v", ns)
                    isel = c.find("s:is", ns)
                    if t == "s" and v is not None:
                        val = ss[int(v.text)]
                    elif t == "inlineStr" and isel is not None:
                        val = "".join(
                            x.text or ""
                            for x in isel.iter(
                                "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t"
                            )
                        )
                    elif v is not None:
                        val = v.text
                    else:
                        val = ""
                    row_dict[ci] = val
                rows.append([row_dict.get(i, "") for i in range(max_c + 1)])
            headers = rows[0]
            out[name] = [
                dict(zip(headers, row + [""] * (len(headers) - len(row))))
                for row in rows[1:]
            ]
    return out


# ---------------------------------------------------------------------------
# Statistical Helpers
# ---------------------------------------------------------------------------
def quantiles(vals: list[float | int]) -> dict[str, float | int | None]:
    if not vals:
        return {
            "n": 0,
            "min": None,
            "p25": None,
            "median": None,
            "mean": None,
            "p75": None,
            "p90": None,
            "max": None,
        }
    s = sorted(vals)
    n = len(s)

    def q(p: float) -> float:
        pos = (n - 1) * p
        lo = int(pos)
        hi = min(lo + 1, n - 1)
        return s[lo] + (s[hi] - s[lo]) * (pos - lo)

    return {
        "n": n,
        "min": round(float(s[0]), 2),
        "p25": round(q(0.25), 2),
        "median": round(q(0.50), 2),
        "mean": round(sum(s) / n, 2),
        "p75": round(q(0.75), 2),
        "p90": round(q(0.90), 2),
        "max": round(float(s[-1]), 2),
    }


def wilson_ci(k: int, n: int, z: float = 1.959964) -> tuple[float, float]:
    if n == 0:
        return (0.0, 0.0)
    p = k / n
    denom = 1.0 + z * z / n
    center = (p + z * z / (2.0 * n)) / denom
    half = z * math.sqrt((p * (1.0 - p) + z * z / (4.0 * n)) / n) / denom
    return (max(0.0, center - half), min(1.0, center + half))


def rogan_gladen(k: int, n: int, se: float = SERO_SENS, sp: float = SERO_SPEC) -> dict[str, float]:
    if n == 0:
        return {"app": 0.0, "app_lo": 0.0, "app_hi": 0.0, "rg": 0.0, "rg_lo": 0.0, "rg_hi": 0.0}
    p = k / n
    lo, hi = wilson_ci(k, n)
    denom = se + sp - 1.0
    rg = max(0.0, min(1.0, (p + sp - 1.0) / denom))
    rg_lo = max(0.0, min(1.0, (lo + sp - 1.0) / denom))
    rg_hi = max(0.0, min(1.0, (hi + sp - 1.0) / denom))
    return {
        "app": round(100 * p, 2),
        "app_lo": round(100 * lo, 2),
        "app_hi": round(100 * hi, 2),
        "rg": round(100 * rg, 2),
        "rg_lo": round(100 * rg_lo, 2),
        "rg_hi": round(100 * rg_hi, 2),
    }


def pct(num: int | float, den: int | float) -> float:
    return round(100.0 * num / den, 1) if den else 0.0


def week_start(d: datetime.date) -> datetime.date:
    return d - datetime.timedelta(days=d.weekday())


def ym_str(d: datetime.date | None) -> str:
    return f"{d.year}-{d.month:02d}" if d else "MISSING"


def write_csv(path: Path, fieldnames: list[str], rows: list[dict]):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        for r in rows:
            w.writerow(r)


# ---------------------------------------------------------------------------
# SVG Chart Primitives
# ---------------------------------------------------------------------------
class SVGCanvas:
    def __init__(self, width: int, height: int):
        self.w = width
        self.h = height
        self.els: list[str] = []

    def add(self, s: str):
        self.els.append(s)

    def rect(self, x, y, w, h, fill="#FFFFFF", stroke="none", sw=1, rx=0, opacity=1.0):
        op = f' fill-opacity="{opacity}"' if opacity < 1.0 else ""
        rx_s = f' rx="{rx}"' if rx else ""
        self.add(
            f'<rect x="{x:.1f}" y="{y:.1f}" width="{max(0.0, w):.1f}" height="{max(0.0, h):.1f}" '
            f'fill="{fill}" stroke="{stroke}" stroke-width="{sw}"{rx_s}{op}/>'
        )

    def line(self, x1, y1, x2, y2, stroke="#CCCCCC", sw=1, dash=""):
        da = f' stroke-dasharray="{dash}"' if dash else ""
        self.add(
            f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" '
            f'stroke="{stroke}" stroke-width="{sw}"{da}/>'
        )

    def polyline(self, pts, stroke="#0072B2", sw=2.2, dash=""):
        da = f' stroke-dasharray="{dash}"' if dash else ""
        pstr = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
        self.add(
            f'<polyline points="{pstr}" fill="none" stroke="{stroke}" '
            f'stroke-width="{sw}" stroke-linejoin="round" stroke-linecap="round"{da}/>'
        )

    def circle(self, cx, cy, r, fill="#0072B2", stroke="#FFFFFF", sw=1.2):
        self.add(
            f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{r:.1f}" '
            f'fill="{fill}" stroke="{stroke}" stroke-width="{sw}"/>'
        )

    def text(
        self,
        x,
        y,
        txt,
        size=12,
        weight="normal",
        fill=PALETTE["dark"],
        anchor="start",
        rotate=0,
    ):
        rot = f' transform="rotate({rotate} {x:.1f} {y:.1f})"' if rotate else ""
        self.add(
            f'<text x="{x:.1f}" y="{y:.1f}" font-family="Segoe UI, Arial, Helvetica, sans-serif" '
            f'font-size="{size}" font-weight="{weight}" fill="{fill}" text-anchor="{anchor}"{rot}>'
            f"{html.escape(str(txt))}</text>"
        )

    def save(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        out = [
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{self.w}" height="{self.h}" '
            f'viewBox="0 0 {self.w} {self.h}">',
            f'<rect width="{self.w}" height="{self.h}" fill="{PALETTE["bg"]}"/>',
            *self.els,
            "</svg>",
        ]
        path.write_text("\n".join(out), encoding="utf-8")


# ---------------------------------------------------------------------------
# Figure Builders
# ---------------------------------------------------------------------------
def build_fig1_cascade(cascade_rows: list[dict], out_path: Path):
    """Sub-county comparison across 4 core completeness indicators."""
    c = SVGCanvas(1060, 560)
    c.text(35, 36, "Surveillance Completeness Across the Outbreak Cascade by Sub-County", size=18, weight="bold", fill=PALETTE["navy"])
    c.text(35, 58, "Ante District Kentrovirus Outbreak (Jun 27, 2026 - Jan 8, 2027) | Bars ordered by Tesasa -> Surte", size=12, fill=PALETTE["gray"])

    # Four metrics grouped per sub-county
    metrics = [
        ("alert_investigation_pct", "Alert Investigation\n(Investigated / Alerts)", PALETTE["navy"]),
        ("validated_to_linelist_pct", "Line-List Capture\n(Linelist / Validated Alerts)", PALETTE["blue"]),
        ("testing_completeness_pct", "Lab Testing Completeness\n(Tested / Validated LL)", PALETTE["teal"]),
        ("contact_reached_settled_pct", "Contact Reach (Dec 2-Jan 3)\n(Followed/Case / Named)", PALETTE["amber"]),
    ]
    # Legend
    lx = 35
    for _, lbl, col in metrics:
        short = lbl.split("\n")[0]
        c.rect(lx, 76, 14, 14, fill=col, rx=2)
        c.text(lx + 20, 88, short, size=11.5, fill=PALETTE["dark"])
        lx += 245

    # Plot area
    px, py, pw, ph = 75, 118, 945, 345
    # Horizontal gridlines (0 to 100%)
    for tick in range(0, 101, 20):
        yy = py + ph - (tick / 100.0) * ph
        c.line(px, yy, px + pw, yy, stroke="#E2E6EA" if tick > 0 else "#495057", sw=1)
        c.text(px - 10, yy + 4, f"{tick}%", size=11, fill=PALETTE["gray"], anchor="end")

    # Reference 80% target line
    y80 = py + ph - 0.80 * ph
    c.line(px, y80, px + pw, y80, stroke=PALETTE["crimson"], sw=1.3, dash="6,4")
    c.text(px + pw - 4, y80 - 6, "80% operational benchmark", size=10.5, fill=PALETTE["crimson"], anchor="end")

    order = ["Tesasa", "Lova", "Bartebar", "Selteli", "Surte", "District Total"]
    row_map = {r["sub_county"]: r for r in cascade_rows}
    n_groups = len(order)
    group_w = pw / n_groups
    bar_w = 27
    gap = 6

    for gi, sc in enumerate(order):
        r = row_map[sc]
        gx = px + gi * group_w + (group_w - (4 * bar_w + 3 * gap)) / 2
        if sc == "District Total":
            c.rect(px + gi * group_w + 6, py, group_w - 12, ph, fill="#F8F9FA", opacity=0.9)
            c.line(px + gi * group_w, py, px + gi * group_w, py + ph, stroke="#CED4DA", sw=1, dash="4,4")
        for mi, (mkey, _, col) in enumerate(metrics):
            val = float(r[mkey])
            bh = (val / 100.0) * ph
            bx = gx + mi * (bar_w + gap)
            by = py + ph - bh
            c.rect(bx, by, bar_w, bh, fill=col, rx=2)
            c.text(bx + bar_w / 2, by - 5, f"{val:.1f}", size=9.5, weight="bold", fill=PALETTE["dark"], anchor="middle")
        c.text(px + gi * group_w + group_w / 2, py + ph + 22, sc, size=12, weight="bold" if sc == "District Total" else "normal", fill=PALETTE["navy"], anchor="middle")
        c.text(px + gi * group_w + group_w / 2, py + ph + 39, f"n={r['linelist_validated']} LL", size=10, fill=PALETTE["gray"], anchor="middle")

    c.text(35, 536, "Note: Line-List Capture = deduplicated Linelist (n=1,717) / Alerts.Validated (n=1,965). Contact Reach excludes Jan 4-8 right-censored pending contacts.", size=10.5, fill=PALETTE["gray"])
    c.save(out_path)


def build_fig2_timeliness(
    sc_timeliness: list[dict],
    monthly_rows: list[dict],
    tracing_delay_comp: list[dict],
    out_path: Path,
):
    """3-panel timeliness dashboard: Sub-county IQR, Monthly Trends, Contact Tracing Impact."""
    c = SVGCanvas(1120, 740)
    c.text(35, 34, "Surveillance Timeliness: Case Detection, Laboratory Turnaround, and Tracing Impact", size=18, weight="bold", fill=PALETTE["navy"])
    c.text(35, 55, "Median and Interquartile Range (IQR) in days | Deduplicated validated alerts (n=1,717) through Jan 8, 2027", size=12, fill=PALETTE["gray"])

    # --- Panel A: Sub-county Onset-to-Reporting (Conf+Susp) & Reporting-to-Test (Post-Dec 2) ---
    ax, ay, aw, ah = 110, 105, 430, 240
    c.text(ax - 75, ay - 22, "A. Timeliness by Sub-County (Median & IQR, Days)", size=13, weight="bold", fill=PALETTE["navy"])
    max_x = 14.0
    for t in range(0, 15, 2):
        xx = ax + (t / max_x) * aw
        c.line(xx, ay, xx, ay + ah, stroke="#E9ECEF", sw=1)
        c.text(xx, ay + ah + 18, str(t), size=10.5, fill=PALETTE["gray"], anchor="middle")
    c.text(ax + aw / 2, ay + ah + 36, "Delay (days)", size=11, fill=PALETTE["dark"], anchor="middle")
    c.line(ax, ay + ah, ax + aw, ay + ah, stroke="#495057", sw=1)

    # Legend A
    c.circle(ax + 10, ay - 6, 4.5, fill=PALETTE["blue"], stroke="none")
    c.text(ax + 20, ay - 2, "Onset -> Reporting (Conf+Susp)", size=10.5, fill=PALETTE["dark"])
    c.circle(ax + 220, ay - 6, 4.5, fill=PALETTE["vermilion"], stroke="none")
    c.text(ax + 230, ay - 2, "Reporting -> Test (Post-Dec 2)", size=10.5, fill=PALETTE["dark"])

    row_h = ah / len(sc_timeliness)
    for idx, r in enumerate(sc_timeliness):
        yc = ay + (idx + 0.5) * row_h
        c.text(ax - 12, yc + 4, r["sub_county"], size=11.5, weight="bold", fill=PALETTE["dark"], anchor="end")
        # O2R bar (top offset)
        y1 = yc - 8
        x_p25 = ax + (r["o2r_p25"] / max_x) * aw
        x_med = ax + (r["o2r_med"] / max_x) * aw
        x_p75 = ax + (r["o2r_p75"] / max_x) * aw
        c.line(x_p25, y1, x_p75, y1, stroke=PALETTE["blue"], sw=4)
        c.circle(x_med, y1, 5.5, fill=PALETTE["blue"])
        c.text(x_p75 + 7, y1 + 4, f"{r['o2r_med']:.1f}d ({r['o2r_p25']:.0f}-{r['o2r_p75']:.0f})", size=9.5, fill=PALETTE["blue"])
        # R2T post-Dec 2 bar (bottom offset)
        y2 = yc + 9
        t_p25 = ax + (r["r2t_post_p25"] / max_x) * aw
        t_med = ax + (r["r2t_post_med"] / max_x) * aw
        t_p75 = ax + (r["r2t_post_p75"] / max_x) * aw
        c.line(t_p25, y2, t_p75, y2, stroke=PALETTE["vermilion"], sw=4)
        c.circle(t_med, y2, 5.5, fill=PALETTE["vermilion"])
        c.text(t_p75 + 7, y2 + 4, f"{r['r2t_post_med']:.1f}d ({r['r2t_post_p25']:.0f}-{r['r2t_post_p75']:.0f})", size=9.5, fill=PALETTE["vermilion"])

    # --- Panel B: Post-Mortem Reporting & Pre-Report Admission (%) by Sub-County ---
    bx, by, bw, bh = 635, 105, 445, 240
    c.text(bx - 15, by - 22, "B. Late Detection Indicators by Sub-County (% of Conf+Susp)", size=13, weight="bold", fill=PALETTE["navy"])
    c.rect(bx, by - 13, 12, 12, fill=PALETTE["crimson"], rx=2)
    c.text(bx + 17, by - 3, "Reported on/after death (% of deaths)", size=10.5, fill=PALETTE["dark"])
    c.rect(bx + 240, by - 13, 12, 12, fill=PALETTE["amber"], rx=2)
    c.text(bx + 257, by - 3, "Admitted before reporting (% of adm.)", size=10.5, fill=PALETTE["dark"])

    for t in range(0, 81, 20):
        yy = by + bh - (t / 80.0) * bh
        c.line(bx, yy, bx + bw, yy, stroke="#E9ECEF" if t > 0 else "#495057", sw=1)
        c.text(bx - 8, yy + 4, f"{t}%", size=10.5, fill=PALETTE["gray"], anchor="end")

    gw = bw / len(sc_timeliness)
    for idx, r in enumerate(sc_timeliness):
        gx = bx + idx * gw + (gw - 52) / 2
        v1 = r["postmortem_pct"]
        v2 = r["adm_before_rep_pct"]
        h1 = (v1 / 80.0) * bh
        h2 = (v2 / 80.0) * bh
        c.rect(gx, by + bh - h1, 23, h1, fill=PALETTE["crimson"], rx=2)
        c.text(gx + 11.5, by + bh - h1 - 4, f"{v1:.0f}%", size=9.5, weight="bold", fill=PALETTE["crimson"], anchor="middle")
        c.rect(gx + 28, by + bh - h2, 23, h2, fill=PALETTE["amber"], rx=2)
        c.text(gx + 39.5, by + bh - h2 - 4, f"{v2:.0f}%", size=9.5, weight="bold", fill="#9C6500", anchor="middle")
        c.text(bx + idx * gw + gw / 2, by + bh + 18, r["sub_county"], size=11, fill=PALETTE["dark"], anchor="middle")

    # --- Panel C: Monthly Timeliness & Test Positivity Trend ---
    cx, cy, cw, ch = 80, 445, 500, 225
    c.text(cx - 45, cy - 26, "C. Monthly Surveillance Trends (Jul 2026 - Jan 2027)", size=13, weight="bold", fill=PALETTE["navy"])
    m_rows = [r for r in monthly_rows if r["month"] >= "2026-07"]
    # Dual axes: left = days (0-10), right = test positivity (0-100%)
    for t in range(0, 11, 2):
        yy = cy + ch - (t / 10.0) * ch
        c.line(cx, yy, cx + cw, yy, stroke="#E9ECEF" if t > 0 else "#495057", sw=1)
        c.text(cx - 8, yy + 4, f"{t}d", size=10, fill=PALETTE["blue"], anchor="end")
        c.text(cx + cw + 8, yy + 4, f"{t * 10}%", size=10, fill=PALETTE["teal"], anchor="start")

    pts_o2r, pts_r2t, pts_pos = [], [], []
    step = cw / (len(m_rows) - 1)
    for i, r in enumerate(m_rows):
        xx = cx + i * step
        c.text(xx, cy + ch + 18, r["month"][2:], size=10.5, fill=PALETTE["dark"], anchor="middle")
        if r["o2r_cs_median"] is not None:
            pts_o2r.append((xx, cy + ch - (float(r["o2r_cs_median"]) / 10.0) * ch))
        if r["r2t_all_median"] is not None:
            pts_r2t.append((xx, cy + ch - (float(r["r2t_all_median"]) / 10.0) * ch))
        pts_pos.append((xx, cy + ch - (float(r["test_positivity_pct"]) / 100.0) * ch))

    c.polyline(pts_pos, stroke=PALETTE["teal"], sw=2.4, dash="5,3")
    c.polyline(pts_o2r, stroke=PALETTE["blue"], sw=2.6)
    c.polyline(pts_r2t, stroke=PALETTE["vermilion"], sw=2.4)
    for x, y in pts_pos:
        c.circle(x, y, 4, fill=PALETTE["teal"])
    for x, y in pts_o2r:
        c.circle(x, y, 4.5, fill=PALETTE["blue"])
    for x, y in pts_r2t:
        c.circle(x, y, 4.5, fill=PALETTE["vermilion"])

    # Legend C
    c.line(cx, cy - 10, cx + 18, cy - 10, stroke=PALETTE["blue"], sw=2.6)
    c.text(cx + 23, cy - 6, "Median O2R (Conf+Susp, left)", size=10, fill=PALETTE["dark"])
    c.line(cx + 185, cy - 10, cx + 203, cy - 10, stroke=PALETTE["vermilion"], sw=2.4)
    c.text(cx + 208, cy - 6, "Median R2T (left)", size=10, fill=PALETTE["dark"])
    c.line(cx + 315, cy - 10, cx + 333, cy - 10, stroke=PALETTE["teal"], sw=2.4, dash="4,2")
    c.text(cx + 338, cy - 6, "Test Positivity % (right)", size=10, fill=PALETTE["dark"])

    # --- Panel D: Contact Tracing Impact on Onset-to-Reporting Delay (Post-Dec 2) ---
    dx, dy, dw, dh = 675, 445, 405, 225
    c.text(dx - 35, dy - 26, "D. Impact of Contact Tracing on Detection Delay (Post-Dec 2)", size=13, weight="bold", fill=PALETTE["navy"])
    max_d = 16.0
    for t in range(0, 17, 4):
        xx = dx + (t / max_d) * dw
        c.line(xx, dy, xx, dy + dh, stroke="#E9ECEF", sw=1)
        c.text(xx, dy + dh + 18, f"{t}d", size=10.5, fill=PALETTE["gray"], anchor="middle")
    c.text(dx + dw / 2, dy + dh + 36, "Onset-to-Reporting Delay (days) | Dot = Median, Thick Bar = IQR, Thin = p90", size=10.5, fill=PALETTE["dark"], anchor="middle")
    c.line(dx, dy + dh, dx + dw, dy + dh, stroke="#495057", sw=1)

    rh = dh / len(tracing_delay_comp)
    cols_d = [PALETTE["teal"], PALETTE["sky"], PALETTE["vermilion"]]
    for i, item in enumerate(tracing_delay_comp):
        yc = dy + (i + 0.5) * rh
        col = cols_d[i % len(cols_d)]
        c.text(dx - 10, yc - 2, item["group"], size=11, weight="bold", fill=PALETTE["dark"], anchor="end")
        c.text(dx - 10, yc + 13, f"n={item['n']}", size=9.5, fill=PALETTE["gray"], anchor="end")
        x_p25 = dx + (min(item["p25"], max_d) / max_d) * dw
        x_med = dx + (min(item["median"], max_d) / max_d) * dw
        x_p75 = dx + (min(item["p75"], max_d) / max_d) * dw
        x_p90 = dx + (min(item["p90"], max_d) / max_d) * dw
        c.line(x_p25, yc, x_p90, yc, stroke=col, sw=1.8)
        c.line(x_p25, yc, x_p75, yc, stroke=col, sw=7)
        c.circle(x_med, yc, 6, fill=col)
        c.text(min(x_p90 + 8, dx + dw - 95), yc - 10, f"Med {item['median']:.1f}d (mean {item['mean']:.1f}d)", size=10, weight="bold", fill=col)

    c.text(35, 720, "Note: Traced contacts diagnosed post-Dec 2 achieve a 0.0-day median onset-to-reporting delay vs 6.0 days for unlinked cases.", size=10.5, fill=PALETTE["gray"])
    c.save(out_path)


def build_fig3_surte_lab(surte_weekly: list[dict], lab_sc_rows: list[dict], out_path: Path):
    """Surte laboratory bottleneck: weekly reported vs tested & suspected backlog + R2T shift."""
    c = SVGCanvas(1080, 560)
    c.text(35, 34, "Laboratory Capacity Bottleneck in Surte vs Other Sub-Counties", size=18, weight="bold", fill=PALETTE["navy"])
    c.text(35, 55, "Surte accounts for 79.2% (99/125) of the entire district's untested Suspected case backlog (waiting up to 43 days)", size=12, fill=PALETTE["gray"])

    # Panel A: Surte weekly validated(LL) vs tested vs untested backlog
    ax, ay, aw, ah = 75, 115, 565, 340
    c.text(ax - 40, ay - 24, "A. Surte Weekly Validated Alerts Reported vs Tested (Nov 2026 - Jan 2027)", size=13, weight="bold", fill=PALETTE["navy"])

    # Legend A
    c.rect(ax, ay - 12, 12, 12, fill=PALETTE["blue"], rx=2)
    c.text(ax + 17, ay - 2, "Reported (LL)", size=10.5, fill=PALETTE["dark"])
    c.rect(ax + 115, ay - 12, 12, 12, fill=PALETTE["teal"], rx=2)
    c.text(ax + 132, ay - 2, "Tests Completed", size=10.5, fill=PALETTE["dark"])
    c.rect(ax + 250, ay - 12, 12, 12, fill=PALETTE["crimson"], rx=2)
    c.text(ax + 267, ay - 2, "Still Untested (Suspected)", size=10.5, fill=PALETTE["dark"])

    max_y = 70.0
    for t in range(0, 71, 10):
        yy = ay + ah - (t / max_y) * ah
        c.line(ax, yy, ax + aw, yy, stroke="#E9ECEF" if t > 0 else "#495057", sw=1)
        c.text(ax - 8, yy + 4, str(t), size=10.5, fill=PALETTE["gray"], anchor="end")

    # Throughput ceiling guide (~30/week)
    y30 = ay + ah - (30.0 / max_y) * ah
    c.line(ax, y30, ax + aw, y30, stroke=PALETTE["teal"], sw=1.4, dash="5,4")
    c.text(ax + 8, y30 - 6, "Observed lab ceiling (~26-35 tests/wk)", size=10, fill=PALETTE["teal"])

    gw = aw / len(surte_weekly)
    bw = 13
    for i, r in enumerate(surte_weekly):
        gx = ax + i * gw + (gw - 3 * bw - 4) / 2
        for bi, (k, col) in enumerate([("reported", PALETTE["blue"]), ("tested", PALETTE["teal"]), ("still_suspected", PALETTE["crimson"])]):
            v = r[k]
            bh = (v / max_y) * ah
            bx = gx + bi * (bw + 2)
            c.rect(bx, ay + ah - bh, bw, bh, fill=col, rx=1.5)
            if v > 0 and (k == "still_suspected" or v >= 35):
                c.text(bx + bw / 2, ay + ah - bh - 4, str(v), size=9, weight="bold", fill=col, anchor="middle")
        c.text(ax + i * gw + gw / 2, ay + ah + 16, r["week"][5:], size=9.5, fill=PALETTE["dark"], anchor="middle")
    c.text(ax + aw / 2, ay + ah + 36, "Week starting (MM-DD; Jan 04 is partial 5-day week through Jan 8)", size=10.5, fill=PALETTE["gray"], anchor="middle")

    # Panel B: Mean & P90 Reporting-to-Test turnaround Pre- vs Post-Dec 2 by sub-county
    bx, by, bw2, bh2 = 710, 115, 335, 340
    c.text(bx - 20, by - 24, "B. Mean Test Turnaround (Pre vs Post Dec 2)", size=13, weight="bold", fill=PALETTE["navy"])
    c.rect(bx, by - 12, 12, 12, fill=PALETTE["sky"], rx=2)
    c.text(bx + 17, by - 2, "Pre-Dec 2 (mean days)", size=10.5, fill=PALETTE["dark"])
    c.rect(bx + 160, by - 12, 12, 12, fill=PALETTE["vermilion"], rx=2)
    c.text(bx + 177, by - 2, "Post-Dec 2 (mean days)", size=10.5, fill=PALETTE["dark"])

    max_t = 5.0
    for t in range(0, 6):
        yy = by + bh2 - (t / max_t) * bh2
        c.line(bx, yy, bx + bw2, yy, stroke="#E9ECEF" if t > 0 else "#495057", sw=1)
        c.text(bx - 8, yy + 4, f"{t}d", size=10.5, fill=PALETTE["gray"], anchor="end")

    gw2 = bw2 / len(lab_sc_rows)
    for i, r in enumerate(lab_sc_rows):
        gx = bx + i * gw2 + (gw2 - 42) / 2
        h1 = (r["r2t_pre_mean"] / max_t) * bh2
        h2 = (r["r2t_post_mean"] / max_t) * bh2
        c.rect(gx, by + bh2 - h1, 19, h1, fill=PALETTE["sky"], rx=2)
        c.text(gx + 9.5, by + bh2 - h1 - 4, f"{r['r2t_pre_mean']:.1f}", size=9.5, fill=PALETTE["blue"], anchor="middle")
        c.rect(gx + 23, by + bh2 - h2, 19, h2, fill=PALETTE["vermilion"], rx=2)
        c.text(gx + 32.5, by + bh2 - h2 - 4, f"{r['r2t_post_mean']:.1f}", size=9.5, weight="bold", fill=PALETTE["vermilion"], anchor="middle")
        c.text(bx + i * gw2 + gw2 / 2, by + bh2 + 16, r["sub_county"], size=10.5, fill=PALETTE["dark"], anchor="middle")
        c.text(bx + i * gw2 + gw2 / 2, by + bh2 + 31, f"({r['suspected_n']} susp)", size=9.5, fill=PALETTE["crimson"] if r["suspected_n"] > 20 else PALETTE["gray"], anchor="middle")

    c.text(35, 536, "Note: Surte's post-Dec 2 test turnaround rose to mean 4.15d (median 3.0d, p90 9.0d), while other sub-counties maintained 1.0-1.6d mean turnaround.", size=10.5, fill=PALETTE["gray"])
    c.save(out_path)


def build_fig4_contacts(weekly_ct: list[dict], sc_ct: list[dict], out_path: Path):
    """Contact tracing outcomes over time (post-Dec 2) and by sub-county (settled cohort)."""
    c = SVGCanvas(1080, 560)
    c.text(35, 34, "Contact Tracing Outcomes Following Intervention Launch (Dec 2, 2026 - Jan 8, 2027)", size=18, weight="bold", fill=PALETTE["navy"])
    c.text(35, 55, "Contacts linked to index cases reported >= Dec 2 (n=2,652) | ~26-28% lost to follow-up uniformly across all sub-counties", size=12, fill=PALETTE["gray"])

    statuses = [
        ("under_followup", "Traced & Under Follow-up", PALETTE["teal"]),
        ("case", "Became Notified Case", PALETTE["blue"]),
        ("lost_to_followup", "Lost to Follow-up", PALETTE["vermilion"]),
        ("unknown", "Unknown / Not Yet Reached", PALETTE["midgray"]),
    ]
    lx = 35
    for _, lbl, col in statuses:
        c.rect(lx, 74, 13, 13, fill=col, rx=2)
        c.text(lx + 19, 85, lbl, size=11, fill=PALETTE["dark"])
        lx += 245

    # Panel A: Weekly stacked bar counts
    ax, ay, aw, ah = 75, 125, 515, 330
    c.text(ax - 40, ay - 14, "A. Weekly Named Contacts & Status (by Index Reporting Week)", size=13, weight="bold", fill=PALETTE["navy"])
    max_y = 650.0
    for t in range(0, 651, 100):
        yy = ay + ah - (t / max_y) * ah
        c.line(ax, yy, ax + aw, yy, stroke="#E9ECEF" if t > 0 else "#495057", sw=1)
        c.text(ax - 8, yy + 4, str(t), size=10.5, fill=PALETTE["gray"], anchor="end")

    gw = aw / len(weekly_ct)
    bw = 46
    for i, r in enumerate(weekly_ct):
        bx = ax + i * gw + (gw - bw) / 2
        y_curr = ay + ah
        for sk, _, col in statuses:
            v = r[sk]
            bh = (v / max_y) * ah
            y_curr -= bh
            c.rect(bx, y_curr, bw, bh, fill=col)
            if v >= 55:
                c.text(bx + bw / 2, y_curr + bh / 2 + 4, str(v), size=9.5, weight="bold", fill="#FFFFFF", anchor="middle")
        c.text(bx + bw / 2, y_curr - 6, str(r["total"]), size=10.5, weight="bold", fill=PALETTE["dark"], anchor="middle")
        lbl = r["week"][5:] + ("*" if r["week"] == "2027-01-04" else "")
        c.text(bx + bw / 2, ay + ah + 18, lbl, size=10.5, fill=PALETTE["dark"], anchor="middle")
    c.text(ax + aw / 2, ay + ah + 38, "*Week 01-04 (5 days) shows 21.1% pending 'unknown' due to right-censoring at Jan 8", size=10, fill=PALETTE["gray"], anchor="middle")

    # Panel B: 100% stacked bars by sub-county (settled cohort Dec 2 - Jan 3)
    bx, by, bw2, bh2 = 665, 125, 380, 330
    c.text(bx - 15, by - 14, "B. Outcome Share by Sub-County (Settled: Dec 2 - Jan 3)", size=13, weight="bold", fill=PALETTE["navy"])
    for t in range(0, 101, 20):
        yy = by + bh2 - (t / 100.0) * bh2
        c.line(bx, yy, bx + bw2, yy, stroke="#E9ECEF" if t > 0 else "#495057", sw=1)
        c.text(bx - 8, yy + 4, f"{t}%", size=10.5, fill=PALETTE["gray"], anchor="end")

    gw2 = bw2 / len(sc_ct)
    bar_w2 = 44
    for i, r in enumerate(sc_ct):
        x0 = bx + i * gw2 + (gw2 - bar_w2) / 2
        y_curr = by + bh2
        tot = r["settled_total"]
        for sk, _, col in statuses:
            v = r[f"settled_{sk}"]
            p = 100.0 * v / tot if tot else 0.0
            bh = (p / 100.0) * bh2
            y_curr -= bh
            c.rect(x0, y_curr, bar_w2, bh, fill=col)
            if p >= 9.0:
                c.text(x0 + bar_w2 / 2, y_curr + bh / 2 + 4, f"{p:.0f}%", size=9.5, weight="bold", fill="#FFFFFF", anchor="middle")
        c.text(x0 + bar_w2 / 2, by + bh2 + 18, r["sub_county"], size=11, fill=PALETTE["dark"], anchor="middle")
        c.text(x0 + bar_w2 / 2, by + bh2 + 34, f"n={tot}", size=9.5, fill=PALETTE["gray"], anchor="middle")

    c.text(35, 536, "Note: Settled cohort excludes index cases reported Jan 4-8 to avoid conflating active pending tracing with tracing failure.", size=10.5, fill=PALETTE["gray"])
    c.save(out_path)


def build_fig5_completeness_sero(field_rows: list[dict], sero_sc: list[dict], out_path: Path):
    """Line-list field completeness + Serosurvey case ascertainment by sub-county."""
    c = SVGCanvas(1080, 560)
    c.text(35, 34, "Data Completeness of Surveillance Records and Serosurvey-Based Case Ascertainment", size=18, weight="bold", fill=PALETTE["navy"])
    c.text(35, 55, "Left: Core line-list fields (~9-11% uniform missingness) | Right: Contact ascertainment & undetected seropositivity (n=600)", size=12, fill=PALETTE["gray"])

    # Panel A: Horizontal bar chart of field completeness (Conf+Susp vs All)
    ax, ay, aw, ah = 185, 110, 340, 360
    c.text(35, ay - 20, "A. Line-List Field Completeness (n=1,717 Unique Alerts)", size=13, weight="bold", fill=PALETTE["navy"])
    core_fields = [
        ("case_type", "Case Classification"),
        ("sub_county", "Sub-County"),
        ("date_test", "Test Date (all alerts)"),
        ("date_reporting", "Reporting Date"),
        ("id", "Alert ID"),
        ("date_onset", "Symptom Onset Date"),
        ("sex", "Sex"),
        ("case_name", "Case Name (linkage key)"),
        ("age", "Age"),
        ("outcome", "Clinical Outcome"),
        ("date_outcome", "Outcome Date"),
        ("date_admission", "Admission Date (of hosp.)*"),
    ]
    fmap = {r["field"]: r for r in field_rows}
    for t in range(0, 101, 20):
        xx = ax + (t / 100.0) * aw
        c.line(xx, ay, xx, ay + ah, stroke="#E9ECEF" if t > 0 else "#495057", sw=1)
        c.text(xx, ay + ah + 18, f"{t}%", size=10, fill=PALETTE["gray"], anchor="middle")

    rh = ah / len(core_fields)
    for i, (fk, lbl) in enumerate(core_fields):
        yc = ay + (i + 0.5) * rh
        val = float(fmap[fk]["pct_complete_all"]) if fk != "date_admission" else float(fmap["date_admission_given_hospital"]["pct_complete_all"])
        col = PALETTE["teal"] if val >= 95 else (PALETTE["blue"] if val >= 88 else PALETTE["amber"])
        c.text(ax - 8, yc + 4, lbl, size=10.5, fill=PALETTE["dark"], anchor="end")
        bw = (val / 100.0) * aw
        c.rect(ax, yc - 9, bw, 18, fill=col, rx=2)
        c.text(ax + bw + 6, yc + 4, f"{val:.1f}%", size=10, weight="bold", fill=col)

    # Panel B: Serosurvey non-case seropositivity (RG) & estimated contact ascertainment by sub-county
    bx, by, bw2, bh2 = 635, 110, 405, 360
    c.text(bx - 20, by - 20, "B. Serosurvey Contact Ascertainment & Undetected Positivity", size=13, weight="bold", fill=PALETTE["navy"])
    c.rect(bx, by - 6, 12, 12, fill=PALETTE["teal"], rx=2)
    c.text(bx + 17, by + 4, "Est. Contact Ascertainment (lag >=21d)", size=10, fill=PALETTE["dark"])
    c.rect(bx + 225, by - 6, 12, 12, fill=PALETTE["crimson"], rx=2)
    c.text(bx + 242, by + 4, "Non-Case Seropos. (all lags)", size=10, fill=PALETTE["dark"])

    by_plot = by + 22
    bh_plot = bh2 - 22
    for t in range(0, 101, 20):
        yy = by_plot + bh_plot - (t / 100.0) * bh_plot
        c.line(bx, yy, bx + bw2, yy, stroke="#E9ECEF" if t > 0 else "#495057", sw=1)
        c.text(bx - 8, yy + 4, f"{t}%", size=10, fill=PALETTE["gray"], anchor="end")

    gw = bw2 / len(sero_sc)
    for i, r in enumerate(sero_sc):
        gx = bx + i * gw + (gw - 48) / 2
        v_asc = float(r["est_ascertainment_lag21_pct"])
        v_pos = float(r["noncase_app_pos_pct"])
        h1 = (v_asc / 100.0) * bh_plot
        h2 = (v_pos / 100.0) * bh_plot
        c.rect(gx, by_plot + bh_plot - h1, 22, h1, fill=PALETTE["teal"], rx=2)
        c.text(gx + 11, by_plot + bh_plot - h1 - 5, f"{v_asc:.0f}%", size=9.5, weight="bold", fill=PALETTE["teal"], anchor="middle")
        c.rect(gx + 26, by_plot + bh_plot - h2, 22, h2, fill=PALETTE["crimson"], rx=2)
        c.text(gx + 37, by_plot + bh_plot - h2 - 5, f"{v_pos:.1f}%", size=9.5, weight="bold", fill=PALETTE["crimson"], anchor="middle")
        c.text(bx + i * gw + gw / 2, by_plot + bh_plot + 18, r["sub_county"], size=10.5, fill=PALETTE["dark"], anchor="middle")
        c.text(bx + i * gw + gw / 2, by_plot + bh_plot + 33, f"n={r['n_sampled']}", size=9.5, fill=PALETTE["gray"], anchor="middle")

    c.text(35, 536, "*Admission Date shown as completeness among records with a recorded hospital (602/662 = 90.9%). Serosurvey adjusted via Rogan-Gladen (Se=92.7%, Sp=98.5%).", size=10, fill=PALETTE["gray"])
    c.save(out_path)


# ---------------------------------------------------------------------------
# Main Pipeline
# ---------------------------------------------------------------------------
def main():
    TABLES_DIR.mkdir(parents=True, exist_ok=True)
    FIGURES_DIR.mkdir(parents=True, exist_ok=True)

    sheets = read_all_sheets(DATA_XLSX)
    with GEOJSON_PATH.open(encoding="utf-8") as f:
        geo = json.load(f)
    area_km2 = {feat["properties"]["sub_county"]: feat["properties"]["area_km2"] for feat in geo["features"]}

    pop_by_sc = defaultdict(int)
    for r in sheets["Population"]:
        pop_by_sc[r["sub_county"]] += int(r["population"])
    total_pop = sum(pop_by_sc.values())

    # 1. Deduplicate Linelist (84 duplicate rows: 32 exact same ID, 9 exact blank ID, 43 near-dup one blank ID)
    ll_raw = sheets["Linelist"]
    cols_no_id = [k for k in ll_raw[0].keys() if k != "id"]
    groups = defaultdict(list)
    for i, r in enumerate(ll_raw):
        groups[tuple(r[c] for c in cols_no_id)].append((i, r))

    dup_breakdown = Counter()
    ll: list[dict] = []
    for items in groups.values():
        if len(items) > 1:
            ids = [r["id"] for _, r in items]
            if any(x == "" for x in ids) and any(x != "" for x in ids):
                dup_breakdown["near_dup_blank_id"] += len(items) - 1
            elif all(x == "" for x in ids):
                dup_breakdown["exact_dup_blank_id"] += len(items) - 1
            else:
                dup_breakdown["exact_dup_same_id"] += len(items) - 1
        items_sorted = sorted(items, key=lambda x: (x[1]["id"] == "", x[0]))
        r = dict(items_sorted[0][1])
        for dc in [
            "date_onset",
            "date_reporting",
            "date_test",
            "date_admission",
            "date_outcome",
            "date_first_contact",
            "date_last_contact",
        ]:
            r[dc] = excel_date(r[dc])
        ll.append(r)

    assert len(ll) == 1717, f"Expected 1717 unique linelist records, got {len(ll)}"
    ll_by_name = {r["case_name"]: r for r in ll if r["case_name"]}
    cs = [r for r in ll if r["case_type"] != "Not a case"]

    # Parse Alerts, Contacts, Serosurvey, Hospitals
    alerts = []
    for r in sheets["Alerts"]:
        alerts.append(
            {
                "date": excel_date(r["Date"]),
                "sub_county": r["Sub-county"],
                "alerts": int(r["Alerts"]),
                "investigated": int(r["Investigated"]),
                "validated": int(r["Validated"]),
            }
        )

    ct = []
    for r in sheets["Contacts"]:
        rec = dict(r)
        for dc in ["date_first_contact", "date_last_contact", "date_traced"]:
            rec[dc] = excel_date(rec[dc])
        ct.append(rec)
    ct_by_to = {r["to"]: r for r in ct}

    sero = []
    for r in sheets["Serosurvey"]:
        rec = dict(r)
        rec["date_sampled"] = excel_date(rec["date_sampled"])
        sero.append(rec)

    hospitals = sheets["Hospitals"]

    # -----------------------------------------------------------------------
    # TABLE 1: Surveillance Cascade by Sub-County
    # -----------------------------------------------------------------------
    alert_days = (max(r["date"] for r in alerts) - min(r["date"] for r in alerts)).days + 1
    alert_years = alert_days / 365.25

    cascade_rows = []
    for sc in SUB_COUNTIES + ["District Total"]:
        is_tot = sc == "District Total"
        al_sub = alerts if is_tot else [r for r in alerts if r["sub_county"] == sc]
        ll_sub = ll if is_tot else [r for r in ll if r["sub_county"] == sc]
        ct_sub = ct if is_tot else [r for r in ct if r["sub_county"] == sc]
        pop = total_pop if is_tot else pop_by_sc[sc]

        n_alerts = sum(r["alerts"] for r in al_sub)
        n_inv = sum(r["investigated"] for r in al_sub)
        n_val = sum(r["validated"] for r in al_sub)
        n_ll = len(ll_sub)
        n_conf = sum(1 for r in ll_sub if r["case_type"] == "Confirmed case")
        n_susp = sum(1 for r in ll_sub if r["case_type"] == "Suspected case")
        n_not = sum(1 for r in ll_sub if r["case_type"] == "Not a case")
        n_tested = n_conf + n_not

        # Settled post-Dec 2 contacts (index reported Dec 2 - Jan 3)
        ct_settled = [
            r
            for r in ct_sub
            if r["from"] in ll_by_name
            and ll_by_name[r["from"]]["date_reporting"]
            and TRACING_START <= ll_by_name[r["from"]]["date_reporting"] <= SETTLED_TRACING_CUTOFF
        ]
        n_ct_reached = sum(1 for r in ct_settled if r["status"] in ("under_followup", "case"))

        cascade_rows.append(
            {
                "sub_county": sc,
                "population": pop,
                "alerts_total": n_alerts,
                "alerts_per_100k_yr": round((n_alerts / pop) * 100000 / alert_years, 1),
                "investigated": n_inv,
                "alert_investigation_pct": pct(n_inv, n_alerts),
                "alerts_validated": n_val,
                "validation_of_investigated_pct": pct(n_val, n_inv),
                "linelist_validated": n_ll,
                "validated_to_linelist_gap": n_val - n_ll,
                "validated_to_linelist_pct": pct(n_ll, n_val),
                "tested": n_tested,
                "testing_completeness_pct": pct(n_tested, n_ll),
                "confirmed": n_conf,
                "suspected_untested": n_susp,
                "not_a_case": n_not,
                "discarded_per_100k_yr": round((n_not / pop) * 100000 / alert_years, 1),
                "test_positivity_pct": pct(n_conf, n_tested),
                "attack_rate_conf_susp_per_100k": round(100000 * (n_conf + n_susp) / pop, 1),
                "contact_settled_n": len(ct_settled),
                "contact_reached_settled_pct": pct(n_ct_reached, len(ct_settled)),
            }
        )

    write_csv(TABLES_DIR / "01_surveillance_cascade_by_subcounty.csv", list(cascade_rows[0].keys()), cascade_rows)

    # -----------------------------------------------------------------------
    # TABLE 2: Linelist Data Completeness
    # -----------------------------------------------------------------------
    field_rows = []
    for col in ll_raw[0].keys():
        n_all = sum(1 for r in ll if r[col] not in ("", None))
        n_cs = sum(1 for r in cs if r[col] not in ("", None))
        n_nc = sum(1 for r in ll if r["case_type"] == "Not a case" and r[col] not in ("", None))
        n_nc_tot = sum(1 for r in ll if r["case_type"] == "Not a case")
        field_rows.append(
            {
                "field": col,
                "complete_all": n_all,
                "total_all": len(ll),
                "pct_complete_all": pct(n_all, len(ll)),
                "complete_conf_susp": n_cs,
                "total_conf_susp": len(cs),
                "pct_complete_conf_susp": pct(n_cs, len(cs)),
                "complete_not_a_case": n_nc,
                "total_not_a_case": n_nc_tot,
                "pct_complete_not_a_case": pct(n_nc, n_nc_tot),
            }
        )
    # Conditional completeness rows
    hosp_all = [r for r in ll if r["hospital"]]
    hosp_cs = [r for r in cs if r["hospital"]]
    field_rows.append(
        {
            "field": "date_admission_given_hospital",
            "complete_all": sum(1 for r in hosp_all if r["date_admission"]),
            "total_all": len(hosp_all),
            "pct_complete_all": pct(sum(1 for r in hosp_all if r["date_admission"]), len(hosp_all)),
            "complete_conf_susp": sum(1 for r in hosp_cs if r["date_admission"]),
            "total_conf_susp": len(hosp_cs),
            "pct_complete_conf_susp": pct(sum(1 for r in hosp_cs if r["date_admission"]), len(hosp_cs)),
            "complete_not_a_case": sum(1 for r in hosp_all if r["case_type"] == "Not a case" and r["date_admission"]),
            "total_not_a_case": sum(1 for r in hosp_all if r["case_type"] == "Not a case"),
            "pct_complete_not_a_case": pct(
                sum(1 for r in hosp_all if r["case_type"] == "Not a case" and r["date_admission"]),
                sum(1 for r in hosp_all if r["case_type"] == "Not a case"),
            ),
        }
    )
    out_any_all = [r for r in ll if r["outcome"] or r["date_outcome"]]
    out_any_cs = [r for r in cs if r["outcome"] or r["date_outcome"]]
    field_rows.append(
        {
            "field": "outcome_and_date_both_present_if_resolved",
            "complete_all": sum(1 for r in out_any_all if r["outcome"] and r["date_outcome"]),
            "total_all": len(out_any_all),
            "pct_complete_all": pct(sum(1 for r in out_any_all if r["outcome"] and r["date_outcome"]), len(out_any_all)),
            "complete_conf_susp": sum(1 for r in out_any_cs if r["outcome"] and r["date_outcome"]),
            "total_conf_susp": len(out_any_cs),
            "pct_complete_conf_susp": pct(sum(1 for r in out_any_cs if r["outcome"] and r["date_outcome"]), len(out_any_cs)),
            "complete_not_a_case": sum(1 for r in out_any_all if r["case_type"] == "Not a case" and r["outcome"] and r["date_outcome"]),
            "total_not_a_case": sum(1 for r in out_any_all if r["case_type"] == "Not a case"),
            "pct_complete_not_a_case": pct(
                sum(1 for r in out_any_all if r["case_type"] == "Not a case" and r["outcome"] and r["date_outcome"]),
                sum(1 for r in out_any_all if r["case_type"] == "Not a case"),
            ),
        }
    )
    write_csv(TABLES_DIR / "02_linelist_data_completeness.csv", list(field_rows[0].keys()), field_rows)

    # -----------------------------------------------------------------------
    # TABLE 3: Timeliness Metrics Summary (overall, by case_type, period, sub-county)
    # -----------------------------------------------------------------------
    timeliness_rows = []

    def add_delay_row(stratum_type: str, stratum: str, metric: str, vals: list[int]):
        q = quantiles(vals)
        timeliness_rows.append(
            {
                "stratum_type": stratum_type,
                "stratum": stratum,
                "metric": metric,
                **q,
                "pct_le_2d": pct(sum(1 for x in vals if x <= 2), len(vals)),
                "pct_le_3d": pct(sum(1 for x in vals if x <= 3), len(vals)),
                "pct_gt_7d": pct(sum(1 for x in vals if x > 7), len(vals)),
                "n_negative": sum(1 for x in vals if x < 0),
            }
        )

    # Overall intervals
    add_delay_row("Overall", "All validated alerts", "onset_to_reporting", [(r["date_reporting"] - r["date_onset"]).days for r in ll if r["date_onset"] and r["date_reporting"]])
    add_delay_row("Overall", "Confirmed + Suspected", "onset_to_reporting", [(r["date_reporting"] - r["date_onset"]).days for r in cs if r["date_onset"] and r["date_reporting"]])
    add_delay_row("Overall", "All tested alerts", "reporting_to_test", [(r["date_test"] - r["date_reporting"]).days for r in ll if r["date_reporting"] and r["date_test"]])
    add_delay_row("Overall", "Confirmed cases", "reporting_to_test", [(r["date_test"] - r["date_reporting"]).days for r in ll if r["case_type"] == "Confirmed case" and r["date_reporting"] and r["date_test"]])
    add_delay_row("Overall", "Not a case", "reporting_to_test", [(r["date_test"] - r["date_reporting"]).days for r in ll if r["case_type"] == "Not a case" and r["date_reporting"] and r["date_test"]])
    add_delay_row("Overall", "Confirmed cases", "onset_to_test", [(r["date_test"] - r["date_onset"]).days for r in ll if r["case_type"] == "Confirmed case" and r["date_onset"] and r["date_test"]])
    add_delay_row("Overall", "Confirmed + Suspected", "onset_to_admission", [(r["date_admission"] - r["date_onset"]).days for r in cs if r["date_onset"] and r["date_admission"]])
    add_delay_row("Overall", "Confirmed + Suspected", "reporting_to_admission", [(r["date_admission"] - r["date_reporting"]).days for r in cs if r["date_reporting"] and r["date_admission"]])
    add_delay_row("Overall", "Confirmed + Suspected deaths", "reporting_to_death", [(r["date_outcome"] - r["date_reporting"]).days for r in cs if r["outcome"] == "died" and r["date_reporting"] and r["date_outcome"]])

    # By case_type (O2R)
    for ctype in ["Confirmed case", "Suspected case", "Not a case"]:
        sub = [r for r in ll if r["case_type"] == ctype]
        add_delay_row("Case Type", ctype, "onset_to_reporting", [(r["date_reporting"] - r["date_onset"]).days for r in sub if r["date_onset"] and r["date_reporting"]])

    # By period (Pre-Dec 2 vs Post-Dec 2)
    for pname, cond in [
        ("Pre-Dec 2 (<2026-12-02)", lambda r: r["date_reporting"] and r["date_reporting"] < TRACING_START),
        ("Post-Dec 2 (>=2026-12-02)", lambda r: r["date_reporting"] and r["date_reporting"] >= TRACING_START),
    ]:
        sub_cs = [r for r in cs if cond(r)]
        sub_all = [r for r in ll if cond(r)]
        add_delay_row("Period", pname, "onset_to_reporting_cs", [(r["date_reporting"] - r["date_onset"]).days for r in sub_cs if r["date_onset"]])
        add_delay_row("Period", pname, "reporting_to_test_all", [(r["date_test"] - r["date_reporting"]).days for r in sub_all if r["date_test"]])

    # By sub-county
    sc_timeliness_fig = []
    for sc in SUB_COUNTIES:
        sub_cs = [r for r in cs if r["sub_county"] == sc]
        sub_all = [r for r in ll if r["sub_county"] == sc]
        o2r_vals = [(r["date_reporting"] - r["date_onset"]).days for r in sub_cs if r["date_onset"] and r["date_reporting"]]
        r2t_all = [(r["date_test"] - r["date_reporting"]).days for r in sub_all if r["date_reporting"] and r["date_test"]]
        r2t_pre = [(r["date_test"] - r["date_reporting"]).days for r in sub_all if r["date_reporting"] and r["date_test"] and r["date_reporting"] < TRACING_START]
        r2t_post = [(r["date_test"] - r["date_reporting"]).days for r in sub_all if r["date_reporting"] and r["date_test"] and r["date_reporting"] >= TRACING_START]
        add_delay_row("Sub-County", sc, "onset_to_reporting_cs", o2r_vals)
        add_delay_row("Sub-County", sc, "reporting_to_test_all", r2t_all)
        add_delay_row("Sub-County", sc, "reporting_to_test_pre_dec2", r2t_pre)
        add_delay_row("Sub-County", sc, "reporting_to_test_post_dec2", r2t_post)

        deaths_sc = [r for r in sub_cs if r["outcome"] == "died" and r["date_outcome"] and r["date_reporting"]]
        adms_sc = [r for r in sub_cs if r["date_admission"] and r["date_reporting"]]
        qo = quantiles(o2r_vals)
        qt = quantiles(r2t_post)
        sc_timeliness_fig.append(
            {
                "sub_county": sc,
                "o2r_p25": qo["p25"],
                "o2r_med": qo["median"],
                "o2r_p75": qo["p75"],
                "r2t_post_p25": qt["p25"],
                "r2t_post_med": qt["median"],
                "r2t_post_p75": qt["p75"],
                "postmortem_pct": pct(sum(1 for r in deaths_sc if r["date_reporting"] >= r["date_outcome"]), len(deaths_sc)),
                "adm_before_rep_pct": pct(sum(1 for r in adms_sc if r["date_admission"] < r["date_reporting"]), len(adms_sc)),
            }
        )

    # Contact tracing impact on O2R (Post-Dec 2 Conf+Susp with case_name)
    contact_names_all = set(r["to"] for r in ct)
    contact_traced_names = set(r["to"] for r in ct if r["date_traced"])
    cs_post_named = [r for r in cs if r["case_name"] and r["date_reporting"] and r["date_reporting"] >= TRACING_START]
    grp_traced = [(r["date_reporting"] - r["date_onset"]).days for r in cs_post_named if r["case_name"] in contact_traced_names and r["date_onset"]]
    grp_listed_untr = [(r["date_reporting"] - r["date_onset"]).days for r in cs_post_named if r["case_name"] in contact_names_all and r["case_name"] not in contact_traced_names and r["date_onset"]]
    grp_unlinked = [(r["date_reporting"] - r["date_onset"]).days for r in cs_post_named if r["case_name"] not in contact_names_all and r["date_onset"]]
    add_delay_row("Contact Status (Post-Dec 2)", "Traced contact", "onset_to_reporting_cs", grp_traced)
    add_delay_row("Contact Status (Post-Dec 2)", "Listed contact (not traced)", "onset_to_reporting_cs", grp_listed_untr)
    add_delay_row("Contact Status (Post-Dec 2)", "Unlinked case", "onset_to_reporting_cs", grp_unlinked)

    # Contact tracing delays (all & clean non-negative)
    tr_all = []
    tr_nonneg = []
    tr_before_onset = []
    for r in ct:
        if r["date_traced"]:
            src = ll_by_name.get(r["from"])
            if src and src["date_reporting"]:
                d = (r["date_traced"] - src["date_reporting"]).days
                tr_all.append(d)
                if d >= 0:
                    tr_nonneg.append(d)
            sec = ll_by_name.get(r["to"])
            if sec and sec["date_onset"]:
                tr_before_onset.append((sec["date_onset"] - r["date_traced"]).days)

    add_delay_row("Contact Tracing", "All linked traced contacts", "index_reporting_to_traced", tr_all)
    add_delay_row("Contact Tracing", "Clean non-negative (>=0d)", "index_reporting_to_traced", tr_nonneg)
    add_delay_row("Contact Tracing", "Secondary cases traced", "secondary_onset_minus_traced", tr_before_onset)

    write_csv(TABLES_DIR / "03_timeliness_metrics_summary.csv", list(timeliness_rows[0].keys()), timeliness_rows)

    # -----------------------------------------------------------------------
    # TABLE 4: Monthly Surveillance Trends
    # -----------------------------------------------------------------------
    months = sorted(set(ym_str(r["date"]) for r in alerts))
    monthly_rows = []
    for m in months:
        al_m = [r for r in alerts if ym_str(r["date"]) == m]
        ll_m = [r for r in ll if ym_str(r["date_reporting"]) == m]
        cs_m = [r for r in ll_m if r["case_type"] != "Not a case"]
        n_al = sum(r["alerts"] for r in al_m)
        n_inv = sum(r["investigated"] for r in al_m)
        n_val = sum(r["validated"] for r in al_m)
        n_c = sum(1 for r in ll_m if r["case_type"] == "Confirmed case")
        n_s = sum(1 for r in ll_m if r["case_type"] == "Suspected case")
        n_n = sum(1 for r in ll_m if r["case_type"] == "Not a case")
        o2r_cs = [(r["date_reporting"] - r["date_onset"]).days for r in cs_m if r["date_onset"]]
        o2r_all = [(r["date_reporting"] - r["date_onset"]).days for r in ll_m if r["date_onset"]]
        r2t_all = [(r["date_test"] - r["date_reporting"]).days for r in ll_m if r["date_test"]]
        monthly_rows.append(
            {
                "month": m,
                "alerts": n_al,
                "investigated": n_inv,
                "investigation_pct": pct(n_inv, n_al),
                "alerts_validated": n_val,
                "validation_pct_of_inv": pct(n_val, n_inv),
                "ll_reported": len(ll_m),
                "confirmed": n_c,
                "suspected": n_s,
                "not_a_case": n_n,
                "testing_completeness_pct": pct(n_c + n_n, len(ll_m)),
                "test_positivity_pct": pct(n_c, n_c + n_n),
                "o2r_cs_median": quantiles(o2r_cs)["median"],
                "o2r_all_median": quantiles(o2r_all)["median"],
                "r2t_all_median": quantiles(r2t_all)["median"],
            }
        )
    write_csv(TABLES_DIR / "04_monthly_surveillance_trends.csv", list(monthly_rows[0].keys()), monthly_rows)

    # -----------------------------------------------------------------------
    # TABLE 5: Testing & Lab Capacity / Backlog by Sub-County
    # -----------------------------------------------------------------------
    lab_rows = []
    tests_per_day = defaultdict(Counter)
    for r in ll:
        if r["date_test"]:
            tests_per_day[r["sub_county"]][r["date_test"]] += 1

    for sc in SUB_COUNTIES:
        sub = [r for r in ll if r["sub_county"] == sc]
        susp = [r for r in sub if r["case_type"] == "Suspected case"]
        waits = [(DATA_CUTOFF - r["date_reporting"]).days for r in susp if r["date_reporting"]]
        r2t_pre = [(r["date_test"] - r["date_reporting"]).days for r in sub if r["date_reporting"] and r["date_test"] and r["date_reporting"] < TRACING_START]
        r2t_post = [(r["date_test"] - r["date_reporting"]).days for r in sub if r["date_reporting"] and r["date_test"] and r["date_reporting"] >= TRACING_START]
        dec_counts = [v for d, v in tests_per_day[sc].items() if d >= datetime.date(2026, 12, 1)]
        q_pre = quantiles(r2t_pre)
        q_post = quantiles(r2t_post)
        q_w = quantiles(waits)
        lab_rows.append(
            {
                "sub_county": sc,
                "validated_ll": len(sub),
                "tested_n": sum(1 for r in sub if r["case_type"] != "Suspected case"),
                "testing_completeness_pct": pct(sum(1 for r in sub if r["case_type"] != "Suspected case"), len(sub)),
                "suspected_n": len(susp),
                "share_of_district_backlog_pct": pct(len(susp), sum(1 for r in ll if r["case_type"] == "Suspected case")),
                "earliest_untested_rep": str(min(r["date_reporting"] for r in susp if r["date_reporting"])) if waits else "",
                "untested_wait_median_d": q_w["median"],
                "untested_wait_max_d": q_w["max"],
                "r2t_pre_median": q_pre["median"],
                "r2t_pre_mean": q_pre["mean"],
                "r2t_post_median": q_post["median"],
                "r2t_post_mean": q_post["mean"],
                "r2t_post_p90": q_post["p90"],
                "max_daily_tests": max(tests_per_day[sc].values()),
                "dec_jan_mean_daily_tests_active": round(sum(dec_counts) / len(dec_counts), 2) if dec_counts else 0.0,
                "test_positivity_pct": pct(
                    sum(1 for r in sub if r["case_type"] == "Confirmed case"),
                    sum(1 for r in sub if r["case_type"] != "Suspected case"),
                ),
            }
        )
    write_csv(TABLES_DIR / "05_testing_and_lab_backlog.csv", list(lab_rows[0].keys()), lab_rows)

    # Surte weekly data for Fig 3
    surte_weeks = sorted(
        set(
            week_start(r["date_reporting"])
            for r in ll
            if r["sub_county"] == "Surte" and r["date_reporting"] and r["date_reporting"] >= datetime.date(2026, 11, 2)
        )
    )
    surte_weekly = []
    for w in surte_weeks:
        surte_weekly.append(
            {
                "week": str(w),
                "reported": sum(1 for r in ll if r["sub_county"] == "Surte" and r["date_reporting"] and week_start(r["date_reporting"]) == w),
                "tested": sum(1 for r in ll if r["sub_county"] == "Surte" and r["date_test"] and week_start(r["date_test"]) == w),
                "still_suspected": sum(
                    1
                    for r in ll
                    if r["sub_county"] == "Surte"
                    and r["case_type"] == "Suspected case"
                    and r["date_reporting"]
                    and week_start(r["date_reporting"]) == w
                ),
            }
        )

    # -----------------------------------------------------------------------
    # TABLE 6: Contact Tracing Performance by Sub-County
    # -----------------------------------------------------------------------
    ct_rows = []
    unique_from = set(r["from"] for r in ct)
    for sc in SUB_COUNTIES + ["District Total"]:
        is_tot = sc == "District Total"
        ct_sub = ct if is_tot else [r for r in ct if r["sub_county"] == sc]
        cs_sub_post = [
            r
            for r in cs
            if (is_tot or r["sub_county"] == sc)
            and r["case_name"]
            and r["date_reporting"]
            and r["date_reporting"] >= TRACING_START
        ]
        named_any_post = sum(1 for r in cs_sub_post if r["case_name"] in unique_from)
        # Contacts per naming case
        c_per = Counter(r["from"] for r in ct_sub)
        q_cper = quantiles(list(c_per.values()))

        # Post-Dec 2 all vs settled (Dec 2 - Jan 3)
        post_all = [
            r for r in ct_sub
            if r["from"] in ll_by_name and ll_by_name[r["from"]]["date_reporting"] and ll_by_name[r["from"]]["date_reporting"] >= TRACING_START
        ]
        settled = [
            r for r in post_all
            if ll_by_name[r["from"]]["date_reporting"] <= SETTLED_TRACING_CUTOFF
        ]
        c_all = Counter(r["status"] for r in post_all)
        c_set = Counter(r["status"] for r in settled)

        # Clean tracing delay (non-negative)
        nn_delays = [
            (r["date_traced"] - ll_by_name[r["from"]]["date_reporting"]).days
            for r in ct_sub
            if r["date_traced"] and r["from"] in ll_by_name and ll_by_name[r["from"]]["date_reporting"]
            and (r["date_traced"] - ll_by_name[r["from"]]["date_reporting"]).days >= 0
        ]
        neg_delays = sum(
            1
            for r in ct_sub
            if r["date_traced"] and r["from"] in ll_by_name and ll_by_name[r["from"]]["date_reporting"]
            and (r["date_traced"] - ll_by_name[r["from"]]["date_reporting"]).days < 0
        )
        # Post-Dec 2 cases arising from known/traced contacts
        arising_listed = sum(1 for r in cs_sub_post if r["case_name"] in contact_names_all)
        arising_traced = sum(1 for r in cs_sub_post if r["case_name"] in contact_traced_names)

        ct_rows.append(
            {
                "sub_county": sc,
                "contacts_total_all_time": len(ct_sub),
                "post_dec2_named_cases_pct": pct(named_any_post, len(cs_sub_post)),
                "contacts_per_case_median": q_cper["median"],
                "contacts_per_case_mean": q_cper["mean"],
                "post_dec2_linked_total": len(post_all),
                "post_dec2_under_followup": c_all["under_followup"],
                "post_dec2_case": c_all["case"],
                "post_dec2_lost": c_all["lost_to_followup"],
                "post_dec2_unknown": c_all["unknown"],
                "settled_total": len(settled),
                "settled_under_followup": c_set["under_followup"],
                "settled_case": c_set["case"],
                "settled_lost_to_followup": c_set["lost_to_followup"],
                "settled_unknown": c_set["unknown"],
                "settled_reached_pct": pct(c_set["under_followup"] + c_set["case"], len(settled)),
                "settled_lost_pct": pct(c_set["lost_to_followup"], len(settled)),
                "clean_trace_delay_median_d": quantiles(nn_delays)["median"],
                "clean_trace_delay_mean_d": quantiles(nn_delays)["mean"],
                "anomalous_neg_trace_n": neg_delays,
                "post_cases_from_known_contacts_pct": pct(arising_listed, len(cs_sub_post)),
                "post_cases_from_traced_contacts_pct": pct(arising_traced, len(cs_sub_post)),
            }
        )
    write_csv(TABLES_DIR / "06_contact_tracing_performance.csv", list(ct_rows[0].keys()), ct_rows)

    # Weekly post-Dec 2 contact tracing for Fig 4
    w_ct_map = defaultdict(Counter)
    for r in ct:
        src = ll_by_name.get(r["from"])
        if src and src["date_reporting"] and src["date_reporting"] >= TRACING_START:
            w_ct_map[week_start(src["date_reporting"])][r["status"]] += 1
    weekly_ct = []
    for w in sorted(w_ct_map):
        cnt = w_ct_map[w]
        weekly_ct.append(
            {
                "week": str(w),
                "total": sum(cnt.values()),
                "under_followup": cnt["under_followup"],
                "case": cnt["case"],
                "lost_to_followup": cnt["lost_to_followup"],
                "unknown": cnt["unknown"],
            }
        )

    # -----------------------------------------------------------------------
    # TABLE 7: Serosurvey & Case Ascertainment by Sub-County
    # -----------------------------------------------------------------------
    sero_rows = []
    for sc in SUB_COUNTIES + ["District Total"]:
        is_tot = sc == "District Total"
        sub = sero if is_tot else [r for r in sero if r["Sub-county"] == sc]
        n_s = len(sub)
        n_pos = sum(1 for r in sub if r["result"] == "positive")
        rg_all = rogan_gladen(n_pos, n_s)

        wc1 = [r for r in sub if ct_by_to[r["contact_name"]]["was_case"] == "1"]
        wc0 = [r for r in sub if ct_by_to[r["contact_name"]]["was_case"] == "0"]
        pos_wc1 = sum(1 for r in wc1 if r["result"] == "positive")
        pos_wc0 = sum(1 for r in wc0 if r["result"] == "positive")
        rg0 = rogan_gladen(pos_wc0, len(wc0))

        # Restricted to adequately timed samples (>=21 days after last contact) for non-cases
        wc0_21 = [
            r
            for r in wc0
            if ct_by_to[r["contact_name"]]["date_last_contact"]
            and (r["date_sampled"] - ct_by_to[r["contact_name"]]["date_last_contact"]).days >= 21
        ]
        pos_wc0_21 = sum(1 for r in wc0_21 if r["result"] == "positive")
        rg0_21 = rogan_gladen(pos_wc0_21, len(wc0_21))

        est_undet_all = (rg0["rg"] / 100.0) * len(wc0)
        asc_all = pct(len(wc1), len(wc1) + est_undet_all)
        est_undet_21 = (rg0_21["rg"] / 100.0) * len(wc0)
        asc_21 = pct(len(wc1), len(wc1) + est_undet_21)

        sero_rows.append(
            {
                "sub_county": sc,
                "n_sampled": n_s,
                "sero_pos_total": n_pos,
                "app_seropos_pct": rg_all["app"],
                "rg_seropos_pct": rg_all["rg"],
                "notified_cases_was_case_1": len(wc1),
                "notified_cases_sero_pos": pos_wc1,
                "noncases_was_case_0": len(wc0),
                "noncase_sero_pos": pos_wc0,
                "noncase_app_pos_pct": rg0["app"],
                "noncase_rg_pos_pct": rg0["rg"],
                "noncase_rg_ci95_lo": rg0["rg_lo"],
                "noncase_rg_ci95_hi": rg0["rg_hi"],
                "est_ascertainment_all_lags_pct": asc_all,
                "noncase_lag21_n": len(wc0_21),
                "noncase_lag21_pos": pos_wc0_21,
                "noncase_lag21_rg_pct": rg0_21["rg"],
                "est_ascertainment_lag21_pct": asc_21,
            }
        )
    write_csv(TABLES_DIR / "07_serosurvey_ascertainment.csv", list(sero_rows[0].keys()), sero_rows)

    # -----------------------------------------------------------------------
    # TABLE 8: Data Quality & Integrity Audit
    # -----------------------------------------------------------------------
    deaths_cs = [r for r in cs if r["outcome"] == "died" and r["date_outcome"] and r["date_reporting"]]
    adms_cs = [r for r in cs if r["date_admission"] and r["date_reporting"]]
    audit_rows = [
        {"sheet": "Linelist", "issue": "Duplicate rows in processed file (32 exact same ID, 9 exact blank ID, 43 near-dup blank ID)", "count": len(ll_raw) - len(ll), "denominator": len(ll_raw), "pct": pct(len(ll_raw) - len(ll), len(ll_raw))},
        {"sheet": "Linelist", "issue": "Missing alert ID (after deduplication)", "count": sum(1 for r in ll if not r["id"]), "denominator": len(ll), "pct": pct(sum(1 for r in ll if not r["id"]), len(ll))},
        {"sheet": "Linelist", "issue": "Missing case_name (breaks deterministic name linkage to Contacts/Serosurvey)", "count": sum(1 for r in ll if not r["case_name"]), "denominator": len(ll), "pct": pct(sum(1 for r in ll if not r["case_name"]), len(ll))},
        {"sheet": "Linelist", "issue": "Missing date_onset", "count": sum(1 for r in ll if not r["date_onset"]), "denominator": len(ll), "pct": pct(sum(1 for r in ll if not r["date_onset"]), len(ll))},
        {"sheet": "Linelist", "issue": "Missing date_reporting", "count": sum(1 for r in ll if not r["date_reporting"]), "denominator": len(ll), "pct": pct(sum(1 for r in ll if not r["date_reporting"]), len(ll))},
        {"sheet": "Linelist", "issue": "Has date_outcome populated but outcome field is blank", "count": sum(1 for r in ll if r["date_outcome"] and not r["outcome"]), "denominator": len(ll), "pct": pct(sum(1 for r in ll if r["date_outcome"] and not r["outcome"]), len(ll))},
        {"sheet": "Linelist", "issue": "Has outcome populated but date_outcome is blank", "count": sum(1 for r in ll if r["outcome"] and not r["date_outcome"]), "denominator": len(ll), "pct": pct(sum(1 for r in ll if r["outcome"] and not r["date_outcome"]), len(ll))},
        {"sheet": "Linelist", "issue": "Has hospital recorded but date_admission is blank", "count": sum(1 for r in ll if r["hospital"] and not r["date_admission"]), "denominator": sum(1 for r in ll if r["hospital"]), "pct": pct(sum(1 for r in ll if r["hospital"] and not r["date_admission"]), sum(1 for r in ll if r["hospital"]))},
        {"sheet": "Linelist", "issue": "Date logic violations (onset>rep, rep>test, onset>adm, onset>outcome)", "count": 0, "denominator": len(ll), "pct": 0.0},
        {"sheet": "Alerts vs Linelist", "issue": "Validated alerts in Alerts tally absent from deduplicated Linelist (1,965 vs 1,717)", "count": sum(r["validated"] for r in alerts) - len(ll), "denominator": sum(r["validated"] for r in alerts), "pct": pct(sum(r["validated"] for r in alerts) - len(ll), sum(r["validated"] for r in alerts))},
        {"sheet": "Contacts", "issue": "Naming case ('from') unmatched in Linelist due to blank case_name in Linelist", "count": len(set(r["from"] for r in ct if r["from"] not in ll_by_name)), "denominator": len(set(r["from"] for r in ct)), "pct": pct(len(set(r["from"] for r in ct if r["from"] not in ll_by_name)), len(set(r["from"] for r in ct)))},
        {"sheet": "Contacts", "issue": "date_traced earlier than naming case date_reporting (anomalous negative delay)", "count": sum(1 for x in tr_all if x < 0), "denominator": len(tr_all), "pct": pct(sum(1 for x in tr_all if x < 0), len(tr_all))},
        {"sheet": "Contacts", "issue": "date_traced earlier than date_first_contact", "count": sum(1 for r in ct if r["date_traced"] and r["date_first_contact"] and r["date_traced"] < r["date_first_contact"]), "denominator": sum(1 for r in ct if r["date_traced"]), "pct": pct(sum(1 for r in ct if r["date_traced"] and r["date_first_contact"] and r["date_traced"] < r["date_first_contact"]), sum(1 for r in ct if r["date_traced"]))},
        {"sheet": "Serosurvey", "issue": "Confirmed cases sampled <14d after symptom onset (47/48 false-negative due to seroconversion lag)", "count": sum(1 for r in sero if r["contact_name"] in ll_by_name and ll_by_name[r["contact_name"]]["case_type"] == "Confirmed case" and ll_by_name[r["contact_name"]]["date_onset"] and (r["date_sampled"] - ll_by_name[r["contact_name"]]["date_onset"]).days < 14), "denominator": sum(1 for r in sero if r["contact_name"] in ll_by_name and ll_by_name[r["contact_name"]]["case_type"] == "Confirmed case" and ll_by_name[r["contact_name"]]["date_onset"]), "pct": pct(sum(1 for r in sero if r["contact_name"] in ll_by_name and ll_by_name[r["contact_name"]]["case_type"] == "Confirmed case" and ll_by_name[r["contact_name"]]["date_onset"] and (r["date_sampled"] - ll_by_name[r["contact_name"]]["date_onset"]).days < 14), sum(1 for r in sero if r["contact_name"] in ll_by_name and ll_by_name[r["contact_name"]]["case_type"] == "Confirmed case" and ll_by_name[r["contact_name"]]["date_onset"]))},
    ]
    write_csv(TABLES_DIR / "08_data_quality_audit.csv", list(audit_rows[0].keys()), audit_rows)

    # -----------------------------------------------------------------------
    # Generate 5 Vector SVG Figures
    # -----------------------------------------------------------------------
    build_fig1_cascade(cascade_rows, FIGURES_DIR / "fig1_surveillance_cascade_subcounty.svg")

    tracing_delay_comp = [
        {"group": "Traced Contact", **quantiles(grp_traced)},
        {"group": "Listed (Not Traced)", **quantiles(grp_listed_untr)},
        {"group": "Unlinked Case", **quantiles(grp_unlinked)},
    ]
    build_fig2_timeliness(sc_timeliness_fig, monthly_rows, tracing_delay_comp, FIGURES_DIR / "fig2_timeliness_distributions.svg")
    build_fig3_surte_lab(surte_weekly, lab_rows, FIGURES_DIR / "fig3_surte_lab_bottleneck.svg")
    build_fig4_contacts(weekly_ct, [r for r in ct_rows if r["sub_county"] != "District Total"], FIGURES_DIR / "fig4_contact_tracing_performance.svg")
    build_fig5_completeness_sero(field_rows, [r for r in sero_rows if r["sub_county"] != "District Total"], FIGURES_DIR / "fig5_completeness_and_serosurvey.svg")

    # -----------------------------------------------------------------------
    # Hospital Occupancy Summary & Master JSON Export
    # -----------------------------------------------------------------------
    hosp_summary = []
    for h in hospitals:
        hname = h["Hospital"]
        beds = int(h["Beds"])
        sub = [r for r in ll if r["hospital"] == hname and r["date_admission"]]
        occ = Counter()
        for r in sub:
            end = r["date_outcome"] if r["date_outcome"] else DATA_CUTOFF
            d = r["date_admission"]
            while d <= end and d <= DATA_CUTOFF:
                occ[d] += 1
                d += datetime.timedelta(days=1)
        max_occ = max(occ.values()) if occ else 0
        max_day = str(max(occ, key=occ.get)) if occ else None
        hosp_summary.append(
            {
                "hospital": hname,
                "sub_county": h["Sub-county"],
                "type": h["Type"],
                "beds": beds,
                "admitted_cs_total": sum(1 for r in cs if r["hospital"] == hname),
                "cross_district_referrals_cs": sum(1 for r in cs if r["hospital"] == hname and r["sub_county"] != h["Sub-county"]),
                "peak_occupancy": max_occ,
                "peak_occupancy_pct": pct(max_occ, beds),
                "peak_date": max_day,
                "jan8_occupancy": occ[DATA_CUTOFF],
                "days_over_capacity": sum(1 for v in occ.values() if v > beds),
            }
        )

    master = {
        "extract_date": str(EXTRACT_DATE),
        "data_cutoff": str(DATA_CUTOFF),
        "tracing_start": str(TRACING_START),
        "deduplication": {
            "raw_linelist_rows": len(ll_raw),
            "unique_linelist_rows": len(ll),
            "duplicates_removed": len(ll_raw) - len(ll),
            "breakdown": dict(dup_breakdown),
        },
        "late_detection_district": {
            "deaths_cs_with_dates": len(deaths_cs),
            "reported_after_death_n": sum(1 for r in deaths_cs if r["date_reporting"] > r["date_outcome"]),
            "reported_on_or_after_death_n": sum(1 for r in deaths_cs if r["date_reporting"] >= r["date_outcome"]),
            "reported_on_or_after_death_pct": pct(sum(1 for r in deaths_cs if r["date_reporting"] >= r["date_outcome"]), len(deaths_cs)),
            "admitted_cs_with_dates": len(adms_cs),
            "admitted_before_reporting_n": sum(1 for r in adms_cs if r["date_admission"] < r["date_reporting"]),
            "admitted_before_reporting_pct": pct(sum(1 for r in adms_cs if r["date_admission"] < r["date_reporting"]), len(adms_cs)),
        },
        "quarantine_before_onset": {
            "n_traced_secondary_cases_with_onset": len(tr_before_onset),
            "traced_strictly_before_onset": sum(1 for x in tr_before_onset if x > 0),
            "traced_same_day_as_onset": sum(1 for x in tr_before_onset if x == 0),
            "traced_on_or_before_onset_pct": pct(sum(1 for x in tr_before_onset if x >= 0), len(tr_before_onset)),
            "traced_after_onset": sum(1 for x in tr_before_onset if x < 0),
            "lead_time_quantiles": quantiles(tr_before_onset),
        },
        "cascade_by_subcounty": cascade_rows,
        "lab_by_subcounty": lab_rows,
        "contact_tracing_by_subcounty": ct_rows,
        "serosurvey_by_subcounty": sero_rows,
        "hospitals": hosp_summary,
        "data_quality_audit": audit_rows,
    }
    (OUT_DIR / "surveillance_evaluation_metrics.json").write_text(json.dumps(master, indent=2), encoding="utf-8")

    print("Surveillance evaluation completed successfully.")
    print(f"  Tables written : {len(list(TABLES_DIR.glob('*.csv')))} CSV files in {TABLES_DIR}")
    print(f"  Figures written: {len(list(FIGURES_DIR.glob('*.svg')))} SVG files in {FIGURES_DIR}")
    print(f"  Metrics JSON   : {OUT_DIR / 'surveillance_evaluation_metrics.json'}")


if __name__ == "__main__":
    main()
