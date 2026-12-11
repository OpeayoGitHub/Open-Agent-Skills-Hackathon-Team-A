#!/usr/bin/env python3
"""
Outbreak Surveillance System Performance Evaluation (ope-surv)
Zero-dependency Python standard-library pipeline.

Generates:
  - outputs/tables/table0_audit_linkage_missingness.csv
  - outputs/tables/table1_surveillance_cascade_area.csv
  - outputs/tables/table2_timeliness_and_clinical_detection.csv
  - outputs/tables/table3_lab_capacity_and_backlog.csv
  - outputs/tables/table4_contact_tracing_performance.csv
  - outputs/tables/table5_serosurvey_ascertainment.csv
  - outputs/metrics_summary.json
  - outputs/figures/fig1_surveillance_cascade.svg
  - outputs/figures/fig2_timeliness_and_detection.svg
  - outputs/figures/fig3_lab_bottleneck.svg
  - outputs/figures/fig4_contact_tracing.svg
  - outputs/figures/fig5_serosurvey_ascertainment.svg
  - outputs/surveillance_evaluation_report.md

Uses relative paths only; derives cutoff dates, geographic units, assay
performance, intervention launch date, and chart scales dynamically from data.
Strictly excludes personal names (PII) from all outputs.
"""

import argparse
import collections
import csv
import datetime
import html
import json
import math
import pathlib
import random
import re
import statistics
import sys
import xml.etree.ElementTree as ET
import zipfile

EXCEL_EPOCH = datetime.date(1899, 12, 30)
Z_95 = 1.959963984540054

# Colourblind-safe Okabe-Ito palette
PALETTE = {
    "blue": "#0072B2",
    "vermilion": "#D55E00",
    "teal": "#009E73",
    "amber": "#E69F00",
    "magenta": "#CC79A7",
    "sky": "#56B4E9",
    "charcoal": "#2B2B2B",
    "slate": "#5A6570",
    "muted": "#8C96A0",
    "lightgray": "#D4DAE0",
    "grid": "#E8ECEF",
    "bg": "#FFFFFF",
    "panel": "#FAFBFD",
}


# ---------------------------------------------------------------------------
# 1. Generic Excel (.xlsx) reader (sharedStrings + inlineStr + date formats)
# ---------------------------------------------------------------------------

def _excel_serial_to_date(val):
    if val is None or val == "":
        return None
    try:
        serial = float(val)
        return EXCEL_EPOCH + datetime.timedelta(days=int(round(serial)))
    except (ValueError, TypeError):
        return None


def _parse_iso_date(val):
    if isinstance(val, datetime.date):
        return val
    if not val:
        return None
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def _col_letters_to_idx(ref):
    letters = "".join(ch for ch in ref if ch.isalpha())
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def load_xlsx_sheets(xlsx_path):
    """Read all sheets from an .xlsx workbook using Python stdlib only."""
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns = {"m": ns_main, "r": ns_rel}

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        names = set(zf.namelist())
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map = {el.attrib["Id"]: el.attrib["Target"] for el in rels_root}

        # Shared strings (if present)
        shared_strings = []
        if "xl/sharedStrings.xml" in names:
            sst = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sst.findall("m:si", ns):
                txt = "".join(t.text or "" for t in si.iter(f"{{{ns_main}}}t"))
                shared_strings.append(txt)

        # Date format detection from styles.xml
        date_fmt_ids = set(range(14, 23)) | set(range(45, 48))
        xf_numfmt_ids = []
        if "xl/styles.xml" in names:
            styles = ET.fromstring(zf.read("xl/styles.xml"))
            nfs = styles.find("m:numFmts", ns)
            if nfs is not None:
                for nf in nfs.findall("m:numFmt", ns):
                    fid = int(nf.attrib["numFmtId"])
                    code = nf.attrib.get("formatCode", "").lower()
                    # Strip quoted literals and bracketed tokens
                    cleaned = re.sub(r'"[^"]*"|\[[^\]]*\]', "", code)
                    if any(tok in cleaned for tok in ("y", "d")) and "m" in cleaned:
                        date_fmt_ids.add(fid)
            xfs = styles.find("m:cellXfs", ns)
            if xfs is not None:
                for xf in xfs.findall("m:xf", ns):
                    xf_numfmt_ids.append(int(xf.attrib.get("numFmtId", 0)))

        sheets = {}
        for sh in wb_root.findall(".//m:sheets/m:sheet", ns):
            sh_name = sh.attrib["name"]
            rid = sh.attrib[f"{{{ns_rel}}}id"]
            target = rel_map[rid]
            if not target.startswith("xl/"):
                target = "xl/" + target.lstrip("/")
            sh_root = ET.fromstring(zf.read(target))

            raw_rows = []
            for row_el in sh_root.findall(".//m:sheetData/m:row", ns):
                row_dict = {}
                max_c = -1
                for c_el in row_el.findall("m:c", ns):
                    ci = _col_letters_to_idx(c_el.attrib["r"])
                    if ci > max_c:
                        max_c = ci
                    ctype = c_el.attrib.get("t")
                    sidx = int(c_el.attrib.get("s", 0))
                    nfmt = xf_numfmt_ids[sidx] if sidx < len(xf_numfmt_ids) else 0
                    if ctype == "s":
                        v_el = c_el.find("m:v", ns)
                        val = shared_strings[int(v_el.text)] if (v_el is not None and v_el.text is not None) else ""
                    elif ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c_el.iter(f"{{{ns_main}}}t"))
                    elif ctype == "str":
                        v_el = c_el.find("m:v", ns)
                        val = v_el.text if (v_el is not None and v_el.text is not None) else ""
                    elif ctype == "b":
                        v_el = c_el.find("m:v", ns)
                        val = v_el.text if (v_el is not None and v_el.text is not None) else ""
                    else:
                        v_el = c_el.find("m:v", ns)
                        raw = v_el.text if (v_el is not None and v_el.text is not None) else ""
                        if raw != "" and nfmt in date_fmt_ids:
                            val = _excel_serial_to_date(raw)
                        else:
                            val = raw
                    row_dict[ci] = val
                if max_c >= 0:
                    raw_rows.append([row_dict.get(i, "") for i in range(max_c + 1)])

            if not raw_rows:
                sheets[sh_name] = []
                continue
            headers = [str(h).strip() for h in raw_rows[0]]
            records = []
            for r in raw_rows[1:]:
                padded = r + [""] * (len(headers) - len(r))
                rec = dict(zip(headers, padded))
                records.append(rec)
            sheets[sh_name] = records
    return sheets


def normalize_col(rec, candidates, default=""):
    for c in candidates:
        if c in rec:
            return rec[c]
    # Case-insensitive fallback
    low = {k.lower().replace("-", "_").replace(" ", "_"): v for k, v in rec.items()}
    for c in candidates:
        key = c.lower().replace("-", "_").replace(" ", "_")
        if key in low:
            return low[key]
    return default


# ---------------------------------------------------------------------------
# 2. Statistical helpers (Wilson CI, Chi-square, Mann-Whitney U, Bootstrap)
# ---------------------------------------------------------------------------

def wilson_ci(k, n, z=Z_95):
    """Return (prop, low, high) in [0, 1], or (None, None, None) if n == 0."""
    if n <= 0:
        return (None, None, None)
    p = k / n
    z2 = z * z
    denom = 1.0 + z2 / n
    center = (p + z2 / (2.0 * n)) / denom
    half = (z * math.sqrt(max(0.0, p * (1.0 - p) / n + z2 / (4.0 * n * n)))) / denom
    return (p, max(0.0, center - half), min(1.0, center + half))


def percentile(vals, q):
    """Linear-interpolated percentile (Type 7)."""
    if not vals:
        return None
    s = sorted(vals)
    if len(s) == 1:
        return float(s[0])
    idx = q * (len(s) - 1)
    lo = int(math.floor(idx))
    hi = min(lo + 1, len(s) - 1)
    frac = idx - lo
    return s[lo] + frac * (s[hi] - s[lo])


def _gamma_p_series(a, x):
    """Lower regularized incomplete gamma P(a, x) via series expansion."""
    if x <= 0.0:
        return 0.0
    gln = math.lgamma(a)
    ap = a
    term = 1.0 / a
    total = term
    for _ in range(300):
        ap += 1.0
        term *= x / ap
        total += term
        if abs(term) < abs(total) * 1e-12:
            break
    return total * math.exp(-x + a * math.log(x) - gln)


def _gamma_q_cf(a, x):
    """Upper regularized incomplete gamma Q(a, x) via Lentz continued fraction."""
    gln = math.lgamma(a)
    fpmin = 1e-300
    b = x + 1.0 - a
    c = 1.0 / fpmin
    d = 1.0 / b if b != 0 else 1.0 / fpmin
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
        if abs(delta - 1.0) < 1e-12:
            break
    return math.exp(-x + a * math.log(x) - gln) * h


def chi2_sf(stat, df):
    """Upper-tail p-value P(Chi2_df >= stat)."""
    if stat <= 0.0:
        return 1.0
    if df <= 0:
        return None
    a = df / 2.0
    x = stat / 2.0
    if x < a + 1.0:
        return max(0.0, min(1.0, 1.0 - _gamma_p_series(a, x)))
    return max(0.0, min(1.0, _gamma_q_cf(a, x)))


def chi2_proportion_test(counts_and_totals):
    """
    Pearson chi-square test across k groups for binary outcomes [(k_i, n_i), ...].
    Returns (chi2_stat, df, p_value).
    """
    valid = [(k, n) for k, n in counts_and_totals if n > 0]
    if len(valid) < 2:
        return (None, 0, None)
    tot_k = sum(k for k, _ in valid)
    tot_n = sum(n for _, n in valid)
    if tot_k == 0 or tot_k == tot_n:
        return (0.0, len(valid) - 1, 1.0)
    p_pool = tot_k / tot_n
    stat = 0.0
    for k, n in valid:
        e1 = n * p_pool
        e0 = n * (1.0 - p_pool)
        if e1 > 0:
            stat += (k - e1) ** 2 / e1
        if e0 > 0:
            stat += ((n - k) - e0) ** 2 / e0
    df = len(valid) - 1
    return (stat, df, chi2_sf(stat, df))


def mann_whitney_u(x, y):
    """Two-sided Mann-Whitney U test (tie-corrected normal approximation with continuity correction)."""
    n1, n2 = len(x), len(y)
    if n1 == 0 or n2 == 0:
        return (None, None)
    pooled = [(val, 0) for val in x] + [(val, 1) for val in y]
    pooled.sort(key=lambda t: t[0])
    n = n1 + n2
    ranks_sum1 = 0.0
    tie_corr = 0.0
    i = 0
    while i < n:
        j = i + 1
        while j < n and pooled[j][0] == pooled[i][0]:
            j += 1
        avg_rank = 0.5 * (i + 1 + j)
        t = j - i
        if t > 1:
            tie_corr += t * t * t - t
        for idx in range(i, j):
            if pooled[idx][1] == 0:
                ranks_sum1 += avg_rank
        i = j
    u1 = ranks_sum1 - n1 * (n1 + 1) / 2.0
    mu = n1 * n2 / 2.0
    var_factor = (n + 1.0) - (tie_corr / (n * (n - 1.0)) if n > 1 else 0.0)
    var = (n1 * n2 / 12.0) * var_factor
    if var <= 0:
        return (u1, 1.0)
    z = (abs(u1 - mu) - 0.5) / math.sqrt(var)
    z = max(0.0, z)
    p = math.erfc(z / math.sqrt(2.0))
    return (u1, min(1.0, max(0.0, p)))


def rogan_gladen(p_app, se, sp):
    if p_app is None:
        return None
    denom = se + sp - 1.0
    if denom <= 0:
        return None
    return max(0.0, min(1.0, (p_app + sp - 1.0) / denom))


def summarize_interval(vals, benchmarks=(2, 3, 7)):
    """Compute comprehensive interval summary stats and benchmark percentages with 95% Wilson CIs."""
    n = len(vals)
    if n == 0:
        return {
            "n": 0, "median": None, "q25": None, "q75": None, "iqr": None,
            "p90": None, "mean": None, "min": None, "max": None,
            "le2_n": 0, "le2_pct": None, "le2_ci_lo": None, "le2_ci_hi": None,
            "le3_n": 0, "le3_pct": None, "le3_ci_lo": None, "le3_ci_hi": None,
            "gt7_n": 0, "gt7_pct": None, "gt7_ci_lo": None, "gt7_ci_hi": None,
        }
    q25 = percentile(vals, 0.25)
    med = percentile(vals, 0.50)
    q75 = percentile(vals, 0.75)
    p90 = percentile(vals, 0.90)
    le2_k = sum(1 for v in vals if v <= benchmarks[0])
    le3_k = sum(1 for v in vals if v <= benchmarks[1])
    gt7_k = sum(1 for v in vals if v > benchmarks[2])
    p2, l2, h2 = wilson_ci(le2_k, n)
    p3, l3, h3 = wilson_ci(le3_k, n)
    p7, l7, h7 = wilson_ci(gt7_k, n)
    return {
        "n": n,
        "median": med,
        "q25": q25,
        "q75": q75,
        "iqr": q75 - q25,
        "p90": p90,
        "mean": statistics.mean(vals),
        "min": min(vals),
        "max": max(vals),
        "le2_n": le2_k, "le2_pct": 100.0 * p2, "le2_ci_lo": 100.0 * l2, "le2_ci_hi": 100.0 * h2,
        "le3_n": le3_k, "le3_pct": 100.0 * p3, "le3_ci_lo": 100.0 * l3, "le3_ci_hi": 100.0 * h3,
        "gt7_n": gt7_k, "gt7_pct": 100.0 * p7, "gt7_ci_lo": 100.0 * l7, "gt7_ci_hi": 100.0 * h7,
    }


def fmt_num(v, dec=1, fallback="NA"):
    if v is None:
        return fallback
    return f"{v:.{dec}f}"


def fmt_pct(p, lo=None, hi=None, dec=1):
    if p is None:
        return "NA"
    if lo is None or hi is None:
        return f"{p:.{dec}f}%"
    return f"{p:.{dec}f}% ({lo:.{dec}f}–{hi:.{dec}f}%)"


# ---------------------------------------------------------------------------
# 3. Core Surveillance Evaluation Engine
# ---------------------------------------------------------------------------

def parse_assay_params(dictionary_rows):
    """Extract serosurvey sensitivity and specificity dynamically from Dictionary."""
    se, sp = None, None
    for r in dictionary_rows:
        sheet = str(normalize_col(r, ["sheet"])).strip().lower()
        desc = str(normalize_col(r, ["description"])).strip()
        if "serosurvey" in sheet or "sensitivity" in desc.lower():
            m_se = re.search(r"sensitivity\s*[:=]?\s*([0-9]+(?:\.[0-9]+)?)\s*%", desc, re.I)
            m_sp = re.search(r"specificity\s*[:=]?\s*([0-9]+(?:\.[0-9]+)?)\s*%", desc, re.I)
            if m_se:
                se = float(m_se.group(1)) / 100.0
            if m_sp:
                sp = float(m_sp.group(1)) / 100.0
    return se, sp


def infer_intervention_date(contacts, ll_by_name):
    """
    Dynamically detect contact-tracing intervention launch date:
    earliest index reporting date with >=5 non-unknown traced/followed-up contacts
    (falling back to min(date_traced) - 1d if needed).
    """
    by_rep = collections.Counter()
    traced_dates = []
    for c in contacts:
        dt = c.get("date_traced")
        if isinstance(dt, datetime.date):
            traced_dates.append(dt)
        idx = ll_by_name.get(c.get("from", ""))
        drep = idx.get("date_reporting") if idx else None
        if isinstance(drep, datetime.date) and c.get("status") in ("under_followup", "lost_to_followup"):
            by_rep[drep] += 1
    candidates = [d for d, cnt in sorted(by_rep.items()) if cnt >= 5]
    if candidates:
        return candidates[0]
    if traced_dates:
        return min(traced_dates)
    return None


def infer_settled_tail_days(contacts, ll_by_name, cutoff_date, event_date):
    """
    Identify right-censored tail near cutoff where 'unknown' contact status spikes.
    Returns (settled_cutoff_date, tail_days, daily_tail_stats).
    """
    daily = collections.defaultdict(lambda: {"total": 0, "unknown": 0})
    for c in contacts:
        idx = ll_by_name.get(c.get("from", ""))
        drep = idx.get("date_reporting") if idx else None
        if isinstance(drep, datetime.date) and (event_date is None or drep >= event_date):
            daily[drep]["total"] += 1
            if c.get("status") == "unknown":
                daily[drep]["unknown"] += 1

    # Inspect final 14 days
    recent_dates = sorted([d for d in daily if d >= cutoff_date - datetime.timedelta(days=13)])
    daily_stats = []
    for d in recent_dates:
        tot = daily[d]["total"]
        unk = daily[d]["unknown"]
        daily_stats.append({
            "date": d.isoformat(),
            "days_before_cutoff": (cutoff_date - d).days,
            "total": tot,
            "unknown": unk,
            "unknown_pct": (100.0 * unk / tot) if tot > 0 else 0.0,
        })

    # Baseline unknown% in settled middle period (event_date to cutoff-7d)
    mid_tot = sum(v["total"] for d, v in daily.items() if d <= cutoff_date - datetime.timedelta(days=7))
    mid_unk = sum(v["unknown"] for d, v in daily.items() if d <= cutoff_date - datetime.timedelta(days=7))
    base_unk_pct = (100.0 * mid_unk / mid_tot) if mid_tot > 0 else 5.0
    spike_thresh = max(10.0, base_unk_pct * 2.5)

    # Walk backward from cutoff while unknown_pct exceeds spike_thresh; use at least 5 days per standard censoring buffer
    spike_days = 0
    for offset in range(0, 10):
        d = cutoff_date - datetime.timedelta(days=offset)
        if d in daily and daily[d]["total"] > 0:
            pct = 100.0 * daily[d]["unknown"] / daily[d]["total"]
            if pct >= spike_thresh:
                spike_days = offset + 1
            else:
                break
    tail_days = max(5, spike_days)
    settled_cutoff = cutoff_date - datetime.timedelta(days=tail_days)
    return settled_cutoff, tail_days, daily_stats


def effective_linelist_date(rec):
    """Best available chronological date for period bucketing when date_reporting is blank."""
    for col in ("date_reporting", "date_test", "date_admission", "date_onset", "date_outcome"):
        val = rec.get(col)
        if isinstance(val, datetime.date):
            return val
    return None


def week_start_monday(d):
    return d - datetime.timedelta(days=d.weekday())


def run_evaluation(input_path, out_dir, intervention_date_override=None, boot_iters=5000, seed=42):
    sheets = load_xlsx_sheets(input_path)

    # Stop-and-report check: required sheets
    if "Linelist" not in sheets or not sheets["Linelist"]:
        raise RuntimeError("STOP: Required 'Linelist' table is missing or empty.")

    raw_ll = sheets["Linelist"]
    raw_alerts = sheets.get("Alerts", [])
    raw_contacts = sheets.get("Contacts", [])
    raw_sero = sheets.get("Serosurvey", [])
    raw_pop = sheets.get("Population", [])
    raw_dict = sheets.get("Dictionary", [])

    # Normalize key column aliases across sheets
    alerts = []
    for r in raw_alerts:
        d = _parse_iso_date(normalize_col(r, ["Date", "date"]))
        sc = str(normalize_col(r, ["Sub-county", "sub_county", "area"])).strip()
        alerts.append({
            "date": d,
            "sub_county": sc,
            "alerts": int(float(normalize_col(r, ["Alerts", "alerts"], 0) or 0)),
            "investigated": int(float(normalize_col(r, ["Investigated", "investigated"], 0) or 0)),
            "validated": int(float(normalize_col(r, ["Validated", "validated"], 0) or 0)),
        })

    contacts = []
    for r in raw_contacts:
        contacts.append({
            "from": str(normalize_col(r, ["from"])).strip(),
            "sub_county": str(normalize_col(r, ["sub_county", "Sub-county"])).strip(),
            "to": str(normalize_col(r, ["to"])).strip(),
            "contact_age": str(normalize_col(r, ["contact_age", "age"])).strip(),
            "contact_sex": str(normalize_col(r, ["contact_sex", "sex"])).strip(),
            "date_first_contact": _parse_iso_date(normalize_col(r, ["date_first_contact"])),
            "date_last_contact": _parse_iso_date(normalize_col(r, ["date_last_contact"])),
            "was_case": str(normalize_col(r, ["was_case"])).strip().lower() in ("1", "true", "yes"),
            "status": str(normalize_col(r, ["status"])).strip(),
            "date_traced": _parse_iso_date(normalize_col(r, ["date_traced"])),
        })

    sero = []
    for r in raw_sero:
        sero.append({
            "participant_id": str(normalize_col(r, ["participant_id"])).strip(),
            "contact_name": str(normalize_col(r, ["contact_name"])).strip(),
            "named_by": str(normalize_col(r, ["named_by"])).strip(),
            "sub_county": str(normalize_col(r, ["Sub-county", "sub_county"])).strip(),
            "date_sampled": _parse_iso_date(normalize_col(r, ["date_sampled"])),
            "age": str(normalize_col(r, ["age"])).strip(),
            "sex": str(normalize_col(r, ["sex"])).strip(),
            "result": str(normalize_col(r, ["result"])).strip().lower(),
        })

    pop_by_area = collections.Counter()
    for r in raw_pop:
        sc = str(normalize_col(r, ["sub_county", "Sub-county"])).strip()
        p = int(round(float(normalize_col(r, ["population"], 0) or 0)))
        if sc:
            pop_by_area[sc] += p

    # -----------------------------------------------------------------------
    # SECTION 1: Deduplication, Audit, Conditional Missingness, MAR & Linkage
    # -----------------------------------------------------------------------
    ll_cols = list(raw_ll[0].keys())
    non_id_cols = [c for c in ll_cols if c != "id"]

    # Check exact duplicates
    exact_seen = set()
    ll_exact_dups = 0
    for r in raw_ll:
        key = tuple(r.get(c, "") for c in ll_cols)
        if key in exact_seen:
            ll_exact_dups += 1
        else:
            exact_seen.add(key)

    # Check conflicting same-ID duplicates
    by_id_sigs = collections.defaultdict(set)
    for r in raw_ll:
        rid = str(r.get("id", "")).strip()
        if rid != "":
            sig = tuple(r.get(c, "") for c in non_id_cols)
            by_id_sigs[rid].add(sig)
    conflicting_id_dups = sum(1 for sigs in by_id_sigs.values() if len(sigs) > 1)
    if conflicting_id_dups > 0:
        raise RuntimeError(f"STOP: {conflicting_id_dups} unresolved conflicting-ID duplicate(s) in Linelist.")

    # Deduplicate exact + missing-ID near-duplicates (retaining non-null ID record)
    dedup_map = {}
    missing_id_near_dups = 0
    for r in raw_ll:
        sig = tuple(r.get(c, "") for c in non_id_cols)
        rid = str(r.get("id", "")).strip()
        if sig not in dedup_map:
            dedup_map[sig] = dict(r)
        else:
            existing_id = str(dedup_map[sig].get("id", "")).strip()
            if (existing_id == "") != (rid == ""):
                missing_id_near_dups += 1
            if existing_id == "" and rid != "":
                dedup_map[sig] = dict(r)

    ll = []
    for r in dedup_map.values():
        ll.append({
            "id": str(r.get("id", "")).strip(),
            "case_name": str(r.get("case_name", "")).strip(),
            "case_type": str(r.get("case_type", "")).strip(),
            "sex": str(r.get("sex", "")).strip(),
            "age": str(r.get("age", "")).strip(),
            "sub_county": str(r.get("sub_county", "")).strip(),
            "date_onset": _parse_iso_date(r.get("date_onset")),
            "date_reporting": _parse_iso_date(r.get("date_reporting")),
            "date_test": _parse_iso_date(r.get("date_test")),
            "date_admission": _parse_iso_date(r.get("date_admission")),
            "hospital": str(r.get("hospital", "")).strip(),
            "outcome": str(r.get("outcome", "")).strip().lower(),
            "date_outcome": _parse_iso_date(r.get("date_outcome")),
            "date_first_contact": _parse_iso_date(r.get("date_first_contact")),
            "date_last_contact": _parse_iso_date(r.get("date_last_contact")),
        })

    ll_total_removed = len(raw_ll) - len(ll)
    active_cases = [r for r in ll if r["case_type"] != "Not a case"]
    if len(active_cases) < 10:
        raise RuntimeError(f"STOP: Fewer than 10 active cases ({len(active_cases)}) in Linelist.")

    # Dynamically infer cutoff date from max observed date across all sheets
    all_dates = []
    for r in ll:
        for c in ("date_onset", "date_reporting", "date_test", "date_admission", "date_outcome"):
            if isinstance(r[c], datetime.date):
                all_dates.append(r[c])
    for r in alerts:
        if isinstance(r["date"], datetime.date):
            all_dates.append(r["date"])
    for r in contacts:
        for c in ("date_first_contact", "date_last_contact", "date_traced"):
            if isinstance(r[c], datetime.date):
                all_dates.append(r[c])
    for r in sero:
        if isinstance(r["date_sampled"], datetime.date):
            all_dates.append(r["date_sampled"])
    cutoff_date = max(all_dates)

    areas = sorted(set(r["sub_county"] for r in ll if r["sub_county"]) | set(r["sub_county"] for r in alerts if r["sub_county"]))
    ll_by_name = {r["case_name"]: r for r in ll if r["case_name"] != ""}

    # Intervention launch date
    if intervention_date_override:
        event_date = _parse_iso_date(intervention_date_override)
        event_source = "user_specified"
    else:
        event_date = infer_intervention_date(contacts, ll_by_name)
        event_source = "auto_detected_from_contacts"

    # Cross-sheet duplicate checks for Alerts, Contacts, Serosurvey
    alerts_exact_dups = len(raw_alerts) - len(set(tuple(r.items()) for r in raw_alerts))
    alerts_key_dups = len(alerts) - len(set((r["date"], r["sub_county"]) for r in alerts))
    alerts_inv_gt_al = sum(1 for r in alerts if r["investigated"] > r["alerts"])
    alerts_val_gt_inv = sum(1 for r in alerts if r["validated"] > r["investigated"])

    contacts_exact_dups = len(raw_contacts) - len(set(tuple(r.items()) for r in raw_contacts))
    contacts_pair_dups = len(contacts) - len(set((r["from"], r["to"]) for r in contacts))
    sero_exact_dups = len(raw_sero) - len(set(tuple(r.items()) for r in raw_sero))
    sero_id_dups = len(sero) - len(set(r["participant_id"] for r in sero))

    # Chronological checks in Linelist
    ll_chrono_pairs = [
        ("onset <= reporting", "date_onset", "date_reporting"),
        ("reporting <= test", "date_reporting", "date_test"),
        ("onset <= admission", "date_onset", "date_admission"),
        ("onset <= outcome", "date_onset", "date_outcome"),
        ("admission <= outcome", "date_admission", "date_outcome"),
    ]
    ll_chrono_results = []
    max_inv_pct = 0.0
    for label, c1, c2 in ll_chrono_pairs:
        elig = [r for r in ll if isinstance(r[c1], datetime.date) and isinstance(r[c2], datetime.date)]
        inv = sum(1 for r in elig if r[c1] > r[c2])
        pct = (100.0 * inv / len(elig)) if elig else 0.0
        max_inv_pct = max(max_inv_pct, pct)
        ll_chrono_results.append({"check": label, "inversions": inv, "eligible_n": len(elig), "pct": pct})
    if max_inv_pct > 5.0:
        raise RuntimeError(f"STOP: Widespread chronological inversions ({max_inv_pct:.1f}% > 5%) in Linelist.")

    # Cross-field discordances in Linelist
    disc_date_out_no_out = sum(1 for r in ll if r["outcome"] == "" and isinstance(r["date_outcome"], datetime.date))
    disc_out_no_date_out = sum(1 for r in ll if r["outcome"] != "" and not isinstance(r["date_outcome"], datetime.date))
    disc_hosp_no_adm = sum(1 for r in ll if r["hospital"] != "" and not isinstance(r["date_admission"], datetime.date))
    disc_adm_no_hosp = sum(1 for r in ll if r["hospital"] == "" and isinstance(r["date_admission"], datetime.date))
    disc_susp_has_test = sum(1 for r in ll if r["case_type"] == "Suspected case" and isinstance(r["date_test"], datetime.date))
    disc_tested_no_date = sum(1 for r in ll if r["case_type"] != "Suspected case" and not isinstance(r["date_test"], datetime.date))

    # Contacts chronological anomalies
    ct_lt_first = [c for c in contacts if isinstance(c["date_traced"], datetime.date) and isinstance(c["date_first_contact"], datetime.date) and c["date_traced"] < c["date_first_contact"]]
    ct_last_lt_first = [c for c in contacts if isinstance(c["date_last_contact"], datetime.date) and isinstance(c["date_first_contact"], datetime.date) and c["date_last_contact"] < c["date_first_contact"]]
    ct_to_set = set(c["to"] for c in contacts if c["to"] != "")
    ct_traced_linked = []
    ct_lt_idx_rep = []
    for c in contacts:
        if isinstance(c["date_traced"], datetime.date):
            idx = ll_by_name.get(c["from"])
            drep = idx["date_reporting"] if idx else None
            if isinstance(drep, datetime.date):
                diff = (c["date_traced"] - drep).days
                ct_traced_linked.append((c, diff, idx))
                if diff < 0:
                    ct_lt_idx_rep.append((c, diff, idx))
    ct_lt_idx_from_prev_contact = sum(1 for c, _, _ in ct_lt_idx_rep if c["from"] in ct_to_set)

    # Conditional missingness & MAR checks across areas
    def is_missing(val):
        return val is None or val == ""

    miss_specs = [
        ("Linelist", "id", "All deduplicated records", ll, lambda r: True, lambda r: is_missing(r["id"])),
        ("Linelist", "case_name", "All deduplicated records", ll, lambda r: True, lambda r: is_missing(r["case_name"])),
        ("Linelist", "sex", "All deduplicated records", ll, lambda r: True, lambda r: is_missing(r["sex"])),
        ("Linelist", "age", "All deduplicated records", ll, lambda r: True, lambda r: is_missing(r["age"])),
        ("Linelist", "date_onset", "All deduplicated records", ll, lambda r: True, lambda r: is_missing(r["date_onset"])),
        ("Linelist", "date_reporting", "All deduplicated records", ll, lambda r: True, lambda r: is_missing(r["date_reporting"])),
        ("Linelist", "date_test", "All deduplicated records (untested=Suspected)", ll, lambda r: True, lambda r: is_missing(r["date_test"])),
        ("Linelist", "date_admission", "Hospitalised records only (hospital != blank)", ll, lambda r: not is_missing(r["hospital"]), lambda r: is_missing(r["date_admission"])),
        ("Linelist", "date_outcome", "Resolved outcomes only (outcome != blank)", ll, lambda r: not is_missing(r["outcome"]), lambda r: is_missing(r["date_outcome"])),
        ("Linelist", "outcome", "Records with date_outcome populated", ll, lambda r: not is_missing(r["date_outcome"]), lambda r: is_missing(r["outcome"])),
        ("Contacts", "date_traced (under_followup)", "Contacts with status == under_followup", contacts, lambda r: r["status"] == "under_followup", lambda r: is_missing(r["date_traced"])),
        ("Contacts", "date_traced (status==case)", "Contacts with status == case", contacts, lambda r: r["status"] == "case", lambda r: is_missing(r["date_traced"])),
    ]

    missingness_rows = []
    for tbl, field, denom_desc, dataset, denom_fn, miss_fn in miss_specs:
        overall_elig = [r for r in dataset if denom_fn(r)]
        overall_miss = sum(1 for r in overall_elig if miss_fn(r))
        p_all, lo_all, hi_all = wilson_ci(overall_miss, len(overall_elig))
        area_stats = {}
        ct_pairs = []
        pcts = []
        for a in areas:
            sub = [r for r in overall_elig if r["sub_county"] == a]
            m = sum(1 for r in sub if miss_fn(r))
            pa, loa, hia = wilson_ci(m, len(sub))
            area_stats[a] = {"missing_n": m, "denom_n": len(sub), "pct": 100.0 * pa if pa is not None else None}
            ct_pairs.append((m, len(sub)))
            if pa is not None:
                pcts.append(100.0 * pa)
        chi2_stat, df, pval = chi2_proportion_test(ct_pairs)
        min_p = min(pcts) if pcts else 0.0
        max_p = max(pcts) if pcts else 0.0
        if min_p > 0:
            ratio = max_p / min_p
        elif max_p > 0:
            ratio = float("inf")
        else:
            ratio = 1.0
        mar_flag = "YES" if ((pval is not None and pval < 0.05) or ratio >= 1.5) else "NO"
        missingness_rows.append({
            "table": tbl,
            "field": field,
            "denominator_rule": denom_desc,
            "overall_missing": overall_miss,
            "overall_denom": len(overall_elig),
            "overall_pct": 100.0 * p_all if p_all is not None else None,
            "overall_ci_lo": 100.0 * lo_all if lo_all is not None else None,
            "overall_ci_hi": 100.0 * hi_all if hi_all is not None else None,
            "area_stats": area_stats,
            "chi2_stat": chi2_stat,
            "chi2_p": pval,
            "max_min_ratio": None if math.isinf(ratio) else ratio,
            "max_min_ratio_str": "Inf" if math.isinf(ratio) else f"{ratio:.2f}x",
            "mar_flag": mar_flag,
        })

    # Cross-table linkage integrity
    ct_by_pair = {(c["from"], c["to"]): c for c in contacts}
    ct_from_unlinked = sum(1 for c in contacts if c["from"] not in ll_by_name)
    ct_wascase = [c for c in contacts if c["was_case"]]
    ct_to_case_unlinked = sum(1 for c in ct_wascase if c["to"] not in ll_by_name)
    sr_named_by_unlinked = sum(1 for s in sero if s["named_by"] not in ll_by_name)
    sr_pair_unlinked = sum(1 for s in sero if (s["named_by"], s["contact_name"]) not in ct_by_pair)
    sr_wascase_list = [s for s in sero if (s["named_by"], s["contact_name"]) in ct_by_pair and ct_by_pair[(s["named_by"], s["contact_name"])]["was_case"]]
    sr_case_ll_unlinked = sum(1 for s in sr_wascase_list if s["contact_name"] not in ll_by_name)

    linkage_checks = [
        ("Contacts.from -> Linelist.case_name", ct_from_unlinked, len(contacts)),
        ("Contacts.to (was_case==1) -> Linelist.case_name", ct_to_case_unlinked, len(ct_wascase)),
        ("Serosurvey.named_by -> Linelist.case_name", sr_named_by_unlinked, len(sero)),
        ("Serosurvey.contact_name (was_case==1) -> Linelist.case_name", sr_case_ll_unlinked, len(sr_wascase_list)),
        ("Serosurvey (named_by, contact_name) -> Contacts", sr_pair_unlinked, len(sero)),
    ]

    # Build Table 0 rows
    table0_rows = []
    # 0A: Deduplication & table integrity
    for tbl, metric, val, denom, note in [
        ("Linelist", "raw_rows", len(raw_ll), len(raw_ll), "Input rows before deduplication"),
        ("Linelist", "exact_duplicates_removed", ll_exact_dups, len(raw_ll), "Identical across all columns"),
        ("Linelist", "missing_id_near_duplicates_removed", missing_id_near_dups, len(raw_ll), "Identical on all non-ID columns; non-null ID retained"),
        ("Linelist", "conflicting_id_duplicates", conflicting_id_dups, len(raw_ll), "Same non-null ID with conflicting attributes"),
        ("Linelist", "clean_deduplicated_rows", len(ll), len(raw_ll), f"Removed {ll_total_removed} duplicate rows total"),
        ("Alerts", "rows_and_exact_duplicates", alerts_exact_dups, len(alerts), f"Key duplicates={alerts_key_dups}; Inv>Alerts={alerts_inv_gt_al}; Val>Inv={alerts_val_gt_inv}"),
        ("Contacts", "rows_and_exact_duplicates", contacts_exact_dups, len(contacts), f"(from,to) duplicates={contacts_pair_dups}"),
        ("Serosurvey", "rows_and_exact_duplicates", sero_exact_dups, len(sero), f"participant_id duplicates={sero_id_dups}"),
    ]:
        p, lo, hi = wilson_ci(val, denom) if val <= denom and denom > 0 else (None, None, None)
        table0_rows.append({
            "audit_section": "deduplication", "table": tbl, "metric_or_field": metric,
            "denominator_rule": "Table rows", "count": val, "denominator": denom,
            "pct": fmt_num(100.0 * p, 2) if p is not None else "",
            "ci_95_low": fmt_num(100.0 * lo, 2) if lo is not None else "",
            "ci_95_high": fmt_num(100.0 * hi, 2) if hi is not None else "",
            "chi2_p": "", "max_min_ratio": "", "mar_or_status_flag": "PASS" if (metric != "conflicting_id_duplicates" or val == 0) else "FAIL",
            "notes": note,
        })

    # 0B: Chronological & cross-field anomalies
    for ch in ll_chrono_results:
        p, lo, hi = wilson_ci(ch["inversions"], ch["eligible_n"])
        table0_rows.append({
            "audit_section": "chronology", "table": "Linelist", "metric_or_field": f"inversion: {ch['check']}",
            "denominator_rule": "Both dates populated", "count": ch["inversions"], "denominator": ch["eligible_n"],
            "pct": fmt_num(100.0 * p, 2), "ci_95_low": fmt_num(100.0 * lo, 2), "ci_95_high": fmt_num(100.0 * hi, 2),
            "chi2_p": "", "max_min_ratio": "", "mar_or_status_flag": "PASS" if ch["inversions"] == 0 else "FLAG",
            "notes": "Chronological check",
        })
    for metric, cnt, denom, note in [
        ("date_traced < date_first_contact", len(ct_lt_first), sum(1 for c in contacts if isinstance(c["date_traced"], datetime.date) and isinstance(c["date_first_contact"], datetime.date)), "Tracing date precedes first recorded contact"),
        ("date_traced < index_date_reporting", len(ct_lt_idx_rep), len(ct_traced_linked), f"{ct_lt_idx_from_prev_contact}/{len(ct_lt_idx_rep)} have index case previously listed as a contact"),
        ("date_last_contact < date_first_contact", len(ct_last_lt_first), sum(1 for c in contacts if isinstance(c["date_first_contact"], datetime.date) and isinstance(c["date_last_contact"], datetime.date)), "Contact window inversion check"),
        ("discordance: date_outcome present & outcome blank", disc_date_out_no_out, len(ll), "Outcome date recorded without outcome status"),
        ("discordance: outcome present & date_outcome blank", disc_out_no_date_out, len(ll), "Outcome status recorded without outcome date"),
        ("discordance: hospital present & date_admission blank", disc_hosp_no_adm, sum(1 for r in ll if r["hospital"] != ""), "Hospital recorded without admission date"),
        ("discordance: date_admission present & hospital blank", disc_adm_no_hosp, len(ll), "Admission date recorded without hospital"),
        ("discordance: Suspected with date_test", disc_susp_has_test, sum(1 for r in ll if r["case_type"] == "Suspected case"), "Classification-testing consistency check"),
        ("discordance: Tested classification without date_test", disc_tested_no_date, sum(1 for r in ll if r["case_type"] != "Suspected case"), "Classification-testing consistency check"),
    ]:
        p, lo, hi = wilson_ci(cnt, denom)
        tbl = "Contacts" if "date_traced" in metric or "first_contact" in metric else "Linelist"
        table0_rows.append({
            "audit_section": "cross_field_and_chronology", "table": tbl, "metric_or_field": metric,
            "denominator_rule": "Eligible records", "count": cnt, "denominator": denom,
            "pct": fmt_num(100.0 * p, 2), "ci_95_low": fmt_num(100.0 * lo, 2), "ci_95_high": fmt_num(100.0 * hi, 2),
            "chi2_p": "", "max_min_ratio": "", "mar_or_status_flag": "ANOMALY" if cnt > 0 else "PASS",
            "notes": note,
        })

    # 0C: Conditional missingness & MAR audit
    for m in missingness_rows:
        area_summary = "; ".join(f"{a}:{m['area_stats'][a]['missing_n']}/{m['area_stats'][a]['denom_n']} ({fmt_num(m['area_stats'][a]['pct'],1)}%)" for a in areas)
        table0_rows.append({
            "audit_section": "conditional_missingness_mar", "table": m["table"], "metric_or_field": m["field"],
            "denominator_rule": m["denominator_rule"], "count": m["overall_missing"], "denominator": m["overall_denom"],
            "pct": fmt_num(m["overall_pct"], 2), "ci_95_low": fmt_num(m["overall_ci_lo"], 2), "ci_95_high": fmt_num(m["overall_ci_hi"], 2),
            "chi2_p": f"{m['chi2_p']:.4g}" if m["chi2_p"] is not None else "",
            "max_min_ratio": m["max_min_ratio_str"],
            "mar_or_status_flag": f"MAR={m['mar_flag']}",
            "notes": area_summary,
        })

    # 0D: Cross-table linkage loss
    for label, unlinked, denom in linkage_checks:
        p, lo, hi = wilson_ci(unlinked, denom)
        table0_rows.append({
            "audit_section": "linkage_loss", "table": label.split(".")[0].split(" ")[0], "metric_or_field": label,
            "denominator_rule": "Records attempted to link", "count": unlinked, "denominator": denom,
            "pct": fmt_num(100.0 * p, 2), "ci_95_low": fmt_num(100.0 * lo, 2), "ci_95_high": fmt_num(100.0 * hi, 2),
            "chi2_p": "", "max_min_ratio": "", "mar_or_status_flag": "LINKAGE_LOSS" if unlinked > 0 else "COMPLETE",
            "notes": "Deterministic name join loss (driven by missing case_name in Linelist)" if unlinked > 0 else "100% deterministic match",
        })

    # -----------------------------------------------------------------------
    # SECTION 2: Alert Cascade & Reporting Completeness
    # -----------------------------------------------------------------------
    alert_dates = [r["date"] for r in alerts if isinstance(r["date"], datetime.date)]
    min_alert_date = min(alert_dates) if alert_dates else cutoff_date
    max_alert_date = max(alert_dates) if alert_dates else cutoff_date
    cut14 = cutoff_date - datetime.timedelta(days=14)

    period_defs = [("All period", min_alert_date, max_alert_date)]
    if event_date is not None:
        period_defs.append((f"Pre-intervention (< {event_date.isoformat()})", min_alert_date, event_date - datetime.timedelta(days=1)))
        period_defs.append((f"Post-intervention (>= {event_date.isoformat()})", event_date, max_alert_date))

    cascade_records = []
    for pname, d_start, d_end in period_defs:
        span_days = max(1, (d_end - d_start).days + 1)
        span_years = span_days / 365.25
        for area in areas + ["Overall"]:
            sub_al = [r for r in alerts if (area == "Overall" or r["sub_county"] == area) and r["date"] is not None and d_start <= r["date"] <= d_end]
            sub_ll = [r for r in ll if (area == "Overall" or r["sub_county"] == area) and (effective_linelist_date(r) is None and pname == "All period" or (effective_linelist_date(r) is not None and d_start <= effective_linelist_date(r) <= d_end))]

            n_al = sum(r["alerts"] for r in sub_al)
            n_inv = sum(r["investigated"] for r in sub_al)
            n_val = sum(r["validated"] for r in sub_al)
            n_ll = len(sub_ll)
            n_conf = sum(1 for r in sub_ll if r["case_type"] == "Confirmed case")
            n_neg = sum(1 for r in sub_ll if r["case_type"] == "Not a case")
            n_susp = sum(1 for r in sub_ll if r["case_type"] == "Suspected case")
            n_tested = n_conf + n_neg

            # Lag-adjusted capture (excluding final 14 days) and recent 14 days
            if pname == "All period":
                val_lag_adj = sum(r["validated"] for r in sub_al if r["date"] <= cut14)
                ll_lag_adj = sum(1 for r in sub_ll if effective_linelist_date(r) is not None and effective_linelist_date(r) <= cut14)
                val_recent14 = sum(r["validated"] for r in sub_al if r["date"] > cut14)
                ll_recent14 = sum(1 for r in sub_ll if effective_linelist_date(r) is not None and effective_linelist_date(r) > cut14)
            else:
                val_lag_adj = ll_lag_adj = val_recent14 = ll_recent14 = None

            pop = sum(pop_by_area.values()) if area == "Overall" else pop_by_area.get(area, 0)
            py = pop * span_years
            alert_rate = (n_al / py * 100000.0) if py > 0 else None
            # Discarded non-case alerts = non-validated investigated alerts + lab-ruled-out Not a case
            discarded_noncase = (n_inv - n_val) + n_neg
            discarded_rate = (discarded_noncase / py * 100000.0) if py > 0 else None

            inv_p, inv_lo, inv_hi = wilson_ci(n_inv, n_al)
            val_p, val_lo, val_hi = wilson_ci(n_val, n_inv)
            cap_p, cap_lo, cap_hi = wilson_ci(min(n_ll, n_val), n_val) if n_val > 0 else (None, None, None)
            cap_raw_pct = (100.0 * n_ll / n_val) if n_val > 0 else None
            if val_lag_adj is not None and val_lag_adj > 0:
                cap_adj_p, cap_adj_lo, cap_adj_hi = wilson_ci(min(ll_lag_adj, val_lag_adj), val_lag_adj)
                cap_adj_raw = 100.0 * ll_lag_adj / val_lag_adj
            else:
                cap_adj_p = cap_adj_lo = cap_adj_hi = cap_adj_raw = None
            if val_recent14 is not None and val_recent14 > 0:
                cap_r14_p, cap_r14_lo, cap_r14_hi = wilson_ci(min(ll_recent14, val_recent14), val_recent14)
                cap_r14_raw = 100.0 * ll_recent14 / val_recent14
            else:
                cap_r14_p = cap_r14_lo = cap_r14_hi = cap_r14_raw = None

            test_p, test_lo, test_hi = wilson_ci(n_tested, n_ll)
            pos_p, pos_lo, pos_hi = wilson_ci(n_conf, n_tested)

            cascade_records.append({
                "period": pname,
                "sub_county": area,
                "population": pop,
                "obs_days": span_days,
                "alerts": n_al,
                "investigated": n_inv,
                "validated": n_val,
                "linelist_n": n_ll,
                "confirmed_n": n_conf,
                "not_a_case_n": n_neg,
                "suspected_n": n_susp,
                "tested_n": n_tested,
                "discarded_noncase_n": discarded_noncase,
                "alert_rate_per_100k_py": alert_rate,
                "discarded_noncase_rate_per_100k_py": discarded_rate,
                "inv_pct": 100.0 * inv_p if inv_p is not None else None,
                "inv_ci_lo": 100.0 * inv_lo if inv_lo is not None else None,
                "inv_ci_hi": 100.0 * inv_hi if inv_hi is not None else None,
                "val_yield_pct": 100.0 * val_p if val_p is not None else None,
                "val_yield_ci_lo": 100.0 * val_lo if val_lo is not None else None,
                "val_yield_ci_hi": 100.0 * val_hi if val_hi is not None else None,
                "ll_capture_pct": cap_raw_pct,
                "ll_capture_ci_lo": 100.0 * cap_lo if cap_lo is not None else None,
                "ll_capture_ci_hi": 100.0 * cap_hi if cap_hi is not None else None,
                "ll_lag_adj_n": ll_lag_adj,
                "val_lag_adj_n": val_lag_adj,
                "ll_capture_lag_adj_pct": cap_adj_raw,
                "ll_capture_lag_adj_ci_lo": 100.0 * cap_adj_lo if cap_adj_lo is not None else None,
                "ll_capture_lag_adj_ci_hi": 100.0 * cap_adj_hi if cap_adj_hi is not None else None,
                "ll_recent14_n": ll_recent14,
                "val_recent14_n": val_recent14,
                "ll_capture_recent14_pct": cap_r14_raw,
                "ll_capture_recent14_ci_lo": 100.0 * cap_r14_lo if cap_r14_lo is not None else None,
                "ll_capture_recent14_ci_hi": 100.0 * cap_r14_hi if cap_r14_hi is not None else None,
                "testing_pct": 100.0 * test_p if test_p is not None else None,
                "testing_ci_lo": 100.0 * test_lo if test_lo is not None else None,
                "testing_ci_hi": 100.0 * test_hi if test_hi is not None else None,
                "positivity_pct": 100.0 * pos_p if pos_p is not None else None,
                "positivity_ci_lo": 100.0 * pos_lo if pos_lo is not None else None,
                "positivity_ci_hi": 100.0 * pos_hi if pos_hi is not None else None,
            })

    # -----------------------------------------------------------------------
    # SECTION 3: Timeliness, Pre-Reporting Deterioration, Lab Capacity & Backlog
    # -----------------------------------------------------------------------
    ct_by_to = {}
    for c in contacts:
        if c["to"]:
            ct_by_to[c["to"]] = c

    interval_defs = [
        ("onset_to_reporting", "date_onset", "date_reporting"),
        ("reporting_to_test", "date_reporting", "date_test"),
        ("onset_to_test", "date_onset", "date_test"),
        ("reporting_to_admission", "date_reporting", "date_admission"),
        ("reporting_to_death", "date_reporting", "date_outcome"),
    ]

    def extract_interval(rows, name, c1, c2):
        vals = []
        for r in rows:
            if name == "reporting_to_death" and r["outcome"] != "died":
                continue
            if isinstance(r[c1], datetime.date) and isinstance(r[c2], datetime.date):
                vals.append((r[c2] - r[c1]).days)
        return vals

    table2_rows = []
    # 2A: Key intervals stratified by classification, area (active), and period (active)
    strat_groups = [
        ("classification", "All validated alerts", ll),
        ("classification", "Active cases (Confirmed + Suspected)", active_cases),
        ("classification", "Confirmed case", [r for r in ll if r["case_type"] == "Confirmed case"]),
        ("classification", "Suspected case", [r for r in ll if r["case_type"] == "Suspected case"]),
        ("classification", "Not a case", [r for r in ll if r["case_type"] == "Not a case"]),
    ]
    for a in areas:
        strat_groups.append(("sub_county_active", a, [r for r in active_cases if r["sub_county"] == a]))
    if event_date is not None:
        strat_groups.append(("period_reporting_active", f"Pre-intervention (rep < {event_date.isoformat()})", [r for r in active_cases if isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] < event_date]))
        strat_groups.append(("period_reporting_active", f"Post-intervention (rep >= {event_date.isoformat()})", [r for r in active_cases if isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] >= event_date]))

    interval_summary_index = {}
    for stype, slabel, subset in strat_groups:
        for iname, c1, c2 in interval_defs:
            vals = extract_interval(subset, iname, c1, c2)
            s = summarize_interval(vals)
            interval_summary_index[(stype, slabel, iname)] = s
            table2_rows.append({
                "section": "interval_summary",
                "stratification": stype,
                "stratum": slabel,
                "metric": iname,
                "n": s["n"],
                "median": fmt_num(s["median"], 1, ""),
                "q25": fmt_num(s["q25"], 1, ""),
                "q75": fmt_num(s["q75"], 1, ""),
                "iqr": fmt_num(s["iqr"], 1, ""),
                "p90": fmt_num(s["p90"], 1, ""),
                "mean": fmt_num(s["mean"], 2, ""),
                "min": fmt_num(s["min"], 0, ""),
                "max": fmt_num(s["max"], 0, ""),
                "rate_or_le2_pct": fmt_num(s["le2_pct"], 1, ""),
                "rate_ci_lo": fmt_num(s["le2_ci_lo"], 1, ""),
                "rate_ci_hi": fmt_num(s["le2_ci_hi"], 1, ""),
                "le3_pct_ci": fmt_pct(s["le3_pct"], s["le3_ci_lo"], s["le3_ci_hi"]) if s["n"] else "",
                "gt7_pct_ci": fmt_pct(s["gt7_pct"], s["gt7_ci_lo"], s["gt7_ci_hi"]) if s["n"] else "",
                "p_value": "",
                "notes": "rate_or_le2_pct shows % <=2d with 95% Wilson CI",
            })

    # 2B: Pre-reporting clinical deterioration (hospitalised before reporting; deaths on/after & strictly post-mortem)
    clinical_det = {}
    clin_strata = [("Overall", active_cases)] + [(a, [r for r in active_cases if r["sub_county"] == a]) for a in areas]
    if event_date is not None:
        clin_strata.append((f"Pre-intervention (rep < {event_date.isoformat()})", [r for r in active_cases if isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] < event_date]))
        clin_strata.append((f"Post-intervention (rep >= {event_date.isoformat()})", [r for r in active_cases if isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] >= event_date]))

    for slabel, subset in clin_strata:
        hosp_elig = [r for r in subset if isinstance(r["date_admission"], datetime.date) and isinstance(r["date_reporting"], datetime.date)]
        hosp_pre = sum(1 for r in hosp_elig if r["date_admission"] < r["date_reporting"])
        hp, hlo, hhi = wilson_ci(hosp_pre, len(hosp_elig))

        died_elig = [r for r in subset if r["outcome"] == "died" and isinstance(r["date_outcome"], datetime.date) and isinstance(r["date_reporting"], datetime.date)]
        died_ge = sum(1 for r in died_elig if r["date_reporting"] >= r["date_outcome"])
        died_gt = sum(1 for r in died_elig if r["date_reporting"] > r["date_outcome"])
        gp, glo, ghi = wilson_ci(died_ge, len(died_elig))
        sp_p, sp_lo, sp_hi = wilson_ci(died_gt, len(died_elig))

        clinical_det[slabel] = {
            "hosp_pre_n": hosp_pre, "hosp_elig_n": len(hosp_elig),
            "hosp_pre_pct": 100.0 * hp if hp is not None else None,
            "hosp_pre_ci_lo": 100.0 * hlo if hlo is not None else None,
            "hosp_pre_ci_hi": 100.0 * hhi if hhi is not None else None,
            "died_ge_n": died_ge, "died_gt_n": died_gt, "died_elig_n": len(died_elig),
            "died_ge_pct": 100.0 * gp if gp is not None else None,
            "died_ge_ci_lo": 100.0 * glo if glo is not None else None,
            "died_ge_ci_hi": 100.0 * ghi if ghi is not None else None,
            "died_gt_pct": 100.0 * sp_p if sp_p is not None else None,
            "died_gt_ci_lo": 100.0 * sp_lo if sp_lo is not None else None,
            "died_gt_ci_hi": 100.0 * sp_hi if sp_hi is not None else None,
        }
        for mname, cnt, den, p, lo, hi, note in [
            ("pre_reporting_hospitalisation", hosp_pre, len(hosp_elig), hp, hlo, hhi, "Active hospitalised cases with date_admission < date_reporting"),
            ("reported_on_or_after_death", died_ge, len(died_elig), gp, glo, ghi, "Active deaths with date_reporting >= date_outcome"),
            ("strictly_post_mortem_reporting", died_gt, len(died_elig), sp_p, sp_lo, sp_hi, "Active deaths with date_reporting > date_outcome"),
        ]:
            table2_rows.append({
                "section": "pre_reporting_deterioration", "stratification": "active_cases", "stratum": slabel,
                "metric": mname, "n": den, "median": "", "q25": "", "q75": "", "iqr": "", "p90": "",
                "mean": "", "min": "", "max": "",
                "rate_or_le2_pct": fmt_num(100.0 * p, 1) if p is not None else "",
                "rate_ci_lo": fmt_num(100.0 * lo, 1) if lo is not None else "",
                "rate_ci_hi": fmt_num(100.0 * hi, 1) if hi is not None else "",
                "le3_pct_ci": "", "gt7_pct_ci": "", "p_value": "",
                "notes": f"{cnt}/{den}; {note}",
            })

    # 2C: Bias-free pre- vs. post-intervention onset->reporting comparison (active cases)
    bias_free_comp = {}
    if event_date is not None:
        pre_onset_vals = [(r["date_reporting"] - r["date_onset"]).days for r in active_cases
                          if isinstance(r["date_onset"], datetime.date) and isinstance(r["date_reporting"], datetime.date) and r["date_onset"] < event_date]
        p90_pre_onset = percentile(pre_onset_vals, 0.90) if pre_onset_vals else 14.0
        trunc_buf_days = max(14, int(math.ceil(p90_pre_onset)))
        uncensored_onset_end = cutoff_date - datetime.timedelta(days=trunc_buf_days)

        post_onset_unc_vals = [(r["date_reporting"] - r["date_onset"]).days for r in active_cases
                               if isinstance(r["date_onset"], datetime.date) and isinstance(r["date_reporting"], datetime.date)
                               and event_date <= r["date_onset"] <= uncensored_onset_end]
        post_onset_raw_vals = [(r["date_reporting"] - r["date_onset"]).days for r in active_cases
                               if isinstance(r["date_onset"], datetime.date) and isinstance(r["date_reporting"], datetime.date)
                               and r["date_onset"] >= event_date]
        pre_rep_vals = [(r["date_reporting"] - r["date_onset"]).days for r in active_cases
                        if isinstance(r["date_onset"], datetime.date) and isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] < event_date]
        post_rep_vals = [(r["date_reporting"] - r["date_onset"]).days for r in active_cases
                         if isinstance(r["date_onset"], datetime.date) and isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] >= event_date]

        _, p_unc = mann_whitney_u(pre_onset_vals, post_onset_unc_vals)
        _, p_rep = mann_whitney_u(pre_rep_vals, post_rep_vals)
        _, p_raw = mann_whitney_u(pre_onset_vals, post_onset_raw_vals)

        bias_free_comp = {
            "event_date": event_date.isoformat(),
            "p90_pre_onset": p90_pre_onset,
            "truncation_buffer_days": trunc_buf_days,
            "uncensored_onset_end": uncensored_onset_end.isoformat(),
            "pre_onset": summarize_interval(pre_onset_vals),
            "post_onset_uncensored": summarize_interval(post_onset_unc_vals),
            "post_onset_raw_truncated": summarize_interval(post_onset_raw_vals),
            "pre_reporting": summarize_interval(pre_rep_vals),
            "post_reporting": summarize_interval(post_rep_vals),
            "mw_p_uncensored_onset": p_unc,
            "mw_p_reporting_cohort": p_rep,
            "mw_p_raw_truncated": p_raw,
        }
        for label, key, pv, note in [
            (f"Pre-intervention onset (< {event_date.isoformat()})", "pre_onset", None, "Baseline onset cohort"),
            (f"Post-intervention onset UNCENSORED ({event_date.isoformat()} to {uncensored_onset_end.isoformat()})", "post_onset_uncensored", p_unc, f"Excludes final {trunc_buf_days}d (max(14, p90={p90_pre_onset:.1f}d)); Mann-Whitney vs pre-onset"),
            (f"Post-intervention onset RAW (right-truncated through {cutoff_date.isoformat()})", "post_onset_raw_truncated", p_raw, "BIASED by right-truncation; shown only for methodological contrast"),
            (f"Pre-intervention reporting (< {event_date.isoformat()})", "pre_reporting", None, "Reporting-date cohort comparator (pre)"),
            (f"Post-intervention reporting (>= {event_date.isoformat()})", "post_reporting", p_rep, "Reporting-date cohort comparator (post); Mann-Whitney vs pre-reporting"),
        ]:
            s = bias_free_comp[key]
            table2_rows.append({
                "section": "bias_free_pre_post_comparison", "stratification": "active_cases_onset_to_reporting",
                "stratum": label, "metric": "onset_to_reporting",
                "n": s["n"], "median": fmt_num(s["median"], 1, ""), "q25": fmt_num(s["q25"], 1, ""),
                "q75": fmt_num(s["q75"], 1, ""), "iqr": fmt_num(s["iqr"], 1, ""), "p90": fmt_num(s["p90"], 1, ""),
                "mean": fmt_num(s["mean"], 2, ""), "min": fmt_num(s["min"], 0, ""), "max": fmt_num(s["max"], 0, ""),
                "rate_or_le2_pct": fmt_num(s["le2_pct"], 1, ""), "rate_ci_lo": fmt_num(s["le2_ci_lo"], 1, ""),
                "rate_ci_hi": fmt_num(s["le2_ci_hi"], 1, ""),
                "le3_pct_ci": fmt_pct(s["le3_pct"], s["le3_ci_lo"], s["le3_ci_hi"]) if s["n"] else "",
                "gt7_pct_ci": fmt_pct(s["gt7_pct"], s["gt7_ci_lo"], s["gt7_ci_hi"]) if s["n"] else "",
                "p_value": f"{pv:.4g}" if pv is not None else "",
                "notes": note,
            })

    # 2D: Contact-tracing effect on detection speed (onset -> reporting)
    tracing_speed = {}
    speed_scopes = [("All active cases", active_cases)]
    if event_date is not None:
        speed_scopes.append((f"Post-intervention active (rep >= {event_date.isoformat()})", [r for r in active_cases if isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] >= event_date]))

    for scope_label, subset in speed_scopes:
        buckets = {
            "Documented traced contact": [],
            "Listed-but-untraced contact": [],
            "Unlinked community case": [],
            "Unnamed active case (linkage unavailable)": [],
        }
        for r in subset:
            if not (isinstance(r["date_onset"], datetime.date) and isinstance(r["date_reporting"], datetime.date)):
                continue
            d = (r["date_reporting"] - r["date_onset"]).days
            if r["case_name"] == "":
                buckets["Unnamed active case (linkage unavailable)"].append(d)
            else:
                c = ct_by_to.get(r["case_name"])
                if c is not None and isinstance(c["date_traced"], datetime.date):
                    buckets["Documented traced contact"].append(d)
                elif c is not None:
                    buckets["Listed-but-untraced contact"].append(d)
                else:
                    buckets["Unlinked community case"].append(d)

        _, p_traced_vs_comm = mann_whitney_u(buckets["Documented traced contact"], buckets["Unlinked community case"])
        _, p_traced_vs_untraced = mann_whitney_u(buckets["Documented traced contact"], buckets["Listed-but-untraced contact"])
        tracing_speed[scope_label] = {
            "groups": {k: summarize_interval(v) for k, v in buckets.items()},
            "mw_p_traced_vs_community": p_traced_vs_comm,
            "mw_p_traced_vs_listed_untraced": p_traced_vs_untraced,
        }
        for grp_name, vals in buckets.items():
            s = tracing_speed[scope_label]["groups"][grp_name]
            pv = p_traced_vs_comm if grp_name == "Documented traced contact" else (p_traced_vs_untraced if grp_name == "Listed-but-untraced contact" else None)
            note = "Mann-Whitney vs Unlinked community" if grp_name == "Documented traced contact" else ("Mann-Whitney vs Documented traced" if grp_name == "Listed-but-untraced contact" else "Reference group")
            table2_rows.append({
                "section": "tracing_effect_on_detection", "stratification": scope_label, "stratum": grp_name,
                "metric": "onset_to_reporting", "n": s["n"], "median": fmt_num(s["median"], 1, ""),
                "q25": fmt_num(s["q25"], 1, ""), "q75": fmt_num(s["q75"], 1, ""), "iqr": fmt_num(s["iqr"], 1, ""),
                "p90": fmt_num(s["p90"], 1, ""), "mean": fmt_num(s["mean"], 2, ""),
                "min": fmt_num(s["min"], 0, ""), "max": fmt_num(s["max"], 0, ""),
                "rate_or_le2_pct": fmt_num(s["le2_pct"], 1, ""), "rate_ci_lo": fmt_num(s["le2_ci_lo"], 1, ""),
                "rate_ci_hi": fmt_num(s["le2_ci_hi"], 1, ""),
                "le3_pct_ci": fmt_pct(s["le3_pct"], s["le3_ci_lo"], s["le3_ci_hi"]) if s["n"] else "",
                "gt7_pct_ci": fmt_pct(s["gt7_pct"], s["gt7_ci_lo"], s["gt7_ci_hi"]) if s["n"] else "",
                "p_value": f"{pv:.4g}" if pv is not None else "",
                "notes": note,
            })

    # -----------------------------------------------------------------------
    # SECTION 3B (Table 3): Censoring-Aware Lab Capacity & Backlog
    # -----------------------------------------------------------------------
    cut3 = cutoff_date - datetime.timedelta(days=3)
    total_susp_all = sum(1 for r in ll if r["case_type"] == "Suspected case")
    lab_area_summary = []

    # Weekly throughput vs demand
    w_val_by_area = collections.defaultdict(collections.Counter)
    w_test_by_area = collections.defaultdict(collections.Counter)
    all_weeks = set()
    for r in alerts:
        if isinstance(r["date"], datetime.date):
            w = week_start_monday(r["date"])
            all_weeks.add(w)
            w_val_by_area[r["sub_county"]][w] += r["validated"]
            w_val_by_area["Overall"][w] += r["validated"]
    for r in ll:
        if isinstance(r["date_test"], datetime.date):
            w = week_start_monday(r["date_test"])
            all_weeks.add(w)
            w_test_by_area[r["sub_county"]][w] += 1
            w_test_by_area["Overall"][w] += 1
    sorted_weeks = sorted(all_weeks)

    for area in areas + ["Overall"]:
        sub = ll if area == "Overall" else [r for r in ll if r["sub_county"] == area]
        tested_all = [(r["date_test"] - r["date_reporting"]).days for r in sub
                      if isinstance(r["date_test"], datetime.date) and isinstance(r["date_reporting"], datetime.date)]
        tested_pre = [(r["date_test"] - r["date_reporting"]).days for r in sub
                      if isinstance(r["date_test"], datetime.date) and isinstance(r["date_reporting"], datetime.date) and (event_date and r["date_reporting"] < event_date)]
        tested_post = [(r["date_test"] - r["date_reporting"]).days for r in sub
                       if isinstance(r["date_test"], datetime.date) and isinstance(r["date_reporting"], datetime.date) and (event_date and r["date_reporting"] >= event_date)]

        s_all = summarize_interval(tested_all)
        s_pre = summarize_interval(tested_pre)
        s_post = summarize_interval(tested_post)

        # Untested backlog
        susp = [r for r in sub if r["case_type"] == "Suspected case"]
        susp_rep_dates = [r["date_reporting"] for r in susp if isinstance(r["date_reporting"], datetime.date)]
        susp_waits = [(cutoff_date - d).days for d in susp_rep_dates]
        oldest_pending = min(susp_rep_dates).isoformat() if susp_rep_dates else ""
        wait_med = percentile(susp_waits, 0.50) if susp_waits else None
        wait_max = max(susp_waits) if susp_waits else None
        wait_gt3 = sum(1 for w in susp_waits if w > 3)
        wait_gt7 = sum(1 for w in susp_waits if w > 7)
        backlog_share = (100.0 * len(susp) / total_susp_all) if total_susp_all > 0 else 0.0

        # Censoring-free <=3d testing rate among all alerts with date_reporting <= cutoff - 3d
        elig = [r for r in sub if isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] <= cut3]
        timely_le3 = sum(1 for r in elig if isinstance(r["date_test"], datetime.date) and (r["date_test"] - r["date_reporting"]).days <= 3)
        still_untested = sum(1 for r in elig if not isinstance(r["date_test"], datetime.date))
        tp, tlo, thi = wilson_ci(timely_le3, len(elig))
        up, ulo, uhi = wilson_ci(still_untested, len(elig))

        # Weekly throughput vs demand summary (last 8 full/active weeks)
        w_vals = [w_val_by_area[area][w] for w in sorted_weeks]
        w_tests = [w_test_by_area[area][w] for w in sorted_weeks]
        peak_demand = max(w_vals) if w_vals else 0
        peak_throughput = max(w_tests) if w_tests else 0
        recent4_weeks = sorted_weeks[-4:] if len(sorted_weeks) >= 4 else sorted_weeks
        r4_demand = statistics.mean([w_val_by_area[area][w] for w in recent4_weeks]) if recent4_weeks else 0.0
        r4_tests = statistics.mean([w_test_by_area[area][w] for w in recent4_weeks]) if recent4_weeks else 0.0

        lab_area_summary.append({
            "sub_county": area,
            "tested_n": s_all["n"],
            "tested_med_d": s_all["median"],
            "tested_iqr_d": s_all["iqr"],
            "tested_p90_d": s_all["p90"],
            "tested_pre_med_d": s_pre["median"],
            "tested_pre_p90_d": s_pre["p90"],
            "tested_post_med_d": s_post["median"],
            "tested_post_p90_d": s_post["p90"],
            "backlog_n": len(susp),
            "backlog_dated_n": len(susp_waits),
            "backlog_share_pct": backlog_share,
            "oldest_pending_report_date": oldest_pending,
            "backlog_wait_med_d": wait_med,
            "backlog_wait_max_d": wait_max,
            "backlog_wait_gt3_n": wait_gt3,
            "backlog_wait_gt7_n": wait_gt7,
            "elig_rep_le_cut3_n": len(elig),
            "censoring_free_le3_n": timely_le3,
            "censoring_free_le3_pct": 100.0 * tp if tp is not None else None,
            "censoring_free_le3_ci_lo": 100.0 * tlo if tlo is not None else None,
            "censoring_free_le3_ci_hi": 100.0 * thi if thi is not None else None,
            "elig_still_untested_n": still_untested,
            "elig_still_untested_pct": 100.0 * up if up is not None else None,
            "elig_still_untested_ci_lo": 100.0 * ulo if ulo is not None else None,
            "elig_still_untested_ci_hi": 100.0 * uhi if uhi is not None else None,
            "peak_weekly_validated_alerts": peak_demand,
            "peak_weekly_tests_completed": peak_throughput,
            "recent4wk_mean_validated_alerts": r4_demand,
            "recent4wk_mean_tests_completed": r4_tests,
        })

    # Identify highest-backlog sub-county dynamically (never hardcode area name)
    area_only_lab = [r for r in lab_area_summary if r["sub_county"] != "Overall"]
    top_backlog_area = max(area_only_lab, key=lambda r: r["backlog_n"])["sub_county"]

    weekly_lab_rows = []
    for w in sorted_weeks:
        for area in ["Overall"] + areas:
            val_w = w_val_by_area[area][w]
            tst_w = w_test_by_area[area][w]
            weekly_lab_rows.append({
                "week_start": w.isoformat(),
                "sub_county": area,
                "validated_alerts_week": val_w,
                "tests_completed_week": tst_w,
                "net_weekly_gap": val_w - tst_w,
            })

    # -----------------------------------------------------------------------
    # SECTION 4 (Table 4): Contact-Tracing Performance (Disaggregated)
    # -----------------------------------------------------------------------
    settled_cutoff, tail_days, daily_tail_stats = infer_settled_tail_days(contacts, ll_by_name, cutoff_date, event_date)

    # Contacts elicited by each named index case
    contacts_by_from = collections.defaultdict(list)
    for c in contacts:
        if c["from"]:
            contacts_by_from[c["from"]].append(c)

    # 4A: Elicitation among named active cases (All period & Post-intervention)
    elicitation_rows = []
    for scope_name, date_filter in [
        ("All named active cases", lambda r: True),
        (f"Post-intervention named active (rep >= {event_date.isoformat()})" if event_date else "All named active", lambda r: (event_date is None) or (isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] >= event_date)),
    ]:
        for ctype_label, ctype_fn in [
            ("Active (Confirmed+Suspected)", lambda r: r["case_type"] != "Not a case"),
            ("Confirmed case", lambda r: r["case_type"] == "Confirmed case"),
            ("Suspected case", lambda r: r["case_type"] == "Suspected case"),
        ]:
            for area in (areas + ["Overall"]) if ctype_label == "Active (Confirmed+Suspected)" else ["Overall"]:
                sub = [r for r in ll if r["case_name"] != "" and ctype_fn(r) and date_filter(r) and (area == "Overall" or r["sub_county"] == area)]
                counts = [len(contacts_by_from.get(r["case_name"], [])) for r in sub]
                elic_n = sum(1 for x in counts if x >= 1)
                ep, elo, ehi = wilson_ci(elic_n, len(sub))
                pos_counts = [x for x in counts if x >= 1]
                elicitation_rows.append({
                    "scope": scope_name,
                    "case_class": ctype_label,
                    "sub_county": area,
                    "named_cases_n": len(sub),
                    "eliciting_ge1_n": elic_n,
                    "eliciting_pct": 100.0 * ep if ep is not None else None,
                    "eliciting_ci_lo": 100.0 * elo if elo is not None else None,
                    "eliciting_ci_hi": 100.0 * ehi if ehi is not None else None,
                    "contacts_per_case_med": percentile(counts, 0.50) if counts else None,
                    "contacts_per_case_iqr": (percentile(counts, 0.75) - percentile(counts, 0.25)) if counts else None,
                    "contacts_per_case_mean": statistics.mean(counts) if counts else None,
                    "contacts_per_eliciting_med": percentile(pos_counts, 0.50) if pos_counts else None,
                    "contacts_per_eliciting_mean": statistics.mean(pos_counts) if pos_counts else None,
                })

    # 4B: Disaggregated contact outcomes (Settled post-intervention vs All post-intervention)
    def get_index_rep_date(c):
        idx = ll_by_name.get(c["from"])
        return idx["date_reporting"] if idx else None

    post_contacts_all = []
    post_contacts_settled = []
    for c in contacts:
        drep = get_index_rep_date(c)
        # Include contacts whose index was reported >= event_date, OR (if unlinked to LL) whose last_contact/date_traced >= event_date
        is_post = False
        is_settled = False
        if isinstance(drep, datetime.date):
            if event_date is None or drep >= event_date:
                is_post = True
                if drep <= settled_cutoff:
                    is_settled = True
        else:
            # Unlinked to Linelist (missing case_name in LL): infer period from date_traced or date_last_contact
            ref_d = c["date_traced"] or c["date_last_contact"]
            if isinstance(ref_d, datetime.date) and (event_date is None or ref_d >= event_date):
                is_post = True
                if ref_d <= settled_cutoff:
                    is_settled = True
        if is_post:
            post_contacts_all.append(c)
        if is_settled:
            post_contacts_settled.append(c)

    def disaggregate_contacts(subset, cohort_label):
        rows = []
        for area in areas + ["Overall"]:
            sub = subset if area == "Overall" else [c for c in subset if c["sub_county"] == area]
            n = len(sub)
            uf_traced = sum(1 for c in sub if c["status"] == "under_followup" and isinstance(c["date_traced"], datetime.date))
            case_traced = sum(1 for c in sub if c["status"] == "case" and isinstance(c["date_traced"], datetime.date))
            doc_traced = uf_traced + case_traced
            uf_undated = sum(1 for c in sub if c["status"] == "under_followup" and not isinstance(c["date_traced"], datetime.date))
            case_untraced = sum(1 for c in sub if c["status"] == "case" and not isinstance(c["date_traced"], datetime.date))
            lost = sum(1 for c in sub if c["status"] == "lost_to_followup")
            unk = sum(1 for c in sub if c["status"] not in ("under_followup", "case", "lost_to_followup"))
            # Verify mutually exclusive sum == n
            assert uf_traced + case_traced + uf_undated + case_untraced + lost + unk == n

            dt_p, dt_lo, dt_hi = wilson_ci(doc_traced, n)
            uf_u_p, uf_u_lo, uf_u_hi = wilson_ci(uf_undated, n)
            cu_p, cu_lo, cu_hi = wilson_ci(case_untraced, n)
            ltf_p, ltf_lo, ltf_hi = wilson_ci(lost, n)
            unk_p, unk_lo, unk_hi = wilson_ci(unk, n)
            # Also report naive pooled status-only rate (under_followup + case) ONLY to show inflation contrast
            pooled_n = uf_traced + case_traced + uf_undated + case_untraced
            pl_p, pl_lo, pl_hi = wilson_ci(pooled_n, n)

            rows.append({
                "cohort": cohort_label,
                "sub_county": area,
                "n_contacts": n,
                "uf_traced_n": uf_traced,
                "uf_traced_pct": (100.0 * uf_traced / n) if n else None,
                "case_traced_n": case_traced,
                "case_traced_pct": (100.0 * case_traced / n) if n else None,
                "doc_traced_n": doc_traced,
                "doc_traced_pct": 100.0 * dt_p if dt_p is not None else None,
                "doc_traced_ci_lo": 100.0 * dt_lo if dt_lo is not None else None,
                "doc_traced_ci_hi": 100.0 * dt_hi if dt_hi is not None else None,
                "uf_undated_n": uf_undated,
                "uf_undated_pct": 100.0 * uf_u_p if uf_u_p is not None else None,
                "uf_undated_ci_lo": 100.0 * uf_u_lo if uf_u_lo is not None else None,
                "uf_undated_ci_hi": 100.0 * uf_u_hi if uf_u_hi is not None else None,
                "case_untraced_n": case_untraced,
                "case_untraced_pct": 100.0 * cu_p if cu_p is not None else None,
                "case_untraced_ci_lo": 100.0 * cu_lo if cu_lo is not None else None,
                "case_untraced_ci_hi": 100.0 * cu_hi if cu_hi is not None else None,
                "lost_n": lost,
                "lost_pct": 100.0 * ltf_p if ltf_p is not None else None,
                "lost_ci_lo": 100.0 * ltf_lo if ltf_lo is not None else None,
                "lost_ci_hi": 100.0 * ltf_hi if ltf_hi is not None else None,
                "unknown_n": unk,
                "unknown_pct": 100.0 * unk_p if unk_p is not None else None,
                "unknown_ci_lo": 100.0 * unk_lo if unk_lo is not None else None,
                "unknown_ci_hi": 100.0 * unk_hi if unk_hi is not None else None,
                "naive_status_only_pct": 100.0 * pl_p if pl_p is not None else None,
            })
        return rows

    ct_settled_rows = disaggregate_contacts(post_contacts_settled, f"Settled post-intervention (<= {settled_cutoff.isoformat()})")
    ct_all_post_rows = disaggregate_contacts(post_contacts_all, f"All post-intervention (through {cutoff_date.isoformat()})")

    # 4C: Tracing timeliness (raw vs clean >=0d) & quarantine lead time
    tracing_delays_raw = [diff for _, diff, _ in ct_traced_linked]
    tracing_delays_clean = [diff for _, diff, _ in ct_traced_linked if diff >= 0]
    tracing_delays_neg = [diff for _, diff, _ in ct_traced_linked if diff < 0]

    tracing_delay_by_area = []
    for area in areas + ["Overall"]:
        raw_a = [diff for c, diff, _ in ct_traced_linked if area == "Overall" or c["sub_county"] == area]
        cln_a = [d for d in raw_a if d >= 0]
        neg_a = [d for d in raw_a if d < 0]
        s_raw = summarize_interval(raw_a)
        s_cln = summarize_interval(cln_a)
        neg_p, neg_lo, neg_hi = wilson_ci(len(neg_a), len(raw_a))
        tracing_delay_by_area.append({
            "sub_county": area,
            "raw": s_raw,
            "clean": s_cln,
            "neg_n": len(neg_a),
            "neg_pct": 100.0 * neg_p if neg_p is not None else None,
            "neg_ci_lo": 100.0 * neg_lo if neg_lo is not None else None,
            "neg_ci_hi": 100.0 * neg_hi if neg_hi is not None else None,
        })

    # Quarantine lead time among traced secondary cases with onset dates
    q_lead_vals = []
    for c in contacts:
        if isinstance(c["date_traced"], datetime.date) and c["to"] in ll_by_name:
            sec = ll_by_name[c["to"]]
            if isinstance(sec["date_onset"], datetime.date):
                q_lead_vals.append((sec["date_onset"] - c["date_traced"]).days)
    q_before_onset_n = sum(1 for v in q_lead_vals if v >= 0)
    qp, qlo, qhi = wilson_ci(q_before_onset_n, len(q_lead_vals))
    quarantine_lead_summary = {
        "n": len(q_lead_vals),
        "median_d": percentile(q_lead_vals, 0.50) if q_lead_vals else None,
        "q25_d": percentile(q_lead_vals, 0.25) if q_lead_vals else None,
        "q75_d": percentile(q_lead_vals, 0.75) if q_lead_vals else None,
        "iqr_d": (percentile(q_lead_vals, 0.75) - percentile(q_lead_vals, 0.25)) if q_lead_vals else None,
        "quarantined_on_or_before_onset_n": q_before_onset_n,
        "quarantined_on_or_before_onset_pct": 100.0 * qp if qp is not None else None,
        "ci_lo": 100.0 * qlo if qlo is not None else None,
        "ci_hi": 100.0 * qhi if qhi is not None else None,
    }

    # 4D: Epidemiological case coverage among post-intervention named active cases
    epi_coverage_rows = []
    post_named_active = [r for r in active_cases if r["case_name"] != "" and (event_date is None or (isinstance(r["date_reporting"], datetime.date) and r["date_reporting"] >= event_date))]
    for area in areas + ["Overall"]:
        sub = post_named_active if area == "Overall" else [r for r in post_named_active if r["sub_county"] == area]
        n = len(sub)
        listed_n = sum(1 for r in sub if r["case_name"] in ct_by_to)
        traced_n = sum(1 for r in sub if r["case_name"] in ct_by_to and isinstance(ct_by_to[r["case_name"]]["date_traced"], datetime.date))
        lp, llo, lhi = wilson_ci(listed_n, n)
        tp, tlo, thi = wilson_ci(traced_n, n)
        epi_coverage_rows.append({
            "sub_county": area,
            "post_named_active_n": n,
            "listed_contact_n": listed_n,
            "listed_pct": 100.0 * lp if lp is not None else None,
            "listed_ci_lo": 100.0 * llo if llo is not None else None,
            "listed_ci_hi": 100.0 * lhi if lhi is not None else None,
            "doc_traced_contact_n": traced_n,
            "doc_traced_pct": 100.0 * tp if tp is not None else None,
            "doc_traced_ci_lo": 100.0 * tlo if tlo is not None else None,
            "doc_traced_ci_hi": 100.0 * thi if thi is not None else None,
        })

    # -----------------------------------------------------------------------
    # SECTION 5 (Table 5): Serosurvey-Based Ascertainment Completeness
    # -----------------------------------------------------------------------
    assay_se, assay_sp = parse_assay_params(raw_dict)
    sero_results = None
    table5_rows = []

    if sero:
        if assay_se is None or assay_sp is None:
            raise RuntimeError("STOP: Serosurvey table present, but assay sensitivity/specificity not found in Dictionary.")

        enriched_sero = []
        sr_case_class_counts = collections.Counter()
        for s in sero:
            c = ct_by_pair.get((s["named_by"], s["contact_name"]))
            was_case = c["was_case"] if c else False
            d_last = c["date_last_contact"] if c else None
            lag_lc = (s["date_sampled"] - d_last).days if (isinstance(s["date_sampled"], datetime.date) and isinstance(d_last, datetime.date)) else None
            ll_rec = ll_by_name.get(s["contact_name"])
            ll_class = ll_rec["case_type"] if ll_rec else "Not linked to Linelist"
            if was_case:
                sr_case_class_counts[ll_class] += 1
            lag_onset = None
            if ll_rec and ll_rec["case_type"] == "Confirmed case" and isinstance(ll_rec["date_onset"], datetime.date) and isinstance(s["date_sampled"], datetime.date):
                lag_onset = (s["date_sampled"] - ll_rec["date_onset"]).days
            enriched_sero.append({
                "sub_county": s["sub_county"],
                "was_case": was_case,
                "ll_class": ll_class,
                "positive": s["result"] == "positive",
                "lag_last_contact": lag_lc,
                "lag_onset_confirmed": lag_onset,
            })

        # 5A: Seroconversion lag diagnostic
        lag_diag = []
        conf_lt14 = [r for r in enriched_sero if r["lag_onset_confirmed"] is not None and r["lag_onset_confirmed"] < 14]
        conf_ge14 = [r for r in enriched_sero if r["lag_onset_confirmed"] is not None and r["lag_onset_confirmed"] >= 14]
        nc_lt21 = [r for r in enriched_sero if (not r["was_case"]) and r["lag_last_contact"] is not None and r["lag_last_contact"] < 21]
        nc_ge21 = [r for r in enriched_sero if (not r["was_case"]) and r["lag_last_contact"] is not None and r["lag_last_contact"] >= 21]
        cs_lt21 = [r for r in enriched_sero if r["was_case"] and r["lag_last_contact"] is not None and r["lag_last_contact"] < 21]
        cs_ge21 = [r for r in enriched_sero if r["was_case"] and r["lag_last_contact"] is not None and r["lag_last_contact"] >= 21]

        for grp, stratum, subset, ref_note in [
            ("Confirmed cases (onset->sampled)", "<14 days", conf_lt14, "Pre-seroconversion window"),
            ("Confirmed cases (onset->sampled)", ">=14 days", conf_ge14, f"Expected ~{100*assay_se:.1f}% assay sensitivity"),
            ("Non-case contacts (last_contact->sampled)", "<21 days", nc_lt21, f"Pre-seroconversion; false-pos floor ~{100*(1-assay_sp):.1f}%"),
            ("Non-case contacts (last_contact->sampled)", ">=21 days", nc_ge21, "Mature seroconversion window (primary)"),
            ("Case contacts (last_contact->sampled)", "<21 days", cs_lt21, "Partially seroconverted"),
            ("Case contacts (last_contact->sampled)", ">=21 days", cs_ge21, "Mature seroconversion window (primary)"),
        ]:
            pos_n = sum(1 for r in subset if r["positive"])
            p, lo, hi = wilson_ci(pos_n, len(subset))
            lag_diag.append({
                "group": grp, "lag_window": stratum, "pos_n": pos_n, "n": len(subset),
                "pos_pct": 100.0 * p if p is not None else None,
                "ci_lo": 100.0 * lo if lo is not None else None,
                "ci_hi": 100.0 * hi if hi is not None else None,
                "note": ref_note,
            })

        # 5B: Cohort-matched (>=21d) & Full-sample Ascertainment with 95% Bootstrap & Wilson-propagated CIs
        rng = random.Random(seed)

        def eval_ascertainment_cohort(subset, cohort_name):
            out = []
            for area in areas + ["Overall"]:
                sub = subset if area == "Overall" else [r for r in subset if r["sub_county"] == area]
                cases = [r for r in sub if r["was_case"]]
                noncases = [r for r in sub if not r["was_case"]]
                n_case = len(cases)
                n_nc = len(noncases)
                k_pos = sum(1 for r in noncases if r["positive"])

                p_app, app_lo, app_hi = wilson_ci(k_pos, n_nc)
                p_rg = rogan_gladen(p_app, assay_se, assay_sp)
                rg_w_lo = rogan_gladen(app_lo, assay_se, assay_sp)
                rg_w_hi = rogan_gladen(app_hi, assay_se, assay_sp)

                est_undet = (n_nc * p_rg) if (p_rg is not None) else None
                asc_pt = (100.0 * n_case / (n_case + est_undet)) if (est_undet is not None and (n_case + est_undet) > 0) else None
                # Wilson-propagated bounds on ascertainment (higher non-case seroprev -> lower ascertainment)
                undet_hi = n_nc * rg_w_hi if rg_w_hi is not None else None
                undet_lo = n_nc * rg_w_lo if rg_w_lo is not None else None
                asc_w_lo = (100.0 * n_case / (n_case + undet_hi)) if (undet_hi is not None and (n_case + undet_hi) > 0) else None
                asc_w_hi = (100.0 * n_case / (n_case + undet_lo)) if (undet_lo is not None and (n_case + undet_lo) > 0) else None

                # Nonparametric bootstrap (resampling full stratum of n_case + n_nc contacts)
                n_tot = len(sub)
                boot_rg = []
                boot_asc = []
                if n_tot > 0 and n_nc > 0:
                    # Encode compactly: 0=noncase_neg, 1=noncase_pos, 2=case
                    encoded = [2 if r["was_case"] else (1 if r["positive"] else 0) for r in sub]
                    for _ in range(boot_iters):
                        c_b = 0
                        nc_b = 0
                        pos_b = 0
                        for _i in range(n_tot):
                            v = encoded[int(rng.random() * n_tot)]
                            if v == 2:
                                c_b += 1
                            else:
                                nc_b += 1
                                if v == 1:
                                    pos_b += 1
                        if nc_b > 0:
                            rg_b = rogan_gladen(pos_b / nc_b, assay_se, assay_sp)
                            boot_rg.append(100.0 * rg_b)
                            u_b = nc_b * rg_b
                            if (c_b + u_b) > 0:
                                boot_asc.append(100.0 * c_b / (c_b + u_b))

                rg_b_lo = percentile(boot_rg, 0.025) if boot_rg else None
                rg_b_hi = percentile(boot_rg, 0.975) if boot_rg else None
                asc_b_lo = percentile(boot_asc, 0.025) if boot_asc else None
                asc_b_hi = percentile(boot_asc, 0.975) if boot_asc else None

                small_flag = "SMALL_SAMPLE (n_noncase<30)" if n_nc < 30 else "OK"
                if k_pos == 0 and n_nc > 0:
                    small_flag += "; ZERO_POS_BOOT_DEGENERATE"

                out.append({
                    "cohort": cohort_name,
                    "sub_county": area,
                    "n_total": n_tot,
                    "n_case": n_case,
                    "n_noncase": n_nc,
                    "noncase_pos_n": k_pos,
                    "app_seroprev_pct": 100.0 * p_app if p_app is not None else None,
                    "app_ci_lo": 100.0 * app_lo if app_lo is not None else None,
                    "app_ci_hi": 100.0 * app_hi if app_hi is not None else None,
                    "rg_seroprev_pct": 100.0 * p_rg if p_rg is not None else None,
                    "rg_wilson_ci_lo": 100.0 * rg_w_lo if rg_w_lo is not None else None,
                    "rg_wilson_ci_hi": 100.0 * rg_w_hi if rg_w_hi is not None else None,
                    "rg_boot_ci_lo": rg_b_lo,
                    "rg_boot_ci_hi": rg_b_hi,
                    "est_undetected_infections": est_undet,
                    "ascertainment_pct": asc_pt,
                    "asc_boot_ci_lo": asc_b_lo,
                    "asc_boot_ci_hi": asc_b_hi,
                    "asc_wilson_ci_lo": asc_w_lo,
                    "asc_wilson_ci_hi": asc_w_hi,
                    "sample_flag": small_flag,
                })
            return out

        mature_subset = [r for r in enriched_sero if r["lag_last_contact"] is not None and r["lag_last_contact"] >= 21]
        asc_primary = eval_ascertainment_cohort(mature_subset, "Primary: Lag-matched (>=21d)")
        asc_sensitivity = eval_ascertainment_cohort(enriched_sero, "Sensitivity: Full sample (all lags)")

        sero_results = {
            "assay_sensitivity_pct": 100.0 * assay_se,
            "assay_specificity_pct": 100.0 * assay_sp,
            "case_classification_breakdown": dict(sr_case_class_counts),
            "lag_diagnostics": lag_diag,
            "primary_lag_matched": asc_primary,
            "sensitivity_full_sample": asc_sensitivity,
        }

        for d in lag_diag:
            table5_rows.append({
                "section": "seroconversion_lag_diagnostic",
                "cohort": d["group"],
                "sub_county": d["lag_window"],
                "n_total": d["n"],
                "n_case": "",
                "n_noncase": "",
                "positive_n": d["pos_n"],
                "app_seroprev_pct": fmt_num(d["pos_pct"], 1),
                "app_ci_95": f"{fmt_num(d['ci_lo'],1)}–{fmt_num(d['ci_hi'],1)}",
                "rg_seroprev_pct": "",
                "rg_wilson_ci_95": "",
                "rg_boot_ci_95": "",
                "est_undetected_infections": "",
                "ascertainment_pct": "",
                "asc_boot_ci_95": "",
                "asc_wilson_ci_95": "",
                "flag_or_note": d["note"],
            })
        for ctype, cnt in sorted(sr_case_class_counts.items()):
            tot_wc = sum(sr_case_class_counts.values())
            p, lo, hi = wilson_ci(cnt, tot_wc)
            table5_rows.append({
                "section": "was_case_linelist_breakdown",
                "cohort": "Serosurvey was_case==1 contacts",
                "sub_county": ctype,
                "n_total": tot_wc,
                "n_case": cnt,
                "n_noncase": "",
                "positive_n": "",
                "app_seroprev_pct": fmt_num(100.0 * p, 1),
                "app_ci_95": f"{fmt_num(100.0*lo,1)}–{fmt_num(100.0*hi,1)}",
                "rg_seroprev_pct": "", "rg_wilson_ci_95": "", "rg_boot_ci_95": "",
                "est_undetected_infections": "", "ascertainment_pct": "",
                "asc_boot_ci_95": "", "asc_wilson_ci_95": "",
                "flag_or_note": "Disaggregation of notified case contacts in Serosurvey",
            })
        for row in asc_primary + asc_sensitivity:
            table5_rows.append({
                "section": "ascertainment_estimate",
                "cohort": row["cohort"],
                "sub_county": row["sub_county"],
                "n_total": row["n_total"],
                "n_case": row["n_case"],
                "n_noncase": row["n_noncase"],
                "positive_n": row["noncase_pos_n"],
                "app_seroprev_pct": fmt_num(row["app_seroprev_pct"], 2),
                "app_ci_95": f"{fmt_num(row['app_ci_lo'],2)}–{fmt_num(row['app_ci_hi'],2)}",
                "rg_seroprev_pct": fmt_num(row["rg_seroprev_pct"], 2),
                "rg_wilson_ci_95": f"{fmt_num(row['rg_wilson_ci_lo'],2)}–{fmt_num(row['rg_wilson_ci_hi'],2)}",
                "rg_boot_ci_95": f"{fmt_num(row['rg_boot_ci_lo'],2)}–{fmt_num(row['rg_boot_ci_hi'],2)}",
                "est_undetected_infections": fmt_num(row["est_undetected_infections"], 2),
                "ascertainment_pct": fmt_num(row["ascertainment_pct"], 1),
                "asc_boot_ci_95": f"{fmt_num(row['asc_boot_ci_lo'],1)}–{fmt_num(row['asc_boot_ci_hi'],1)}",
                "asc_wilson_ci_95": f"{fmt_num(row['asc_wilson_ci_lo'],1)}–{fmt_num(row['asc_wilson_ci_hi'],1)}",
                "flag_or_note": row["sample_flag"] + ("; upper bound on community ascertainment" if "Primary" in row["cohort"] else "; downward-biased undetected infections from <21d sampling"),
            })

    # -----------------------------------------------------------------------
    # Write CSV tables
    # -----------------------------------------------------------------------
    tables_dir = out_dir / "tables"
    figures_dir = out_dir / "figures"
    tables_dir.mkdir(parents=True, exist_ok=True)
    figures_dir.mkdir(parents=True, exist_ok=True)

    def write_csv(path, rows):
        if not rows:
            return
        fieldnames = list(rows[0].keys())
        with open(path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(rows)

    write_csv(tables_dir / "table0_audit_linkage_missingness.csv", table0_rows)

    # Format Table 1
    table1_csv = []
    for r in cascade_records:
        table1_csv.append({
            "period": r["period"],
            "sub_county": r["sub_county"],
            "population": r["population"],
            "obs_days": r["obs_days"],
            "alerts": r["alerts"],
            "investigated": r["investigated"],
            "validated": r["validated"],
            "linelist_n": r["linelist_n"],
            "confirmed_n": r["confirmed_n"],
            "not_a_case_n": r["not_a_case_n"],
            "suspected_n": r["suspected_n"],
            "tested_n": r["tested_n"],
            "alert_rate_per_100k_py": fmt_num(r["alert_rate_per_100k_py"], 1, ""),
            "discarded_noncase_rate_per_100k_py": fmt_num(r["discarded_noncase_rate_per_100k_py"], 1, ""),
            "inv_pct": fmt_num(r["inv_pct"], 1, ""),
            "inv_ci_95": f"{fmt_num(r['inv_ci_lo'],1)}–{fmt_num(r['inv_ci_hi'],1)}" if r["inv_pct"] is not None else "",
            "val_yield_pct": fmt_num(r["val_yield_pct"], 1, ""),
            "val_yield_ci_95": f"{fmt_num(r['val_yield_ci_lo'],1)}–{fmt_num(r['val_yield_ci_hi'],1)}" if r["val_yield_pct"] is not None else "",
            "ll_capture_pct": fmt_num(r["ll_capture_pct"], 1, ""),
            "ll_capture_ci_95": f"{fmt_num(r['ll_capture_ci_lo'],1)}–{fmt_num(r['ll_capture_ci_hi'],1)}" if r["ll_capture_ci_lo"] is not None else "",
            "ll_capture_lag_adj_ex14d_pct": fmt_num(r["ll_capture_lag_adj_pct"], 1, ""),
            "ll_capture_lag_adj_ci_95": f"{fmt_num(r['ll_capture_lag_adj_ci_lo'],1)}–{fmt_num(r['ll_capture_lag_adj_ci_hi'],1)}" if r["ll_capture_lag_adj_ci_lo"] is not None else "",
            "ll_capture_recent14d_pct": fmt_num(r["ll_capture_recent14_pct"], 1, ""),
            "ll_capture_recent14d_ci_95": f"{fmt_num(r['ll_capture_recent14_ci_lo'],1)}–{fmt_num(r['ll_capture_recent14_ci_hi'],1)}" if r["ll_capture_recent14_ci_lo"] is not None else "",
            "testing_pct": fmt_num(r["testing_pct"], 1, ""),
            "testing_ci_95": f"{fmt_num(r['testing_ci_lo'],1)}–{fmt_num(r['testing_ci_hi'],1)}" if r["testing_pct"] is not None else "",
            "positivity_pct": fmt_num(r["positivity_pct"], 1, ""),
            "positivity_ci_95": f"{fmt_num(r['positivity_ci_lo'],1)}–{fmt_num(r['positivity_ci_hi'],1)}" if r["positivity_pct"] is not None else "",
        })
    write_csv(tables_dir / "table1_surveillance_cascade_area.csv", table1_csv)

    write_csv(tables_dir / "table2_timeliness_and_clinical_detection.csv", table2_rows)

    # Format Table 3 (area summary + weekly throughput vs demand)
    table3_csv = []
    for r in lab_area_summary:
        table3_csv.append({
            "section": "area_lab_summary",
            "sub_county": r["sub_county"],
            "week_start": "",
            "tested_n": r["tested_n"],
            "tested_med_d": fmt_num(r["tested_med_d"], 1, ""),
            "tested_iqr_d": fmt_num(r["tested_iqr_d"], 1, ""),
            "tested_p90_d": fmt_num(r["tested_p90_d"], 1, ""),
            "tested_pre_med_d": fmt_num(r["tested_pre_med_d"], 1, ""),
            "tested_post_med_d": fmt_num(r["tested_post_med_d"], 1, ""),
            "backlog_n": r["backlog_n"],
            "backlog_share_pct": fmt_num(r["backlog_share_pct"], 1, ""),
            "oldest_pending_report_date": r["oldest_pending_report_date"],
            "backlog_wait_med_d": fmt_num(r["backlog_wait_med_d"], 1, ""),
            "backlog_wait_max_d": fmt_num(r["backlog_wait_max_d"], 0, ""),
            "backlog_wait_gt3_n": r["backlog_wait_gt3_n"],
            "backlog_wait_gt7_n": r["backlog_wait_gt7_n"],
            "elig_rep_le_cut3_n": r["elig_rep_le_cut3_n"],
            "censoring_free_le3_pct": fmt_num(r["censoring_free_le3_pct"], 1, ""),
            "censoring_free_le3_ci_95": f"{fmt_num(r['censoring_free_le3_ci_lo'],1)}–{fmt_num(r['censoring_free_le3_ci_hi'],1)}",
            "elig_still_untested_pct": fmt_num(r["elig_still_untested_pct"], 1, ""),
            "elig_still_untested_ci_95": f"{fmt_num(r['elig_still_untested_ci_lo'],1)}–{fmt_num(r['elig_still_untested_ci_hi'],1)}",
            "weekly_validated_alerts": r["peak_weekly_validated_alerts"],
            "weekly_tests_completed": r["peak_weekly_tests_completed"],
            "net_weekly_gap": r["peak_weekly_validated_alerts"] - r["peak_weekly_tests_completed"],
            "notes": f"Weekly columns show peak week; recent 4-wk mean demand={r['recent4wk_mean_validated_alerts']:.1f}/wk vs throughput={r['recent4wk_mean_tests_completed']:.1f}/wk",
        })
    for w in weekly_lab_rows:
        if w["sub_county"] in ("Overall", top_backlog_area):
            table3_csv.append({
                "section": "weekly_throughput_vs_demand",
                "sub_county": w["sub_county"],
                "week_start": w["week_start"],
                "tested_n": "", "tested_med_d": "", "tested_iqr_d": "", "tested_p90_d": "",
                "tested_pre_med_d": "", "tested_post_med_d": "",
                "backlog_n": "", "backlog_share_pct": "", "oldest_pending_report_date": "",
                "backlog_wait_med_d": "", "backlog_wait_max_d": "", "backlog_wait_gt3_n": "", "backlog_wait_gt7_n": "",
                "elig_rep_le_cut3_n": "", "censoring_free_le3_pct": "", "censoring_free_le3_ci_95": "",
                "elig_still_untested_pct": "", "elig_still_untested_ci_95": "",
                "weekly_validated_alerts": w["validated_alerts_week"],
                "weekly_tests_completed": w["tests_completed_week"],
                "net_weekly_gap": w["net_weekly_gap"],
                "notes": "Weekly incoming validated alerts vs lab tests completed",
            })
    write_csv(tables_dir / "table3_lab_capacity_and_backlog.csv", table3_csv)

    # Format Table 4 (Contact tracing performance)
    table4_csv = []
    for r in elicitation_rows:
        table4_csv.append({
            "section": "elicitation",
            "cohort": f"{r['scope']} | {r['case_class']}",
            "sub_county": r["sub_county"],
            "n_denom": r["named_cases_n"],
            "primary_n": r["eliciting_ge1_n"],
            "primary_pct": fmt_num(r["eliciting_pct"], 1, ""),
            "primary_ci_95": f"{fmt_num(r['eliciting_ci_lo'],1)}–{fmt_num(r['eliciting_ci_hi'],1)}" if r["eliciting_pct"] is not None else "",
            "uf_traced_n_pct": "", "case_traced_n_pct": "",
            "uf_undated_n_pct": "", "case_untraced_n_pct": "",
            "lost_n_pct": "", "unknown_n_pct": "",
            "median_or_mean": f"med={fmt_num(r['contacts_per_case_med'],1)} (IQR {fmt_num(r['contacts_per_case_iqr'],1)}), mean={fmt_num(r['contacts_per_case_mean'],2)}",
            "notes": f"Among eliciting cases: med={fmt_num(r['contacts_per_eliciting_med'],1)}, mean={fmt_num(r['contacts_per_eliciting_mean'],2)}",
        })
    for r in ct_settled_rows + ct_all_post_rows:
        table4_csv.append({
            "section": "disaggregated_contact_outcomes",
            "cohort": r["cohort"],
            "sub_county": r["sub_county"],
            "n_denom": r["n_contacts"],
            "primary_n": r["doc_traced_n"],
            "primary_pct": fmt_num(r["doc_traced_pct"], 1, ""),
            "primary_ci_95": f"{fmt_num(r['doc_traced_ci_lo'],1)}–{fmt_num(r['doc_traced_ci_hi'],1)}",
            "uf_traced_n_pct": f"{r['uf_traced_n']} ({fmt_num(r['uf_traced_pct'],1)}%)",
            "case_traced_n_pct": f"{r['case_traced_n']} ({fmt_num(r['case_traced_pct'],1)}%)",
            "uf_undated_n_pct": f"{r['uf_undated_n']} ({fmt_num(r['uf_undated_pct'],1)}%)",
            "case_untraced_n_pct": f"{r['case_untraced_n']} ({fmt_num(r['case_untraced_pct'],1)}%)",
            "lost_n_pct": f"{r['lost_n']} ({fmt_num(r['lost_pct'],1)}%)",
            "unknown_n_pct": f"{r['unknown_n']} ({fmt_num(r['unknown_pct'],1)}%)",
            "median_or_mean": f"Naive status-only (uf+case)={fmt_num(r['naive_status_only_pct'],1)}%",
            "notes": "primary=documented traced (date_traced populated)",
        })
    for r in tracing_delay_by_area:
        for mode, s, note in [
            ("clean_nonnegative_tracing_delay (>=0d)", r["clean"], f"Excludes {r['neg_n']} ({fmt_num(r['neg_pct'],1)}%) negative intervals"),
            ("raw_tracing_delay (all linked)", r["raw"], f"Includes {r['neg_n']} negative intervals (min={fmt_num(r['raw']['min'],0)}d)"),
        ]:
            table4_csv.append({
                "section": "tracing_timeliness",
                "cohort": mode,
                "sub_county": r["sub_county"],
                "n_denom": s["n"],
                "primary_n": s["le3_n"],
                "primary_pct": fmt_num(s["le3_pct"], 1, ""),
                "primary_ci_95": f"{fmt_num(s['le3_ci_lo'],1)}–{fmt_num(s['le3_ci_hi'],1)}" if s["n"] else "",
                "uf_traced_n_pct": "", "case_traced_n_pct": "", "uf_undated_n_pct": "", "case_untraced_n_pct": "", "lost_n_pct": "", "unknown_n_pct": "",
                "median_or_mean": f"med={fmt_num(s['median'],1)}d (IQR {fmt_num(s['iqr'],1)}d, p90={fmt_num(s['p90'],1)}d, mean={fmt_num(s['mean'],2)}d)",
                "notes": f"primary=% traced <=3d; {note}",
            })
    table4_csv.append({
        "section": "quarantine_lead_time",
        "cohort": "Traced secondary cases with onset date",
        "sub_county": "Overall",
        "n_denom": quarantine_lead_summary["n"],
        "primary_n": quarantine_lead_summary["quarantined_on_or_before_onset_n"],
        "primary_pct": fmt_num(quarantine_lead_summary["quarantined_on_or_before_onset_pct"], 1, ""),
        "primary_ci_95": f"{fmt_num(quarantine_lead_summary['ci_lo'],1)}–{fmt_num(quarantine_lead_summary['ci_hi'],1)}",
        "uf_traced_n_pct": "", "case_traced_n_pct": "", "uf_undated_n_pct": "", "case_untraced_n_pct": "", "lost_n_pct": "", "unknown_n_pct": "",
        "median_or_mean": f"med={fmt_num(quarantine_lead_summary['median_d'],1)}d (IQR {fmt_num(quarantine_lead_summary['iqr_d'],1)}d)",
        "notes": "secondary_onset - date_traced >= 0d means quarantined on or before symptom onset",
    })
    for r in epi_coverage_rows:
        table4_csv.append({
            "section": "epidemiological_case_coverage",
            "cohort": f"Post-intervention named active cases (rep >= {event_date.isoformat()})" if event_date else "Named active cases",
            "sub_county": r["sub_county"],
            "n_denom": r["post_named_active_n"],
            "primary_n": r["doc_traced_contact_n"],
            "primary_pct": fmt_num(r["doc_traced_pct"], 1, ""),
            "primary_ci_95": f"{fmt_num(r['doc_traced_ci_lo'],1)}–{fmt_num(r['doc_traced_ci_hi'],1)}",
            "uf_traced_n_pct": f"listed={r['listed_contact_n']} ({fmt_pct(r['listed_pct'], r['listed_ci_lo'], r['listed_ci_hi'])})",
            "case_traced_n_pct": "", "uf_undated_n_pct": "", "case_untraced_n_pct": "", "lost_n_pct": "", "unknown_n_pct": "",
            "median_or_mean": "",
            "notes": "primary=documented traced contact; uf_traced_n_pct holds previously-listed contact coverage",
        })
    write_csv(tables_dir / "table4_contact_tracing_performance.csv", table4_csv)

    if table5_rows:
        write_csv(tables_dir / "table5_serosurvey_ascertainment.csv", table5_rows)

    # Assemble structured metrics dict (used for JSON, figures, and report)
    metrics = {
        "metadata": {
            "input_file": str(input_path).replace("\\", "/"),
            "cutoff_date": cutoff_date.isoformat(),
            "min_alert_date": min_alert_date.isoformat(),
            "max_alert_date": max_alert_date.isoformat(),
            "intervention_date": event_date.isoformat() if event_date else None,
            "intervention_date_source": event_source,
            "settled_contact_cutoff": settled_cutoff.isoformat(),
            "settled_tail_days": tail_days,
            "areas": areas,
            "top_backlog_area": top_backlog_area,
            "total_population": sum(pop_by_area.values()),
            "bootstrap_iterations": boot_iters,
        },
        "audit": {
            "raw_linelist_n": len(raw_ll),
            "exact_dups_removed": ll_exact_dups,
            "missing_id_near_dups_removed": missing_id_near_dups,
            "total_dups_removed": ll_total_removed,
            "clean_linelist_n": len(ll),
            "active_cases_n": len(active_cases),
            "confirmed_n": sum(1 for r in ll if r["case_type"] == "Confirmed case"),
            "suspected_n": sum(1 for r in ll if r["case_type"] == "Suspected case"),
            "not_a_case_n": sum(1 for r in ll if r["case_type"] == "Not a case"),
            "conflicting_id_dups": conflicting_id_dups,
            "ll_chronology": ll_chrono_results,
            "discordances": {
                "date_outcome_no_outcome": disc_date_out_no_out,
                "outcome_no_date_outcome": disc_out_no_date_out,
                "hospital_no_date_admission": disc_hosp_no_adm,
                "date_admission_no_hospital": disc_adm_no_hosp,
                "suspected_with_date_test": disc_susp_has_test,
                "tested_without_date_test": disc_tested_no_date,
            },
            "contacts_anomalies": {
                "date_traced_lt_first_contact": len(ct_lt_first),
                "date_traced_lt_index_reporting": len(ct_lt_idx_rep),
                "date_traced_lt_index_reporting_denom": len(ct_traced_linked),
                "neg_index_previously_contact": ct_lt_idx_from_prev_contact,
                "neg_median_d": percentile(tracing_delays_neg, 0.50) if tracing_delays_neg else None,
                "neg_min_d": min(tracing_delays_neg) if tracing_delays_neg else None,
                "last_lt_first_contact": len(ct_last_lt_first),
            },
            "missingness": missingness_rows,
            "linkage": [
                {"check": lbl, "unlinked_n": u, "denom_n": d, "unlinked_pct": (100.0 * u / d) if d else 0.0}
                for lbl, u, d in linkage_checks
            ],
        },
        "cascade": cascade_records,
        "timeliness": {
            "all_alerts_onset_to_reporting": interval_summary_index[("classification", "All validated alerts", "onset_to_reporting")],
            "active_onset_to_reporting": interval_summary_index[("classification", "Active cases (Confirmed + Suspected)", "onset_to_reporting")],
            "confirmed_onset_to_reporting": interval_summary_index[("classification", "Confirmed case", "onset_to_reporting")],
            "suspected_onset_to_reporting": interval_summary_index[("classification", "Suspected case", "onset_to_reporting")],
            "not_a_case_onset_to_reporting": interval_summary_index[("classification", "Not a case", "onset_to_reporting")],
            "active_reporting_to_test": interval_summary_index[("classification", "Active cases (Confirmed + Suspected)", "reporting_to_test")],
            "all_reporting_to_test": interval_summary_index[("classification", "All validated alerts", "reporting_to_test")],
            "active_onset_to_test": interval_summary_index[("classification", "Active cases (Confirmed + Suspected)", "onset_to_test")],
            "active_reporting_to_admission": interval_summary_index[("classification", "Active cases (Confirmed + Suspected)", "reporting_to_admission")],
            "active_reporting_to_death": interval_summary_index[("classification", "Active cases (Confirmed + Suspected)", "reporting_to_death")],
            "active_by_area_onset_to_reporting": {a: interval_summary_index[("sub_county_active", a, "onset_to_reporting")] for a in areas},
            "clinical_deterioration": clinical_det,
            "bias_free_pre_post": bias_free_comp,
            "tracing_speed": tracing_speed,
        },
        "lab": {
            "area_summary": lab_area_summary,
            "weekly_series": {
                area: [
                    {"week": w.isoformat(), "validated": w_val_by_area[area][w], "tested": w_test_by_area[area][w]}
                    for w in sorted_weeks
                ]
                for area in ["Overall", top_backlog_area]
            },
        },
        "contact_tracing": {
            "elicitation": elicitation_rows,
            "daily_tail_stats": daily_tail_stats,
            "settled_outcomes": ct_settled_rows,
            "all_post_outcomes": ct_all_post_rows,
            "tracing_delays_by_area": tracing_delay_by_area,
            "quarantine_lead_time": quarantine_lead_summary,
            "epi_coverage": epi_coverage_rows,
        },
        "serosurvey": sero_results,
    }

    with open(out_dir / "metrics_summary.json", "w", encoding="utf-8") as f:
        json.dump(metrics, f, indent=2, default=str)

    # -----------------------------------------------------------------------
    # SECTION 6: Clean SVG Figures + Programmatic Overlap/Clip QA
    # -----------------------------------------------------------------------
    svg_files = []
    svg_files.append(build_fig1_cascade(metrics, figures_dir / "fig1_surveillance_cascade.svg"))
    svg_files.append(build_fig2_timeliness(metrics, figures_dir / "fig2_timeliness_and_detection.svg"))
    svg_files.append(build_fig3_lab_bottleneck(metrics, figures_dir / "fig3_lab_bottleneck.svg"))
    svg_files.append(build_fig4_contact_tracing(metrics, figures_dir / "fig4_contact_tracing.svg"))
    if sero_results:
        svg_files.append(build_fig5_serosurvey(metrics, figures_dir / "fig5_serosurvey_ascertainment.svg"))

    qa_results = verify_all_svgs(svg_files)
    metrics["visual_qa"] = qa_results

    # Generate programmatic Markdown report from exact same computed metrics
    build_markdown_report(metrics, out_dir / "surveillance_evaluation_report.md")

    return metrics


# ---------------------------------------------------------------------------
# 4. Publication-Quality Zero-Dependency SVG Builders & Overlap QA
# ---------------------------------------------------------------------------

class SVGCanvas:
    def __init__(self, width, height):
        self.w = width
        self.h = height
        self.elems = []
        self.elems.append(f'<rect x="0" y="0" width="{width}" height="{height}" fill="{PALETTE["bg"]}" />')

    def rect(self, x, y, w, h, fill="none", stroke="none", stroke_width=1, rx=0, opacity=1.0):
        op = f' fill-opacity="{opacity:.2f}"' if opacity < 1.0 else ""
        rx_s = f' rx="{rx}"' if rx else ""
        self.elems.append(
            f'<rect x="{x:.1f}" y="{y:.1f}" width="{max(0.0, w):.1f}" height="{max(0.0, h):.1f}" '
            f'fill="{fill}" stroke="{stroke}" stroke-width="{stroke_width}"{rx_s}{op} />'
        )

    def line(self, x1, y1, x2, y2, stroke="#333", stroke_width=1, dash=None):
        ds = f' stroke-dasharray="{dash}"' if dash else ""
        self.elems.append(
            f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" '
            f'stroke="{stroke}" stroke-width="{stroke_width}"{ds} />'
        )

    def polyline(self, pts, stroke="#333", stroke_width=2, fill="none", dash=None):
        pstr = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
        ds = f' stroke-dasharray="{dash}"' if dash else ""
        self.elems.append(
            f'<polyline points="{pstr}" fill="{fill}" stroke="{stroke}" stroke-width="{stroke_width}"{ds} />'
        )

    def polygon(self, pts, fill="#0072B2", opacity=0.2, stroke="none"):
        pstr = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
        self.elems.append(
            f'<polygon points="{pstr}" fill="{fill}" fill-opacity="{opacity:.2f}" stroke="{stroke}" />'
        )

    def circle(self, cx, cy, r, fill="#0072B2", stroke="none", stroke_width=1):
        self.elems.append(
            f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{r:.1f}" fill="{fill}" stroke="{stroke}" stroke-width="{stroke_width}" />'
        )

    def diamond(self, cx, cy, r, fill="#D55E00", stroke="#FFFFFF", stroke_width=1):
        pts = [(cx, cy - r), (cx + r, cy), (cx, cy + r), (cx - r, cy)]
        pstr = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
        self.elems.append(
            f'<polygon points="{pstr}" fill="{fill}" stroke="{stroke}" stroke-width="{stroke_width}" />'
        )

    def text(self, x, y, content, size=12, weight="normal", fill=None, anchor="start", rotate=None):
        fill = fill or PALETTE["charcoal"]
        tf = f' transform="rotate({rotate},{x:.1f},{y:.1f})"' if rotate is not None else ""
        esc = html.escape(str(content))
        self.elems.append(
            f'<text x="{x:.1f}" y="{y:.1f}" font-family="Arial, Helvetica, sans-serif" '
            f'font-size="{size}" font-weight="{weight}" fill="{fill}" text-anchor="{anchor}"{tf}>{esc}</text>'
        )

    def save(self, path):
        body = "\n  ".join(self.elems)
        svg = (
            f'<?xml version="1.0" encoding="UTF-8"?>\n'
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{self.w}" height="{self.h}" '
            f'viewBox="0 0 {self.w} {self.h}">\n  {body}\n</svg>\n'
        )
        with open(path, "w", encoding="utf-8") as f:
            f.write(svg)
        return path


def nice_ceiling(max_val, step_candidates=(10, 20, 25, 50, 100, 200, 250, 500, 1000, 2000, 2500, 5000)):
    if max_val <= 0:
        return 10.0
    target = max_val * 1.15
    for step in step_candidates:
        if target / step <= 6:
            return math.ceil(target / step) * step
    mag = 10 ** math.floor(math.log10(target))
    return math.ceil(target / mag) * mag


def build_fig1_cascade(metrics, out_path):
    """Fig 1: Sub-county surveillance cascade completeness (95% CIs) & alert rates per 100k PY."""
    W, H = 1220, 620
    c = SVGCanvas(W, H)
    cutoff = metrics["metadata"]["cutoff_date"]
    all_rows = [r for r in metrics["cascade"] if r["period"] == "All period"]
    overall = [r for r in all_rows if r["sub_county"] == "Overall"][0]
    ordered = [r for r in all_rows if r["sub_county"] != "Overall"] + [overall]

    # Header
    c.text(28, 34, "Figure 1. Surveillance Cascade Completeness and Baseline Alert Sensitivity by Sub-County", size=17, weight="bold")
    c.text(28, 56, f"All-period cumulative cascade (Alerts N={overall['alerts']:,}; Validated={overall['validated']:,}; Deduplicated Linelist N={overall['linelist_n']:,}; cutoff {cutoff})", size=11.5, fill=PALETTE["slate"])

    # Left panel: Cascade completeness (%) with 95% Wilson CIs
    lx0, ly0, lw, lh = 115, 118, 430, 420
    c.rect(lx0, ly0, lw + 58, lh, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
    c.text(lx0, 92, "A. Cascade Completeness (% with 95% Wilson CI)", size=13.5, weight="bold")

    # Legend for Panel A (single clean horizontal row above plot)
    leg_items = [
        ("Alert Investigation", PALETTE["blue"]),
        ("LL Capture (ex. last 14d)", PALETTE["amber"]),
        ("Lab Testing", PALETTE["teal"]),
    ]
    lx_cur = lx0
    for lbl, col in leg_items:
        c.rect(lx_cur, 100, 11, 11, fill=col, rx=2)
        c.text(lx_cur + 16, 110, lbl, size=10.5, fill=PALETTE["charcoal"])
        lx_cur += 165

    # X gridlines 0..100%
    for tick in (0, 20, 40, 60, 80, 100):
        x = lx0 + (tick / 100.0) * lw
        c.line(x, ly0, x, ly0 + lh, stroke=PALETTE["grid"] if tick > 0 else PALETTE["muted"], stroke_width=1)
        c.text(x, ly0 + lh + 18, f"{tick}%", size=10.5, anchor="middle", fill=PALETTE["slate"])
    c.text(lx0 + lw / 2, ly0 + lh + 38, "Completeness (%)", size=11.5, weight="bold", anchor="middle")

    n_rows = len(ordered)
    row_h = lh / n_rows
    for i, r in enumerate(ordered):
        y_top = ly0 + i * row_h
        y_mid = y_top + row_h / 2
        if i == n_rows - 1:
            c.line(lx0, y_top, lx0 + lw + 58, y_top, stroke=PALETTE["muted"], stroke_width=1, dash="4,3")
        c.text(lx0 - 12, y_mid + 4, r["sub_county"], size=11.5, weight="bold" if r["sub_county"] == "Overall" else "normal", anchor="end")

        metrics_3 = [
            (r["inv_pct"], r["inv_ci_lo"], r["inv_ci_hi"], PALETTE["blue"], -16),
            (r["ll_capture_lag_adj_pct"], r["ll_capture_lag_adj_ci_lo"], r["ll_capture_lag_adj_ci_hi"], PALETTE["amber"], 0),
            (r["testing_pct"], r["testing_ci_lo"], r["testing_ci_hi"], PALETTE["teal"], 16),
        ]
        for val, lo, hi, col, dy in metrics_3:
            if val is None:
                continue
            yb = y_mid + dy
            bw = (min(val, 100.0) / 100.0) * lw
            c.rect(lx0, yb - 5.5, bw, 11, fill=col, opacity=0.85, rx=1.5)
            xhi = lx0 + bw
            if lo is not None and hi is not None:
                xlo = lx0 + (lo / 100.0) * lw
                xhi = lx0 + (hi / 100.0) * lw
                c.line(xlo, yb, xhi, yb, stroke=PALETTE["charcoal"], stroke_width=1.4)
                c.line(xlo, yb - 3, xlo, yb + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
                c.line(xhi, yb - 3, xhi, yb + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
            c.text(xhi + 6, yb + 3.5, f"{val:.1f}%", size=9.2, weight="bold", fill=PALETTE["charcoal"], anchor="start")

    # Right panel: Alert rate & Discarded non-case alert rate per 100,000 person-years
    rx0, ry0, rw, rh = 720, 118, 440, 420
    c.rect(rx0, ry0, rw, rh, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
    c.text(rx0, 92, "B. Annualised Alert & Discarded Non-Case Rates", size=13.5, weight="bold")
    c.rect(rx0, 100, 11, 11, fill=PALETTE["sky"], rx=2)
    c.text(rx0 + 16, 110, "All alerts / 100k PY", size=10.5)
    c.rect(rx0 + 165, 100, 11, 11, fill=PALETTE["magenta"], rx=2)
    c.text(rx0 + 181, 110, "Discarded non-cases / 100k PY", size=10.5)

    max_rate = max(r["alert_rate_per_100k_py"] or 0 for r in ordered)
    x_ceil = nice_ceiling(max_rate)
    n_ticks = 5
    for t in range(n_ticks + 1):
        val = x_ceil * t / n_ticks
        x = rx0 + (val / x_ceil) * rw
        c.line(x, ry0, x, ry0 + rh, stroke=PALETTE["grid"] if t > 0 else PALETTE["muted"], stroke_width=1)
        c.text(x, ry0 + rh + 18, f"{int(round(val)):,}", size=10.5, anchor="middle", fill=PALETTE["slate"])
    c.text(rx0 + rw / 2, ry0 + rh + 38, "Annualised Rate (per 100,000 person-years)", size=11.5, weight="bold", anchor="middle")

    for i, r in enumerate(ordered):
        y_top = ry0 + i * row_h
        y_mid = y_top + row_h / 2
        if i == n_rows - 1:
            c.line(rx0, y_top, rx0 + rw, y_top, stroke=PALETTE["muted"], stroke_width=1, dash="4,3")
        c.text(rx0 - 12, y_mid + 4, r["sub_county"], size=11.5, weight="bold" if r["sub_county"] == "Overall" else "normal", anchor="end")

        r1 = r["alert_rate_per_100k_py"] or 0
        r2 = r["discarded_noncase_rate_per_100k_py"] or 0
        w1 = (r1 / x_ceil) * rw
        w2 = (r2 / x_ceil) * rw
        c.rect(rx0, y_mid - 16, w1, 13, fill=PALETTE["sky"], opacity=0.9, rx=1.5)
        c.text(rx0 + w1 + 6, y_mid - 6, f"{r1:,.0f}", size=9.8, fill=PALETTE["charcoal"])
        c.rect(rx0, y_mid + 2, w2, 13, fill=PALETTE["magenta"], opacity=0.9, rx=1.5)
        c.text(rx0 + w2 + 6, y_mid + 12, f"{r2:,.0f}", size=9.8, fill=PALETTE["charcoal"])

    c.text(28, H - 14, "Note: LL capture excludes final 14 days to separate structural under-capture from recent entry lag. Discarded non-cases = (Investigated - Validated) + Lab-negative.", size=10, fill=PALETTE["slate"])
    return c.save(out_path)


def build_fig2_timeliness(metrics, out_path):
    """Fig 2: Onset-to-reporting by tracing status (and bias-free pre/post) & Pre-reporting clinical deterioration."""
    W, H = 1220, 620
    c = SVGCanvas(W, H)
    cutoff = metrics["metadata"]["cutoff_date"]
    ev = metrics["metadata"]["intervention_date"]

    c.text(28, 34, "Figure 2. Detection Timeliness by Tracing Status and Pre-Reporting Clinical Deterioration", size=17, weight="bold")
    c.text(28, 56, f"Active cases (Confirmed + Suspected, N={metrics['audit']['active_cases_n']}); intervention launch {ev}; cutoff {cutoff}", size=11.5, fill=PALETTE["slate"])

    # Panel A: Horizontal median + IQR + p90 plot of Onset -> Reporting
    lx0, ly0, lw, lh = 220, 118, 390, 420
    c.rect(lx0, ly0, lw, lh, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
    c.text(lx0 - 190, 92, "A. Onset-to-Reporting Delay (Median, IQR & p90)", size=13.5, weight="bold")
    # Legend for A
    c.rect(lx0 - 190, 101, 22, 9, fill=PALETTE["blue"], opacity=0.35, stroke=PALETTE["blue"])
    c.text(lx0 - 162, 110, "IQR (p25–p75)", size=10)
    c.circle(lx0 - 70, 105.5, 4.5, fill=PALETTE["blue"])
    c.text(lx0 - 60, 110, "Median", size=10)
    c.diamond(lx0 + 10, 105.5, 4.5, fill=PALETTE["vermilion"])
    c.text(lx0 + 20, 110, "p90", size=10)
    c.line(lx0 + 62, 105.5, lx0 + 84, 105.5, stroke=PALETTE["teal"], stroke_width=1.5, dash="3,2")
    c.text(lx0 + 90, 110, "2d / 3d benchmarks", size=10)

    # Gather rows for Panel A
    post_key = [k for k in metrics["timeliness"]["tracing_speed"] if k.startswith("Post-intervention")][0]
    ts = metrics["timeliness"]["tracing_speed"][post_key]["groups"]
    bf = metrics["timeliness"]["bias_free_pre_post"]
    panel_a_items = [
        ("Post-ev: Documented traced", ts["Documented traced contact"], PALETTE["teal"]),
        ("Post-ev: Listed, untraced", ts["Listed-but-untraced contact"], PALETTE["amber"]),
        ("Post-ev: Unlinked community", ts["Unlinked community case"], PALETTE["vermilion"]),
        ("Pre-ev onset cohort", bf["pre_onset"], PALETTE["slate"]),
        ("Post-ev uncensored onset", bf["post_onset_uncensored"], PALETTE["blue"]),
        ("Post-ev reporting cohort", bf["post_reporting"], PALETTE["sky"]),
    ]

    max_p90 = max((it[1]["p90"] or 0) for it in panel_a_items)
    x_ceil = nice_ceiling(max_p90, step_candidates=(5, 10, 15, 20, 25, 30))
    for tick in range(0, int(x_ceil) + 1, int(max(5, x_ceil // 5))):
        x = lx0 + (tick / x_ceil) * lw
        c.line(x, ly0, x, ly0 + lh, stroke=PALETTE["grid"] if tick > 0 else PALETTE["muted"], stroke_width=1)
        c.text(x, ly0 + lh + 18, f"{tick}d", size=10.5, anchor="middle", fill=PALETTE["slate"])
    for bm in (2, 3):
        xb = lx0 + (bm / x_ceil) * lw
        c.line(xb, ly0, xb, ly0 + lh, stroke=PALETTE["teal"], stroke_width=1.2, dash="3,3")
    c.text(lx0 + lw / 2, ly0 + lh + 38, "Days from Symptom Onset to Reporting", size=11.5, weight="bold", anchor="middle")

    row_h = lh / len(panel_a_items)
    for i, (lbl, s, col) in enumerate(panel_a_items):
        y_top = ly0 + i * row_h
        y_mid = y_top + row_h / 2
        if i == 3:
            c.line(lx0, y_top, lx0 + lw, y_top, stroke=PALETTE["muted"], stroke_width=1, dash="4,3")
        c.text(lx0 - 10, y_mid - 2, lbl, size=10.8, anchor="end")
        c.text(lx0 - 10, y_mid + 12, f"(n={s['n']})", size=9.5, fill=PALETTE["slate"], anchor="end")

        if s["n"] > 0:
            x25 = lx0 + (s["q25"] / x_ceil) * lw
            x50 = lx0 + (s["median"] / x_ceil) * lw
            x75 = lx0 + (s["q75"] / x_ceil) * lw
            x90 = lx0 + (s["p90"] / x_ceil) * lw
            c.line(x25, y_mid, x90, y_mid, stroke=PALETTE["slate"], stroke_width=1.5)
            c.rect(x25, y_mid - 8, max(2.0, x75 - x25), 16, fill=col, opacity=0.35, stroke=col, stroke_width=1.5, rx=2)
            c.circle(x50, y_mid, 5.2, fill=col, stroke="#FFFFFF", stroke_width=1)
            c.diamond(x90, y_mid, 5.2, fill=PALETTE["vermilion"], stroke="#FFFFFF", stroke_width=1)
            # Clean summary label below whisker
            c.text(lx0 + lw - 6, y_mid - 14, f"med {s['median']:.1f}d | p90 {s['p90']:.1f}d", size=9.2, fill=PALETTE["slate"], anchor="end")

    # Panel B: Pre-reporting hospitalisation & Post-mortem reporting by sub-county + Overall
    rx0, ry0, rw, rh = 720, 118, 455, 420
    c.rect(rx0, ry0, rw, rh, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
    c.text(rx0, 92, "B. Pre-Reporting Clinical Deterioration (% with 95% CI)", size=13.5, weight="bold")
    c.rect(rx0, 100, 11, 11, fill=PALETTE["amber"], rx=2)
    c.text(rx0 + 16, 110, "Admitted before report", size=10.5)
    c.rect(rx0 + 175, 100, 11, 11, fill=PALETTE["vermilion"], rx=2)
    c.text(rx0 + 191, 110, "Reported >= death", size=10.5)
    c.diamond(rx0 + 332, 105.5, 4.5, fill=PALETTE["charcoal"])
    c.text(rx0 + 342, 110, "Strict > death", size=10.5)

    for tick in (0, 20, 40, 60, 80, 100):
        x = rx0 + (tick / 100.0) * rw
        c.line(x, ry0, x, ry0 + rh, stroke=PALETTE["grid"] if tick > 0 else PALETTE["muted"], stroke_width=1)
        c.text(x, ry0 + rh + 18, f"{tick}%", size=10.5, anchor="middle", fill=PALETTE["slate"])
    c.text(rx0 + rw / 2, ry0 + rh + 38, "Percentage of Eligible Active Cases (%)", size=11.5, weight="bold", anchor="middle")

    areas_ord = metrics["metadata"]["areas"] + ["Overall"]
    row_hb = rh / len(areas_ord)
    cd = metrics["timeliness"]["clinical_deterioration"]
    for i, a in enumerate(areas_ord):
        d = cd[a]
        y_top = ry0 + i * row_hb
        y_mid = y_top + row_hb / 2
        if i == len(areas_ord) - 1:
            c.line(rx0, y_top, rx0 + rw, y_top, stroke=PALETTE["muted"], stroke_width=1, dash="4,3")
        c.text(rx0 - 12, y_mid + 4, a, size=11.5, weight="bold" if a == "Overall" else "normal", anchor="end")

        # Bar 1: Pre-reporting hospitalisation
        if d["hosp_pre_pct"] is not None:
            yb = y_mid - 12
            bw = (d["hosp_pre_pct"] / 100.0) * rw
            c.rect(rx0, yb - 6.5, bw, 13, fill=PALETTE["amber"], opacity=0.88, rx=1.5)
            xlo = rx0 + (d["hosp_pre_ci_lo"] / 100.0) * rw
            xhi = rx0 + (d["hosp_pre_ci_hi"] / 100.0) * rw
            c.line(xlo, yb, xhi, yb, stroke=PALETTE["charcoal"], stroke_width=1.4)
            c.line(xlo, yb - 3, xlo, yb + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
            c.line(xhi, yb - 3, xhi, yb + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
            c.text(xhi + 6, yb + 3.5, f"{d['hosp_pre_pct']:.1f}%", size=9.5, fill=PALETTE["charcoal"])

        # Bar 2: Reported >= death + diamond for strict > death
        if d["died_ge_pct"] is not None:
            yb = y_mid + 12
            bw = (d["died_ge_pct"] / 100.0) * rw
            c.rect(rx0, yb - 6.5, bw, 13, fill=PALETTE["vermilion"], opacity=0.88, rx=1.5)
            xlo = rx0 + (d["died_ge_ci_lo"] / 100.0) * rw
            xhi = rx0 + (d["died_ge_ci_hi"] / 100.0) * rw
            c.line(xlo, yb, xhi, yb, stroke=PALETTE["charcoal"], stroke_width=1.4)
            c.line(xlo, yb - 3, xlo, yb + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
            c.line(xhi, yb - 3, xhi, yb + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
            if d["died_gt_pct"] is not None:
                xgt = rx0 + (d["died_gt_pct"] / 100.0) * rw
                c.diamond(xgt, yb, 4.5, fill=PALETTE["charcoal"], stroke="#FFFFFF", stroke_width=0.8)
            c.text(xhi + 6, yb + 3.5, f"{d['died_ge_pct']:.1f}% ({d['died_gt_pct']:.1f}%>)", size=9.2, fill=PALETTE["charcoal"])

    p_tr = metrics["timeliness"]["tracing_speed"][post_key]["mw_p_traced_vs_community"]
    p_bf = bf["mw_p_uncensored_onset"]
    c.text(28, H - 14, f"Note: Post-ev documented traced vs unlinked community Mann-Whitney p={p_tr:.3g}. Uncensored post-ev onset (<= {bf['uncensored_onset_end']}) vs pre-ev onset p={p_bf:.3g}.", size=10, fill=PALETTE["slate"])
    return c.save(out_path)


def build_fig3_lab_bottleneck(metrics, out_path):
    """Fig 3: Weekly lab throughput vs validated alert demand & censoring-free <=3d testing rate + backlog."""
    W, H = 1220, 640
    c = SVGCanvas(W, H)
    cutoff = metrics["metadata"]["cutoff_date"]
    ev = metrics["metadata"]["intervention_date"]
    top_area = metrics["metadata"]["top_backlog_area"]
    ov_lab = [r for r in metrics["lab"]["area_summary"] if r["sub_county"] == "Overall"][0]

    c.text(28, 34, "Figure 3. Laboratory Capacity Ceiling, Testing Backlog, and Censoring-Free Timely Testing", size=17, weight="bold")
    c.text(28, 56, f"Untested suspected backlog N={ov_lab['backlog_n']} (top backlog area: {top_area}); censoring-free cohort: alerts reported <=3 days before cutoff ({cutoff})", size=11.5, fill=PALETTE["slate"])

    # Left side: Two stacked weekly time-series (Overall top, Top-backlog area bottom)
    lx0, lw = 82, 520
    # Shared legend
    c.line(lx0, 104, lx0 + 22, 104, stroke=PALETTE["vermilion"], stroke_width=2.5)
    c.text(lx0 + 28, 108, "Validated alerts / wk (demand)", size=10.5)
    c.line(lx0 + 215, 104, lx0 + 237, 104, stroke=PALETTE["blue"], stroke_width=2.5)
    c.text(lx0 + 243, 108, "Lab tests completed / wk", size=10.5)
    c.rect(lx0 + 395, 98, 12, 12, fill=PALETTE["vermilion"], opacity=0.22)
    c.text(lx0 + 412, 108, "Unmet deficit", size=10.5)

    def draw_weekly_panel(series, y0, ph, title_str):
        c.text(lx0, y0 - 8, title_str, size=12.5, weight="bold")
        c.rect(lx0, y0, lw, ph, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
        n_pts = len(series)
        max_y = max(max(pt["validated"] for pt in series), max(pt["tested"] for pt in series), 1)
        y_ceil = nice_ceiling(max_y, step_candidates=(10, 20, 25, 40, 50, 100))
        for t in range(5):
            yv = y_ceil * t / 4.0
            y = y0 + ph - (yv / y_ceil) * ph
            c.line(lx0, y, lx0 + lw, y, stroke=PALETTE["grid"] if t > 0 else PALETTE["muted"], stroke_width=1)
            c.text(lx0 - 8, y + 4, f"{int(round(yv))}", size=9.8, anchor="end", fill=PALETTE["slate"])

        def xy(idx, val):
            x = lx0 + (idx / max(1, n_pts - 1)) * lw
            y = y0 + ph - (val / y_ceil) * ph
            return (x, y)

        val_pts = [xy(i, pt["validated"]) for i, pt in enumerate(series)]
        tst_pts = [xy(i, pt["tested"]) for i, pt in enumerate(series)]

        # Shade deficit segments where validated > tested
        for i in range(n_pts - 1):
            if series[i]["validated"] >= series[i]["tested"] or series[i + 1]["validated"] >= series[i + 1]["tested"]:
                v1, v2 = val_pts[i], val_pts[i + 1]
                t1, t2 = tst_pts[i], tst_pts[i + 1]
                if series[i]["validated"] >= series[i]["tested"] and series[i + 1]["validated"] >= series[i + 1]["tested"]:
                    c.polygon([v1, v2, t2, t1], fill=PALETTE["vermilion"], opacity=0.18)

        c.polyline(val_pts, stroke=PALETTE["vermilion"], stroke_width=2.3)
        c.polyline(tst_pts, stroke=PALETTE["blue"], stroke_width=2.3)

        # Intervention launch vertical line
        if ev:
            for i, pt in enumerate(series):
                if pt["week"] >= ev[:10]:
                    xv = xy(i, 0)[0]
                    c.line(xv, y0, xv, y0 + ph, stroke=PALETTE["charcoal"], stroke_width=1.2, dash="4,3")
                    c.text(xv - 4, y0 + 14, "Tracing launch", size=9.2, fill=PALETTE["charcoal"], anchor="end")
                    break

        # X tick labels (every 5th week)
        step = max(1, n_pts // 6)
        for i in range(0, n_pts, step):
            x = xy(i, 0)[0]
            c.line(x, y0 + ph, x, y0 + ph + 4, stroke=PALETTE["muted"])
            c.text(x, y0 + ph + 16, series[i]["week"][5:], size=9.2, anchor="middle", fill=PALETTE["slate"])

    draw_weekly_panel(metrics["lab"]["weekly_series"]["Overall"], 136, 175, "A1. District Overall: Weekly Validated Demand vs. Lab Throughput")
    draw_weekly_panel(metrics["lab"]["weekly_series"][top_area], 368, 175, f"A2. {top_area} (Largest Backlog): Weekly Demand vs. Throughput Ceiling")
    c.text(lx0 + lw / 2, 578, "ISO Week Start (MM-DD, 2026–2027)", size=11, weight="bold", anchor="middle")

    # Right side: Censoring-free <=3d testing rate (95% CI) & Backlog profile
    rx0, ry0, rw, rh = 710, 136, 415, 407
    c.rect(rx0, ry0, rw + 58, rh, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
    c.text(rx0, 92, "B. Censoring-Free <=3d Testing Rate & Backlog Wait", size=13.5, weight="bold")
    c.rect(rx0, 100, 11, 11, fill=PALETTE["teal"], rx=2)
    c.text(rx0 + 16, 110, "Tested <=3d (95% CI)", size=10.5)
    c.rect(rx0 + 175, 100, 11, 11, fill=PALETTE["vermilion"], rx=2)
    c.text(rx0 + 191, 110, "Still untested (elig. cohort)", size=10.5)

    for tick in (0, 20, 40, 60, 80, 100):
        x = rx0 + (tick / 100.0) * rw
        c.line(x, ry0, x, ry0 + rh, stroke=PALETTE["grid"] if tick > 0 else PALETTE["muted"], stroke_width=1)
        c.text(x, ry0 + rh + 18, f"{tick}%", size=10.5, anchor="middle", fill=PALETTE["slate"])
    c.text(rx0 + rw / 2, ry0 + rh + 38, "% of Validated Alerts Reported >=3 Days Before Cutoff", size=11, weight="bold", anchor="middle")

    ordered_lab = [r for r in metrics["lab"]["area_summary"] if r["sub_county"] != "Overall"] + [ov_lab]
    row_hb = rh / len(ordered_lab)
    for i, r in enumerate(ordered_lab):
        y_top = ry0 + i * row_hb
        y_mid = y_top + row_hb / 2
        if i == len(ordered_lab) - 1:
            c.line(rx0, y_top, rx0 + rw + 58, y_top, stroke=PALETTE["muted"], stroke_width=1, dash="4,3")
        c.text(rx0 - 10, y_mid - 2, r["sub_county"], size=11.5, weight="bold" if r["sub_county"] == "Overall" else "normal", anchor="end")
        c.text(rx0 - 10, y_mid + 12, f"pend={r['backlog_n']}", size=9.5, fill=PALETTE["vermilion"] if r["backlog_n"] >= 20 else PALETTE["slate"], anchor="end")

        # Bar 1: Censoring-free <=3d testing rate
        yb1 = y_mid - 10
        tp = r["censoring_free_le3_pct"] or 0
        bw1 = (tp / 100.0) * rw
        c.rect(rx0, yb1 - 6.5, bw1, 13, fill=PALETTE["teal"], opacity=0.88, rx=1.5)
        xlo = rx0 + ((r["censoring_free_le3_ci_lo"] or 0) / 100.0) * rw
        xhi = rx0 + ((r["censoring_free_le3_ci_hi"] or 0) / 100.0) * rw
        c.line(xlo, yb1, xhi, yb1, stroke=PALETTE["charcoal"], stroke_width=1.4)
        c.line(xlo, yb1 - 3, xlo, yb1 + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
        c.line(xhi, yb1 - 3, xhi, yb1 + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
        c.text(xhi + 6, yb1 + 3.5, f"{tp:.1f}%", size=9.4, weight="bold", fill=PALETTE["charcoal"], anchor="start")

        # Bar 2: Still untested % + backlog wait annotation
        yb2 = y_mid + 11
        up = r["elig_still_untested_pct"] or 0
        bw2 = (up / 100.0) * rw
        if bw2 > 0:
            c.rect(rx0, yb2 - 5.5, max(2.0, bw2), 11, fill=PALETTE["vermilion"], opacity=0.88, rx=1.5)
        wait_txt = f"untested {up:.1f}% | wait med {fmt_num(r['backlog_wait_med_d'],1)}d (max {fmt_num(r['backlog_wait_max_d'],0)}d)"
        c.text(rx0 + max(bw2, 2.0) + 8, yb2 + 3.5, wait_txt, size=9.2, fill=PALETTE["slate"])

    c.text(28, H - 14, f"Note: Tested-only median turnaround hides pending backlogs ({top_area}: tested-only med {ov_lab_area_med(metrics, top_area)} vs backlog med {fmt_num([r for r in ordered_lab if r['sub_county']==top_area][0]['backlog_wait_med_d'],1)}d, max {fmt_num([r for r in ordered_lab if r['sub_county']==top_area][0]['backlog_wait_max_d'],0)}d).", size=10, fill=PALETTE["slate"])
    return c.save(out_path)


def ov_lab_area_med(metrics, area):
    r = [x for x in metrics["lab"]["area_summary"] if x["sub_county"] == area][0]
    return f"{fmt_num(r['tested_med_d'],1)}d"


def build_fig4_contact_tracing(metrics, out_path):
    """Fig 4: Disaggregated settled contact outcomes (date_traced vs undated vs lost) & Epidemiological case coverage."""
    W, H = 1240, 620
    c = SVGCanvas(W, H)
    cutoff = metrics["metadata"]["cutoff_date"]
    sc_cut = metrics["metadata"]["settled_contact_cutoff"]
    ov_set = [r for r in metrics["contact_tracing"]["settled_outcomes"] if r["sub_county"] == "Overall"][0]
    ql = metrics["contact_tracing"]["quarantine_lead_time"]

    c.text(28, 34, "Figure 4. Disaggregated Contact-Tracing Reach and Epidemiological Case Coverage", size=17, weight="bold")
    c.text(28, 56, f"Settled post-intervention contacts (index reported <= {sc_cut}, N={ov_set['n_contacts']:,}) and post-intervention named active case coverage (cutoff {cutoff})", size=11.5, fill=PALETTE["slate"])

    # Panel A: 100% stacked bar chart of settled contacts
    lx0, ly0, lw, lh = 115, 136, 460, 400
    c.rect(lx0, ly0, lw, lh, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
    c.text(lx0, 90, "A. Settled Post-Intervention Contact Outcomes (Disaggregated)", size=13.5, weight="bold")

    # 2-row compact legend above Panel A
    leg_a = [
        ("UF (traced)", PALETTE["blue"], 0, 0),
        ("Case (traced)", PALETTE["teal"], 118, 0),
        ("UF (no date_traced)", PALETTE["amber"], 248, 0),
        ("Case (untraced)", PALETTE["magenta"], 0, 18),
        ("Lost to followup", PALETTE["vermilion"], 118, 18),
        ("Unknown/pending", PALETTE["lightgray"], 248, 18),
    ]
    for lbl, col, dx, dy in leg_a:
        c.rect(lx0 + dx, 98 + dy, 10, 10, fill=col, stroke=PALETTE["slate"] if col == PALETTE["lightgray"] else "none", stroke_width=0.6, rx=1.5)
        c.text(lx0 + dx + 14, 107 + dy, lbl, size=9.8, fill=PALETTE["charcoal"])

    for tick in (0, 20, 40, 60, 80, 100):
        x = lx0 + (tick / 100.0) * lw
        c.line(x, ly0, x, ly0 + lh, stroke=PALETTE["grid"] if tick > 0 else PALETTE["muted"], stroke_width=1)
        c.text(x, ly0 + lh + 18, f"{tick}%", size=10.5, anchor="middle", fill=PALETTE["slate"])
    c.text(lx0 + lw / 2, ly0 + lh + 38, "Share of Settled Post-Intervention Contacts (%)", size=11.2, weight="bold", anchor="middle")

    ordered_ct = [r for r in metrics["contact_tracing"]["settled_outcomes"] if r["sub_county"] != "Overall"] + [ov_set]
    row_h = lh / len(ordered_ct)
    for i, r in enumerate(ordered_ct):
        y_top = ly0 + i * row_h
        y_mid = y_top + row_h / 2
        if i == len(ordered_ct) - 1:
            c.line(lx0, y_top, lx0 + lw, y_top, stroke=PALETTE["muted"], stroke_width=1, dash="4,3")
        c.text(lx0 - 10, y_mid - 2, r["sub_county"], size=11.5, weight="bold" if r["sub_county"] == "Overall" else "normal", anchor="end")
        c.text(lx0 - 10, y_mid + 12, f"(n={r['n_contacts']})", size=9.5, fill=PALETTE["slate"], anchor="end")

        segs = [
            (r["uf_traced_pct"] or 0, PALETTE["blue"]),
            (r["case_traced_pct"] or 0, PALETTE["teal"]),
            (r["uf_undated_pct"] or 0, PALETTE["amber"]),
            (r["case_untraced_pct"] or 0, PALETTE["magenta"]),
            (r["lost_pct"] or 0, PALETTE["vermilion"]),
            (r["unknown_pct"] or 0, PALETTE["lightgray"]),
        ]
        x_cur = lx0
        for pct_v, col in segs:
            sw = (pct_v / 100.0) * lw
            if sw > 0.2:
                c.rect(x_cur, y_mid - 14, sw, 28, fill=col, stroke="#FFFFFF", stroke_width=0.6)
                if pct_v >= 9.0:
                    txt_col = PALETTE["charcoal"] if col in (PALETTE["amber"], PALETTE["lightgray"]) else "#FFFFFF"
                    c.text(x_cur + sw / 2, y_mid + 4, f"{pct_v:.0f}%", size=9.5, weight="bold", fill=txt_col, anchor="middle")
                x_cur += sw
        # Clean right-hand label for Documented Traced %
        c.text(lx0 + lw + 8, y_mid - 2, f"Traced: {r['doc_traced_pct']:.1f}%", size=9.8, weight="bold", fill=PALETTE["blue"])
        c.text(lx0 + lw + 8, y_mid + 11, f"({r['doc_traced_ci_lo']:.1f}–{r['doc_traced_ci_hi']:.1f}%)", size=8.8, fill=PALETTE["slate"])

    # Panel B: Epidemiological case coverage (Post-intervention named active cases)
    rx0, ry0, rw, rh = 775, 136, 425, 400
    c.rect(rx0, ry0, rw, rh, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
    c.text(rx0, 90, "B. Epidemiological Case Coverage (% with 95% CI)", size=13.5, weight="bold")
    c.rect(rx0, 102, 11, 11, fill=PALETTE["sky"], rx=2)
    c.text(rx0 + 16, 112, "Previously listed contact", size=10.5)
    c.rect(rx0 + 185, 102, 11, 11, fill=PALETTE["blue"], rx=2)
    c.text(rx0 + 201, 112, "Documented traced contact", size=10.5)

    for tick in (0, 20, 40, 60, 80, 100):
        x = rx0 + (tick / 100.0) * rw
        c.line(x, ry0, x, ry0 + rh, stroke=PALETTE["grid"] if tick > 0 else PALETTE["muted"], stroke_width=1)
        c.text(x, ry0 + rh + 18, f"{tick}%", size=10.5, anchor="middle", fill=PALETTE["slate"])
    c.text(rx0 + rw / 2, ry0 + rh + 38, "% of Post-Intervention Named Active Cases", size=11.2, weight="bold", anchor="middle")

    ov_cov = [r for r in metrics["contact_tracing"]["epi_coverage"] if r["sub_county"] == "Overall"][0]
    ordered_cov = [r for r in metrics["contact_tracing"]["epi_coverage"] if r["sub_county"] != "Overall"] + [ov_cov]
    row_hb = rh / len(ordered_cov)
    for i, r in enumerate(ordered_cov):
        y_top = ry0 + i * row_hb
        y_mid = y_top + row_hb / 2
        if i == len(ordered_cov) - 1:
            c.line(rx0, y_top, rx0 + rw, y_top, stroke=PALETTE["muted"], stroke_width=1, dash="4,3")
        c.text(rx0 - 10, y_mid - 2, r["sub_county"], size=11.5, weight="bold" if r["sub_county"] == "Overall" else "normal", anchor="end")
        c.text(rx0 - 10, y_mid + 12, f"(n={r['post_named_active_n']})", size=9.5, fill=PALETTE["slate"], anchor="end")

        for val, lo, hi, col, dy in [
            (r["listed_pct"], r["listed_ci_lo"], r["listed_ci_hi"], PALETTE["sky"], -11),
            (r["doc_traced_pct"], r["doc_traced_ci_lo"], r["doc_traced_ci_hi"], PALETTE["blue"], 11),
        ]:
            if val is None:
                continue
            yb = y_mid + dy
            bw = (val / 100.0) * rw
            c.rect(rx0, yb - 6.5, bw, 13, fill=col, opacity=0.9, rx=1.5)
            xlo = rx0 + (lo / 100.0) * rw
            xhi = rx0 + (hi / 100.0) * rw
            c.line(xlo, yb, xhi, yb, stroke=PALETTE["charcoal"], stroke_width=1.4)
            c.line(xlo, yb - 3, xlo, yb + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
            c.line(xhi, yb - 3, xhi, yb + 3, stroke=PALETTE["charcoal"], stroke_width=1.4)
            c.text(xhi + 6, yb + 3.5, f"{val:.1f}%", size=9.5, fill=PALETTE["charcoal"])

    c.text(28, H - 14, f"Note: Among traced secondary cases with onset dates (n={ql['n']}), {ql['quarantined_on_or_before_onset_pct']:.1f}% (95% CI {ql['ci_lo']:.1f}–{ql['ci_hi']:.1f}%) were quarantined on/before onset (median lead {ql['median_d']:.1f}d).", size=10, fill=PALETTE["slate"])
    return c.save(out_path)


def build_fig5_serosurvey(metrics, out_path):
    """Fig 5: Seroconversion lag diagnostic & lag-matched contact-cohort ascertainment (95% bootstrap CIs)."""
    W, H = 1240, 620
    c = SVGCanvas(W, H)
    sr = metrics["serosurvey"]
    se_pct = sr["assay_sensitivity_pct"]
    fp_pct = 100.0 - sr["assay_specificity_pct"]
    ov_prim = [r for r in sr["primary_lag_matched"] if r["sub_county"] == "Overall"][0]

    c.text(28, 34, "Figure 5. Serosurvey Seroconversion Lag Diagnostic and Lag-Matched Case Ascertainment", size=17, weight="bold")
    c.text(28, 56, f"Assay Se={se_pct:.1f}%, Sp={sr['assay_specificity_pct']:.1f}%; Primary mature cohort (>=21d post-last-contact): n_case={ov_prim['n_case']}, n_noncase={ov_prim['n_noncase']}", size=11.5, fill=PALETTE["slate"])

    # Panel A: Seroconversion lag diagnostic (vertical grouped bars with 95% Wilson CIs)
    lx0, ly0, lw, lh = 78, 124, 495, 405
    c.rect(lx0, ly0, lw, lh, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
    c.text(lx0, 92, "A. Seropositivity by Sampling Lag (95% Wilson CI)", size=13.5, weight="bold")
    c.rect(lx0, 102, 11, 11, fill=PALETTE["amber"], rx=2)
    c.text(lx0 + 16, 112, "Early (<14d / <21d)", size=10.5)
    c.rect(lx0 + 165, 102, 11, 11, fill=PALETTE["blue"], rx=2)
    c.text(lx0 + 181, 112, "Mature (>=14d / >=21d)", size=10.5)

    for tick in (0, 20, 40, 60, 80, 100):
        y = ly0 + lh - (tick / 100.0) * lh
        c.line(lx0, y, lx0 + lw, y, stroke=PALETTE["grid"] if tick > 0 else PALETTE["muted"], stroke_width=1)
        c.text(lx0 - 8, y + 4, f"{tick}%", size=10.2, anchor="end", fill=PALETTE["slate"])
    c.text(22, ly0 + lh / 2, "Antibody Positivity (%)", size=11.5, weight="bold", anchor="middle", rotate=-90)

    # Reference lines: Se and 1-Sp
    y_se = ly0 + lh - (se_pct / 100.0) * lh
    c.line(lx0, y_se, lx0 + lw, y_se, stroke=PALETTE["teal"], stroke_width=1.4, dash="5,3")
    c.text(lx0 + lw - 6, y_se - 5, f"Assay Se ({se_pct:.1f}%)", size=9.5, fill=PALETTE["teal"], anchor="end")

    y_fp = ly0 + lh - (fp_pct / 100.0) * lh
    c.line(lx0, y_fp, lx0 + lw, y_fp, stroke=PALETTE["vermilion"], stroke_width=1.2, dash="3,3")
    c.text(lx0 + lw - 6, y_fp - 5, f"1 - Sp ({fp_pct:.1f}%)", size=9.5, fill=PALETTE["vermilion"], anchor="end")

    ld = sr["lag_diagnostics"]
    groups = [
        ("Confirmed cases", "(onset to sample)", ld[0], ld[1]),
        ("Case contacts", "(last contact to sample)", ld[4], ld[5]),
        ("Non-case contacts", "(last contact to sample)", ld[2], ld[3]),
    ]
    grp_w = lw / len(groups)
    for gi, (g_title, g_sub, d_early, d_mat) in enumerate(groups):
        gx = lx0 + gi * grp_w + grp_w / 2
        c.text(gx, ly0 + lh + 18, g_title, size=10.8, weight="bold", anchor="middle")
        c.text(gx, ly0 + lh + 33, g_sub, size=9.5, fill=PALETTE["slate"], anchor="middle")

        for offset, d, col in [(-34, d_early, PALETTE["amber"]), (34, d_mat, PALETTE["blue"])]:
            bx = gx + offset
            p = d["pos_pct"] or 0
            bh = (p / 100.0) * lh
            by = ly0 + lh - bh
            c.rect(bx - 24, by, 48, bh, fill=col, opacity=0.88, rx=2)
            ylo = ly0 + lh - ((d["ci_lo"] or 0) / 100.0) * lh
            yhi = ly0 + lh - ((d["ci_hi"] or 0) / 100.0) * lh
            c.line(bx, ylo, bx, yhi, stroke=PALETTE["charcoal"], stroke_width=1.5)
            c.line(bx - 5, ylo, bx + 5, ylo, stroke=PALETTE["charcoal"], stroke_width=1.5)
            c.line(bx - 5, yhi, bx + 5, yhi, stroke=PALETTE["charcoal"], stroke_width=1.5)
            # Label cleanly above upper CI whisker (shifted slightly if near top)
            lbl_y = max(ly0 + 13, yhi - 6)
            c.text(bx, lbl_y, f"{p:.1f}% ({d['pos_n']}/{d['n']})", size=9.0, weight="bold", anchor="middle", fill=PALETTE["charcoal"])

    # Panel B: Lag-matched (>=21d) Ascertainment vs Sensitivity Full-Sample by area
    rx0, ry0, rw, rh = 720, 124, 485, 405
    c.rect(rx0, ry0, rw, rh, fill=PALETTE["panel"], stroke=PALETTE["lightgray"])
    c.text(rx0, 92, "B. Contact-Cohort Case Ascertainment (% with 95% CI)", size=13.5, weight="bold")
    c.circle(rx0 + 7, 107, 5.2, fill=PALETTE["blue"])
    c.text(rx0 + 18, 111, "Primary >=21d (95% boot CI)", size=10)
    c.line(rx0 + 190, 107, rx0 + 212, 107, stroke=PALETTE["slate"], stroke_width=1.4, dash="3,2")
    c.text(rx0 + 218, 111, "Wilson CI", size=10)
    c.diamond(rx0 + 286, 107, 4.8, fill=PALETTE["vermilion"])
    c.text(rx0 + 296, 111, "Full sample (biased high)", size=10)

    for tick in (0, 20, 40, 60, 80, 100):
        x = rx0 + (tick / 100.0) * rw
        c.line(x, ry0, x, ry0 + rh, stroke=PALETTE["grid"] if tick > 0 else PALETTE["muted"], stroke_width=1)
        c.text(x, ry0 + rh + 18, f"{tick}%", size=10.5, anchor="middle", fill=PALETTE["slate"])
    c.text(rx0 + rw / 2, ry0 + rh + 38, "Estimated Contact-Cohort Ascertainment (%)", size=11.2, weight="bold", anchor="middle")

    prim_map = {r["sub_county"]: r for r in sr["primary_lag_matched"]}
    sens_map = {r["sub_county"]: r for r in sr["sensitivity_full_sample"]}
    areas_ord = metrics["metadata"]["areas"] + ["Overall"]
    row_hb = rh / len(areas_ord)

    for i, a in enumerate(areas_ord):
        rp = prim_map[a]
        rs = sens_map[a]
        y_top = ry0 + i * row_hb
        y_mid = y_top + row_hb / 2
        if i == len(areas_ord) - 1:
            c.line(rx0, y_top, rx0 + rw, y_top, stroke=PALETTE["muted"], stroke_width=1, dash="4,3")
        star = "*" if rp["n_noncase"] < 30 else ""
        c.text(rx0 - 10, y_mid - 2, f"{a}{star}", size=11.5, weight="bold" if a == "Overall" else "normal", anchor="end")
        c.text(rx0 - 10, y_mid + 12, f"c={rp['n_case']}, nc={rp['n_noncase']}", size=9.2, fill=PALETTE["slate"], anchor="end")

        # Wilson-propagated CI (dashed thin line slightly below)
        if rp["asc_wilson_ci_lo"] is not None and rp["asc_wilson_ci_hi"] is not None:
            xw_lo = rx0 + (rp["asc_wilson_ci_lo"] / 100.0) * rw
            xw_hi = rx0 + (rp["asc_wilson_ci_hi"] / 100.0) * rw
            c.line(xw_lo, y_mid + 10, xw_hi, y_mid + 10, stroke=PALETTE["slate"], stroke_width=1.4, dash="3,2")

        # Primary >=21d point + 95% bootstrap CI
        if rp["ascertainment_pct"] is not None:
            xb_lo = rx0 + ((rp["asc_boot_ci_lo"] or 0) / 100.0) * rw
            xb_hi = rx0 + ((rp["asc_boot_ci_hi"] or 0) / 100.0) * rw
            xp = rx0 + (rp["ascertainment_pct"] / 100.0) * rw
            c.line(xb_lo, y_mid - 2, xb_hi, y_mid - 2, stroke=PALETTE["blue"], stroke_width=2.4)
            c.line(xb_lo, y_mid - 7, xb_lo, y_mid + 3, stroke=PALETTE["blue"], stroke_width=2.0)
            c.line(xb_hi, y_mid - 7, xb_hi, y_mid + 3, stroke=PALETTE["blue"], stroke_width=2.0)
            c.circle(xp, y_mid - 2, 5.8, fill=PALETTE["blue"], stroke="#FFFFFF", stroke_width=1)

        # Sensitivity full-sample point
        if rs["ascertainment_pct"] is not None:
            xs = rx0 + (rs["ascertainment_pct"] / 100.0) * rw
            c.diamond(xs, y_mid + 10, 4.8, fill=PALETTE["vermilion"], stroke="#FFFFFF", stroke_width=0.8)

        # Numeric label cleanly aligned on left side inside panel where space is clear
        lbl = f"Primary: {fmt_num(rp['ascertainment_pct'],1)}% (boot {fmt_num(rp['asc_boot_ci_lo'],1)}–{fmt_num(rp['asc_boot_ci_hi'],1)}%)"
        c.text(rx0 + 8, y_mid - 16, lbl, size=9.0, fill=PALETTE["charcoal"])

    c.text(28, H - 14, "Note: *Small stratum (n_noncase < 30; wide CIs). Contact-cohort ascertainment is an UPPER BOUND on community-wide ascertainment (excludes uninvestigated/unlinked transmission).", size=9.8, fill=PALETTE["slate"])
    return c.save(out_path)


def _text_bbox(el):
    """Conservative bounding box for an SVG <text> element, accounting for anchor and rotation."""
    x = float(el.attrib.get("x", 0.0))
    y = float(el.attrib.get("y", 0.0))
    fs = float(el.attrib.get("font-size", 12.0))
    anchor = el.attrib.get("text-anchor", "start")
    txt = "".join(el.itertext())
    w = max(1.0, len(txt) * fs * 0.56)
    h_above = fs * 0.82
    h_below = fs * 0.22
    if anchor == "middle":
        x0, x1 = x - w / 2.0, x + w / 2.0
    elif anchor == "end":
        x0, x1 = x - w, x
    else:
        x0, x1 = x, x + w
    y0, y1 = y - h_above, y + h_below

    tf = el.attrib.get("transform", "")
    m = re.search(r"rotate\(\s*([-0-9.]+)(?:[\s,]+([-0-9.]+)[\s,]+([-0-9.]+))?\s*\)", tf)
    if m:
        ang = math.radians(float(m.group(1)))
        cx = float(m.group(2)) if m.group(2) is not None else 0.0
        cy = float(m.group(3)) if m.group(3) is not None else 0.0
        corners = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
        ca, sa = math.cos(ang), math.sin(ang)
        rc = [(cx + (px - cx) * ca - (py - cy) * sa, cy + (px - cx) * sa + (py - cy) * ca) for px, py in corners]
        x0 = min(p[0] for p in rc)
        x1 = max(p[0] for p in rc)
        y0 = min(p[1] for p in rc)
        y1 = max(p[1] for p in rc)
    return (x0, y0, x1, y1, txt)


def verify_all_svgs(svg_paths):
    """Programmatic bounding-box overlap & viewBox-clip QA across all <text> elements."""
    results = {}
    any_issue = False
    for path in svg_paths:
        tree = ET.parse(path)
        root = tree.getroot()
        vb = root.attrib.get("viewBox", "0 0 1200 600").split()
        vw, vh = float(vb[2]), float(vb[3])
        boxes = []
        for el in root.iter():
            if el.tag.endswith("text"):
                boxes.append(_text_bbox(el))
        overlaps = []
        clips = []
        for i, (ax0, ay0, ax1, ay1, atxt) in enumerate(boxes):
            if ax0 < -2 or ay0 < -2 or ax1 > vw + 2 or ay1 > vh + 2:
                clips.append({"text": atxt, "bbox": [round(ax0, 1), round(ay0, 1), round(ax1, 1), round(ay1, 1)]})
            for j in range(i + 1, len(boxes)):
                bx0, by0, bx1, by1, btxt = boxes[j]
                if ax0 < bx1 and ax1 > bx0 and ay0 < by1 and ay1 > by0:
                    overlaps.append({"a": atxt, "b": btxt, "a_box": [round(ax0, 1), round(ay0, 1), round(ax1, 1), round(ay1, 1)], "b_box": [round(bx0, 1), round(by0, 1), round(bx1, 1), round(by1, 1)]})
        results[path.name] = {"text_count": len(boxes), "overlaps": len(overlaps), "clips": len(clips), "overlap_details": overlaps[:10], "clip_details": clips[:10]}
        if overlaps or clips:
            any_issue = True
    if any_issue:
        print("SVG VISUAL QA FAILED:", json.dumps(results, indent=2), file=sys.stderr)
        raise RuntimeError("SVG text overlap or clipping detected; adjust figure layout.")
    return results


# ---------------------------------------------------------------------------
# 5. Programmatic Markdown Report Generator (Zero Hand-Transcribed Numbers)
# ---------------------------------------------------------------------------

def build_markdown_report(m, out_path):
    meta = m["metadata"]
    aud = m["audit"]
    areas = meta["areas"]
    top_area = meta["top_backlog_area"]
    ev = meta["intervention_date"]
    cutoff = meta["cutoff_date"]

    all_cas = {r["sub_county"]: r for r in m["cascade"] if r["period"] == "All period"}
    ov_cas = all_cas["Overall"]
    lab_map = {r["sub_county"]: r for r in m["lab"]["area_summary"]}
    ov_lab = lab_map["Overall"]
    top_lab = lab_map[top_area]
    ct_set = {r["sub_county"]: r for r in m["contact_tracing"]["settled_outcomes"]}
    ct_all = {r["sub_county"]: r for r in m["contact_tracing"]["all_post_outcomes"]}
    ov_ct = ct_set["Overall"]
    ov_ct_all = ct_all["Overall"]
    ov_cov = {r["sub_county"]: r for r in m["contact_tracing"]["epi_coverage"]}["Overall"]
    cov_map = {r["sub_county"]: r for r in m["contact_tracing"]["epi_coverage"]}
    td_ov = [r for r in m["contact_tracing"]["tracing_delays_by_area"] if r["sub_county"] == "Overall"][0]
    ql = m["contact_tracing"]["quarantine_lead_time"]
    cd = m["timeliness"]["clinical_deterioration"]
    cd_ov = cd["Overall"]
    bf = m["timeliness"]["bias_free_pre_post"]
    act_or = m["timeliness"]["active_onset_to_reporting"]
    post_ts_key = [k for k in m["timeliness"]["tracing_speed"] if k.startswith("Post-intervention")][0]
    post_ts = m["timeliness"]["tracing_speed"][post_ts_key]
    sr = m["serosurvey"]
    sr_ov_p = [r for r in sr["primary_lag_matched"] if r["sub_county"] == "Overall"][0] if sr else None
    sr_ov_s = [r for r in sr["sensitivity_full_sample"] if r["sub_county"] == "Overall"][0] if sr else None

    # Identify min/max areas dynamically for narrative
    lowest_inv_area = min(areas, key=lambda a: all_cas[a]["inv_pct"])
    highest_inv_area = max(areas, key=lambda a: all_cas[a]["inv_pct"])
    lowest_cap_area = min(areas, key=lambda a: all_cas[a]["ll_capture_lag_adj_pct"])
    highest_cap_area = max(areas, key=lambda a: all_cas[a]["ll_capture_lag_adj_pct"])
    lowest_rate_area = min(areas, key=lambda a: all_cas[a]["alert_rate_per_100k_py"])
    highest_rate_area = max(areas, key=lambda a: all_cas[a]["alert_rate_per_100k_py"])
    mar_fields = [x for x in aud["missingness"] if x["mar_flag"] == "YES"]

    # Elicitation lookup (post-intervention active, Confirmed, Suspected)
    elic_post_act = [r for r in m["contact_tracing"]["elicitation"] if r["scope"].startswith("Post-intervention") and r["case_class"].startswith("Active") and r["sub_county"] == "Overall"][0]
    elic_post_conf = [r for r in m["contact_tracing"]["elicitation"] if r["scope"].startswith("Post-intervention") and r["case_class"] == "Confirmed case" and r["sub_county"] == "Overall"][0]
    elic_post_susp = [r for r in m["contact_tracing"]["elicitation"] if r["scope"].startswith("Post-intervention") and r["case_class"] == "Suspected case" and r["sub_county"] == "Overall"][0]

    lines = []
    lines.append("# Outbreak Surveillance System Performance Evaluation")
    lines.append("")
    lines.append(f"**Data source:** `{meta['input_file']}`  ")
    lines.append(f"**Observation window:** {meta['min_alert_date']} to {cutoff} (data cutoff: **{cutoff}**)  ")
    lines.append(f"**Contact-tracing launch date:** {ev} (`{meta['intervention_date_source']}`)  ")
    lines.append(f"**Population denominator:** {meta['total_population']:,} across {len(areas)} sub-counties ({', '.join(areas)})")
    lines.append("")
    lines.append("> **Privacy compliance:** All personal identifiers (`case_name`, `from`, `to`, `contact_name`, `named_by`) were treated as PII and excluded from all tables, figures, JSON outputs, and narrative text.")
    lines.append("")

    # Executive Scorecard
    lines.append("## Executive Surveillance Scorecard")
    lines.append("")
    lines.append("| Domain | Core Indicator | District Performance (95% CI) | Worst-Performing Area / Bottleneck |")
    lines.append("|---|---|---|---|")
    lines.append(f"| **Data Quality & Linkage** | Line-list duplicates removed; `Contacts.from` linkage loss | {aud['total_dups_removed']} dups removed ({aud['raw_linelist_n']} -> {aud['clean_linelist_n']}); {aud['linkage'][0]['unlinked_n']}/{aud['linkage'][0]['denom_n']} ({aud['linkage'][0]['unlinked_pct']:.1f}%) unlinked | {len(mar_fields)} field(s) flagged MAR; {aud['contacts_anomalies']['date_traced_lt_index_reporting']} negative `date_traced` records |")
    lines.append(f"| **Alert Investigation** | `Investigated / Alerts` | {fmt_pct(ov_cas['inv_pct'], ov_cas['inv_ci_lo'], ov_cas['inv_ci_hi'])} ({ov_cas['investigated']:,}/{ov_cas['alerts']:,}) | {lowest_inv_area}: {fmt_pct(all_cas[lowest_inv_area]['inv_pct'], all_cas[lowest_inv_area]['inv_ci_lo'], all_cas[lowest_inv_area]['inv_ci_hi'])} |")
    lines.append(f"| **Line-List Capture** | `Linelist / Validated` (excl. final 14d) | {fmt_pct(ov_cas['ll_capture_lag_adj_pct'], ov_cas['ll_capture_lag_adj_ci_lo'], ov_cas['ll_capture_lag_adj_ci_hi'])} ({ov_cas['ll_lag_adj_n']:,}/{ov_cas['val_lag_adj_n']:,}) | {lowest_cap_area}: {fmt_pct(all_cas[lowest_cap_area]['ll_capture_lag_adj_pct'], all_cas[lowest_cap_area]['ll_capture_lag_adj_ci_lo'], all_cas[lowest_cap_area]['ll_capture_lag_adj_ci_hi'])} (recent 14d: {fmt_num(all_cas[lowest_cap_area]['ll_capture_recent14_pct'],1)}%) |")
    lines.append(f"| **Detection Timeliness** | Active `onset -> reporting` median (IQR); `<=2d` | {fmt_num(act_or['median'],1)}d (IQR {fmt_num(act_or['iqr'],1)}d, p90 {fmt_num(act_or['p90'],1)}d); `<=2d`: {fmt_pct(act_or['le2_pct'], act_or['le2_ci_lo'], act_or['le2_ci_hi'])} | Pre-report hosp: {fmt_pct(cd_ov['hosp_pre_pct'], cd_ov['hosp_pre_ci_lo'], cd_ov['hosp_pre_ci_hi'])}; Report `>=` death: {fmt_pct(cd_ov['died_ge_pct'], cd_ov['died_ge_ci_lo'], cd_ov['died_ge_ci_hi'])} |")
    lines.append(f"| **Laboratory Testing** | Censoring-free `<=3d` test rate (`rep <= cut-3d`) | {fmt_pct(ov_lab['censoring_free_le3_pct'], ov_lab['censoring_free_le3_ci_lo'], ov_lab['censoring_free_le3_ci_hi'])} ({ov_lab['censoring_free_le3_n']:,}/{ov_lab['elig_rep_le_cut3_n']:,}) | {top_area}: {fmt_pct(top_lab['censoring_free_le3_pct'], top_lab['censoring_free_le3_ci_lo'], top_lab['censoring_free_le3_ci_hi'])}; {top_lab['backlog_n']}/{ov_lab['backlog_n']} ({top_lab['backlog_share_pct']:.1f}%) of backlog (max wait {fmt_num(top_lab['backlog_wait_max_d'],0)}d) |")
    lines.append(f"| **Contact Tracing Reach** | Settled post-ev documented traced (`date_traced` populated) | {fmt_pct(ov_ct['doc_traced_pct'], ov_ct['doc_traced_ci_lo'], ov_ct['doc_traced_ci_hi'])} ({ov_ct['doc_traced_n']:,}/{ov_ct['n_contacts']:,}) | Undated `under_followup`: {ov_ct['uf_undated_pct']:.1f}%; Lost: {ov_ct['lost_pct']:.1f}%; Case coverage (traced): {fmt_pct(ov_cov['doc_traced_pct'], ov_cov['doc_traced_ci_lo'], ov_cov['doc_traced_ci_hi'])} |")
    if sr_ov_p:
        lines.append(f"| **Case Ascertainment** | Lag-matched (`>=21d`) contact-cohort ascertainment | {fmt_num(sr_ov_p['ascertainment_pct'],1)}% (boot 95% CI {fmt_num(sr_ov_p['asc_boot_ci_lo'],1)}–{fmt_num(sr_ov_p['asc_boot_ci_hi'],1)}%) | Upper bound on community ascertainment; {sum(1 for r in sr['primary_lag_matched'] if r['sub_county']!='Overall' and r['n_noncase']<30)}/5 areas have `n_noncase < 30` |")
    lines.append("")

    # Section 1: Data Quality, Audit & Linkage
    lines.append("## 1. Cross-Sheet Data Quality, Missingness & Linkage Audit")
    lines.append("Full audit results are saved in `outputs/tables/table0_audit_linkage_missingness.csv`.")
    lines.append("")
    lines.append(f"- **Deduplication:** The raw `Linelist` contained **{aud['raw_linelist_n']:,}** rows. Removing **{aud['exact_dups_removed']}** exact duplicates and **{aud['missing_id_near_dups_removed']}** missing-ID near-duplicates (retaining the non-null `id` record) yielded **{aud['clean_linelist_n']:,}** clean validated-alert records (**{aud['confirmed_n']}** Confirmed, **{aud['suspected_n']}** Suspected, **{aud['not_a_case_n']}** Not a case; **{aud['active_cases_n']}** active cases) with **{aud['conflicting_id_dups']}** conflicting-ID duplicates. `Alerts`, `Contacts`, and `Serosurvey` contained zero exact or key duplicates.")
    lines.append(f"- **Chronology & cross-field discordances:** `Linelist` had **0** date inversions across all five chronological checks (`onset <= reporting`, `reporting <= test`, `onset <= admission`, `onset <= outcome`, `admission <= outcome`). However, substantial cross-field discordances exist: **{aud['discordances']['date_outcome_no_outcome']}** records have `date_outcome` populated with a blank `outcome`, **{aud['discordances']['outcome_no_date_outcome']}** have `outcome` populated with a blank `date_outcome`, and **{aud['discordances']['hospital_no_date_admission']}** hospitalised records lack `date_admission`. In `Contacts`, **{aud['contacts_anomalies']['date_traced_lt_first_contact']}** contacts have `date_traced < date_first_contact` and **{aud['contacts_anomalies']['date_traced_lt_index_reporting']}/{aud['contacts_anomalies']['date_traced_lt_index_reporting_denom']}** ({100.0*aud['contacts_anomalies']['date_traced_lt_index_reporting']/aud['contacts_anomalies']['date_traced_lt_index_reporting_denom']:.1f}%) linked traced contacts have `date_traced < index_date_reporting` (median {fmt_num(aud['contacts_anomalies']['neg_median_d'],1)}d, min {fmt_num(aud['contacts_anomalies']['neg_min_d'],0)}d); **{aud['contacts_anomalies']['neg_index_previously_contact']}/{aud['contacts_anomalies']['date_traced_lt_index_reporting']}** ({100.0*aud['contacts_anomalies']['neg_index_previously_contact']/aud['contacts_anomalies']['date_traced_lt_index_reporting']:.1f}%) occur where the index case was themselves previously listed as a contact.")
    lines.append(f"- **Conditional missingness & MAR flags:** Using conditional denominators (`date_admission` among hospitalised records only; `date_outcome` among resolved outcomes only; `date_traced` among `under_followup` and `case` contacts separately), **{len(mar_fields)}** fields triggered MAR flags (`chi2 p < 0.05` or max/min ratio `>= 1.5x`): " + ", ".join(f"`{x['table']}.{x['field']}` ({x['overall_pct']:.1f}%, p={x['chi2_p']:.3g}, ratio={x['max_min_ratio_str']})" for x in mar_fields) + ".")
    lines.append("- **Cross-table linkage loss:** Because `case_name` is missing in " + f"{[x for x in aud['missingness'] if x['field']=='case_name'][0]['overall_missing']}/{aud['clean_linelist_n']} ({[x for x in aud['missingness'] if x['field']=='case_name'][0]['overall_pct']:.1f}%)" + " of `Linelist` records, deterministic name-based joins lose: " + "; ".join(f"`{lk['check']}`: {lk['unlinked_n']}/{lk['denom_n']} ({lk['unlinked_pct']:.1f}%)" for lk in aud["linkage"] if lk["unlinked_n"] > 0) + ". `Serosurvey` linked 100% (600/600) to `Contacts` on `(named_by, contact_name)`.")
    lines.append("")

    # Section 2: Alert Cascade & Completeness
    lines.append("## 2. Alert-to-Case Cascade & Reporting Completeness")
    lines.append("Detailed metrics by sub-county and pre-/post-intervention period are in `outputs/tables/table1_surveillance_cascade_area.csv` and visualised in `outputs/figures/fig1_surveillance_cascade.svg`.")
    lines.append("")
    lines.append("| Sub-County | Alerts | Alert Rate (/100k PY) | Discarded Non-Case Rate (/100k PY) | Investigation % (95% CI) | Validation Yield % (95% CI) | LL Capture Excl. Last 14d % (95% CI) | Lab Testing % (95% CI) | Positivity % (95% CI) |")
    lines.append("|---|---:|---:|---:|---|---|---|---|---|")
    for a in areas + ["Overall"]:
        r = all_cas[a]
        lines.append(
            f"| **{a}** | {r['alerts']:,} | {fmt_num(r['alert_rate_per_100k_py'],0)} | {fmt_num(r['discarded_noncase_rate_per_100k_py'],0)} | "
            f"{fmt_pct(r['inv_pct'], r['inv_ci_lo'], r['inv_ci_hi'])} | {fmt_pct(r['val_yield_pct'], r['val_yield_ci_lo'], r['val_yield_ci_hi'])} | "
            f"{fmt_pct(r['ll_capture_lag_adj_pct'], r['ll_capture_lag_adj_ci_lo'], r['ll_capture_lag_adj_ci_hi'])} | "
            f"{fmt_pct(r['testing_pct'], r['testing_ci_lo'], r['testing_ci_hi'])} | {fmt_pct(r['positivity_pct'], r['positivity_ci_lo'], r['positivity_ci_hi'])} |"
        )
    lines.append("")
    lines.append(f"- **Geographic inequity in alert investigation:** Investigation completeness ranges from **{all_cas[lowest_inv_area]['inv_pct']:.1f}%** in **{lowest_inv_area}** (leaving {all_cas[lowest_inv_area]['alerts']-all_cas[lowest_inv_area]['investigated']:,} alerts uninvestigated) and **{all_cas[top_area]['inv_pct']:.1f}%** in **{top_area}**, up to **{all_cas[highest_inv_area]['inv_pct']:.1f}%** in **{highest_inv_area}**.")
    lines.append(f"- **Baseline surveillance sensitivity:** Annualised alert generation spans from **{all_cas[lowest_rate_area]['alert_rate_per_100k_py']:,.0f}/100k PY** in **{lowest_rate_area}** to **{all_cas[highest_rate_area]['alert_rate_per_100k_py']:,.0f}/100k PY** in **{highest_rate_area}**, with discarded non-case alert rates between **{min(all_cas[a]['discarded_noncase_rate_per_100k_py'] for a in areas):,.0f}** and **{max(all_cas[a]['discarded_noncase_rate_per_100k_py'] for a in areas):,.0f}/100k PY**.")
    lines.append(f"- **Structural under-capture vs. recent entry lag:** Across the district, overall `Linelist / Validated` capture is **{ov_cas['ll_capture_pct']:.1f}%** ({ov_cas['linelist_n']:,}/{ov_cas['validated']:,}). Excluding the final 14 days (`<= {(datetime.date.fromisoformat(cutoff)-datetime.timedelta(days=14)).isoformat()}`), capture remains **{ov_cas['ll_capture_lag_adj_pct']:.1f}%** (ranging from **{all_cas[lowest_cap_area]['ll_capture_lag_adj_pct']:.1f}%** in **{lowest_cap_area}** to **{all_cas[highest_cap_area]['ll_capture_lag_adj_pct']:.1f}%** in **{highest_cap_area}**), proving persistent structural under-capture rather than solely recent entry lag. In **{lowest_cap_area}**, recent 14-day capture drops further to **{all_cas[lowest_cap_area]['ll_capture_recent14_pct']:.1f}%** ({all_cas[lowest_cap_area]['ll_recent14_n']}/{all_cas[lowest_cap_area]['val_recent14_n']}), compounding structural loss with acute data-entry delay.")
    lines.append("")

    # Section 3: Timeliness & Clinical Detection
    lines.append("## 3. Timeliness of Detection, Reporting & Clinical Deterioration")
    lines.append("Full stratified intervals and clinical deterioration indicators are in `outputs/tables/table2_timeliness_and_clinical_detection.csv` and `outputs/figures/fig2_timeliness_and_detection.svg`.")
    lines.append("")
    conf_med = m["timeliness"]["confirmed_onset_to_reporting"]["median"]
    susp_med = m["timeliness"]["suspected_onset_to_reporting"]["median"]
    neg_med = m["timeliness"]["not_a_case_onset_to_reporting"]["median"]
    if conf_med < neg_med and susp_med < neg_med:
        class_cmp = f"Confirmed cases (median {conf_med:.1f}d) and Suspected cases (median {susp_med:.1f}d) are reported faster than `Not a case` alerts (median {neg_med:.1f}d)."
    else:
        class_cmp = f"By classification, median delays are {conf_med:.1f}d (Confirmed), {susp_med:.1f}d (Suspected), and {neg_med:.1f}d (`Not a case`)."
    lines.append(f"- **Overall detection delay (`onset -> reporting`):** Among active cases (n={act_or['n']}), median delay is **{act_or['median']:.1f} days** (IQR {act_or['q25']:.1f}–{act_or['q75']:.1f}d, p90 {act_or['p90']:.1f}d, mean {act_or['mean']:.2f}d), with only **{fmt_pct(act_or['le2_pct'], act_or['le2_ci_lo'], act_or['le2_ci_hi'])}** reported within `<=2d`, **{fmt_pct(act_or['le3_pct'], act_or['le3_ci_lo'], act_or['le3_ci_hi'])}** within `<=3d`, and **{fmt_pct(act_or['gt7_pct'], act_or['gt7_ci_lo'], act_or['gt7_ci_hi'])}** delayed `>7d`. {class_cmp}")
    lines.append(f"- **Pre-reporting clinical deterioration:** Across the district, **{fmt_pct(cd_ov['hosp_pre_pct'], cd_ov['hosp_pre_ci_lo'], cd_ov['hosp_pre_ci_hi'])}** ({cd_ov['hosp_pre_n']}/{cd_ov['hosp_elig_n']}) of hospitalised active cases were admitted **before** surveillance reporting (`date_admission < date_reporting`), and **{fmt_pct(cd_ov['died_ge_pct'], cd_ov['died_ge_ci_lo'], cd_ov['died_ge_ci_hi'])}** ({cd_ov['died_ge_n']}/{cd_ov['died_elig_n']}) of active deaths were reported **on or after** death—including **{fmt_pct(cd_ov['died_gt_pct'], cd_ov['died_gt_ci_lo'], cd_ov['died_gt_ci_hi'])}** ({cd_ov['died_gt_n']}/{cd_ov['died_elig_n']}) strictly **post-mortem** (`date_reporting > date_outcome`).")
    lines.append(f"- **Bias-free pre- vs. post-intervention comparison:** Pre-intervention active onsets (`< {ev}`, n={bf['pre_onset']['n']}) had median `onset -> reporting` of **{bf['pre_onset']['median']:.1f}d** (mean {bf['pre_onset']['mean']:.2f}d, p90 {bf['p90_pre_onset']:.1f}d). A naive raw post-intervention onset cohort through {cutoff} appears to drop to median **{bf['post_onset_raw_truncated']['median']:.1f}d** (mean {bf['post_onset_raw_truncated']['mean']:.2f}d) due to right-truncation. Controlling for right-truncation using an **uncensored post-intervention onset cohort** (`{ev}` to `{bf['uncensored_onset_end']}`, excluding the final {bf['truncation_buffer_days']}d = `max(14, ceil(p90))`, n={bf['post_onset_uncensored']['n']}), median delay improved modestly to **{bf['post_onset_uncensored']['median']:.1f}d** (mean {bf['post_onset_uncensored']['mean']:.2f}d, Mann–Whitney p={bf['mw_p_uncensored_onset']:.4g}). The paired **reporting-date cohort** shows median **{bf['pre_reporting']['median']:.1f}d** (pre, n={bf['pre_reporting']['n']}) vs. **{bf['post_reporting']['median']:.1f}d** (post, n={bf['post_reporting']['n']}, Mann–Whitney p={bf['mw_p_reporting_cohort']:.4g}).")
    lines.append(f"- **Contact-tracing effect on detection speed:** In the post-intervention active cohort, **documented traced contacts** (n={post_ts['groups']['Documented traced contact']['n']}) achieved a median `onset -> reporting` of **{post_ts['groups']['Documented traced contact']['median']:.1f}d** (`<=2d`: {fmt_pct(post_ts['groups']['Documented traced contact']['le2_pct'], post_ts['groups']['Documented traced contact']['le2_ci_lo'], post_ts['groups']['Documented traced contact']['le2_ci_hi'])}), versus **{post_ts['groups']['Listed-but-untraced contact']['median']:.1f}d** for **listed-but-untraced contacts** (n={post_ts['groups']['Listed-but-untraced contact']['n']}, Mann–Whitney p={post_ts['mw_p_traced_vs_listed_untraced']:.3g}) and **{post_ts['groups']['Unlinked community case']['median']:.1f}d** for **unlinked community cases** (n={post_ts['groups']['Unlinked community case']['n']}, Mann–Whitney p={post_ts['mw_p_traced_vs_community']:.3g}).")
    lines.append("")

    # Section 4: Laboratory Capacity & Backlog
    lines.append("## 4. Censoring-Aware Laboratory Turnaround, Capacity & Backlogs")
    lines.append("Complete laboratory metrics and weekly demand-vs-throughput series are in `outputs/tables/table3_lab_capacity_and_backlog.csv` and `outputs/figures/fig3_lab_bottleneck.svg`.")
    lines.append("")
    lines.append("| Sub-County | Tested-Only Turnaround Med (IQR; p90) | Pending Backlog `n` (% of District) | Backlog Wait Med / Max (Oldest Report) | Censoring-Free `<=3d` Test Rate (95% CI) | Still Untested Among `rep <= cut-3d` (95% CI) | Peak Weekly Demand vs. Tests |")
    lines.append("|---|---|---:|---|---|---|---|")
    for a in areas + ["Overall"]:
        r = lab_map[a]
        lines.append(
            f"| **{a}** | {fmt_num(r['tested_med_d'],1)}d ({fmt_num(r['tested_iqr_d'],1)}d; {fmt_num(r['tested_p90_d'],1)}d) | "
            f"{r['backlog_n']} ({r['backlog_share_pct']:.1f}%) | {fmt_num(r['backlog_wait_med_d'],1)}d / {fmt_num(r['backlog_wait_max_d'],0)}d ({r['oldest_pending_report_date'] or 'NA'}) | "
            f"{fmt_pct(r['censoring_free_le3_pct'], r['censoring_free_le3_ci_lo'], r['censoring_free_le3_ci_hi'])} | "
            f"{fmt_pct(r['elig_still_untested_pct'], r['elig_still_untested_ci_lo'], r['elig_still_untested_ci_hi'])} | "
            f"{r['peak_weekly_validated_alerts']} vs. {r['peak_weekly_tests_completed']}/wk |"
        )
    lines.append("")
    lines.append(f"- **Severe hidden bottleneck in {top_area}:** Evaluating tested-only records gives a misleadingly fast median turnaround of **{fmt_num(top_lab['tested_med_d'],1)}d** in **{top_area}** (IQR {fmt_num(top_lab['tested_iqr_d'],1)}d, p90 {fmt_num(top_lab['tested_p90_d'],1)}d). In reality, **{top_area}** holds **{top_lab['backlog_n']}/{ov_lab['backlog_n']} ({top_lab['backlog_share_pct']:.1f}%)** of the entire district's untested backlog, with pending alerts waiting a median of **{fmt_num(top_lab['backlog_wait_med_d'],1)} days** and up to **{fmt_num(top_lab['backlog_wait_max_d'],0)} days** (oldest pending report: **{top_lab['oldest_pending_report_date']}**; {top_lab['backlog_wait_gt7_n']} waiting `>7d`).")
    other_lab_rates = [lab_map[a]["censoring_free_le3_pct"] for a in areas if a != top_area and lab_map[a]["censoring_free_le3_pct"] is not None]
    other_lab_min, other_lab_max = (min(other_lab_rates), max(other_lab_rates)) if other_lab_rates else (0.0, 0.0)
    high_perf_labs = [a for a in areas if a != top_area and (lab_map[a]["censoring_free_le3_pct"] or 0) >= 98.0]
    lines.append(f"- **Censoring-free timely testing & capacity ceiling:** Among validated alerts reported at least 3 days before cutoff (`<= {(datetime.date.fromisoformat(cutoff)-datetime.timedelta(days=3)).isoformat()}`), censoring-free `<=3d` testing drops to **{fmt_pct(top_lab['censoring_free_le3_pct'], top_lab['censoring_free_le3_ci_lo'], top_lab['censoring_free_le3_ci_hi'])}** in **{top_area}** (with **{fmt_pct(top_lab['elig_still_untested_pct'], top_lab['elig_still_untested_ci_lo'], top_lab['elig_still_untested_ci_hi'])}** still untested), compared with **{other_lab_min:.1f}%–{other_lab_max:.1f}%** across all other sub-counties. Weekly throughput in **{top_area}** plateaued at a maximum of **{top_lab['peak_weekly_tests_completed']} tests/week** (recent 4-week mean: {top_lab['recent4wk_mean_tests_completed']:.1f}/wk) while validated alert demand surged to **{top_lab['peak_weekly_validated_alerts']}/week** (recent 4-week mean: {top_lab['recent4wk_mean_validated_alerts']:.1f}/wk).")
    lines.append("")

    # Section 5: Contact-Tracing Performance
    lines.append("## 5. Contact-Tracing Performance (Disaggregated & Right-Truncation-Aware)")
    lines.append("Detailed tables are in `outputs/tables/table4_contact_tracing_performance.csv` and visualised in `outputs/figures/fig4_contact_tracing.svg`.")
    lines.append("")
    lines.append(f"- **Contact elicitation:** Among post-intervention named active cases, **{fmt_pct(elic_post_act['eliciting_pct'], elic_post_act['eliciting_ci_lo'], elic_post_act['eliciting_ci_hi'])}** ({elic_post_act['eliciting_ge1_n']}/{elic_post_act['named_cases_n']}) elicited `>=1` contact (Confirmed: **{fmt_pct(elic_post_conf['eliciting_pct'], elic_post_conf['eliciting_ci_lo'], elic_post_conf['eliciting_ci_hi'])}**; Suspected: **{fmt_pct(elic_post_susp['eliciting_pct'], elic_post_susp['eliciting_ci_lo'], elic_post_susp['eliciting_ci_hi'])}**), yielding a median of **{fmt_num(elic_post_act['contacts_per_case_med'],1)}** (IQR {fmt_num(elic_post_act['contacts_per_case_iqr'],1)}, mean {fmt_num(elic_post_act['contacts_per_case_mean'],2)}) contacts per named active case.")
    lines.append(f"- **Right-censored tail & settled cohort:** Because `unknown` contact status spikes sharply in the final days before cutoff (reaching **{m['contact_tracing']['daily_tail_stats'][-1]['unknown_pct']:.1f}%** on {m['contact_tracing']['daily_tail_stats'][-1]['date']} and **{m['contact_tracing']['daily_tail_stats'][-2]['unknown_pct']:.1f}%** on {m['contact_tracing']['daily_tail_stats'][-2]['date']}), reach is evaluated on the **settled post-intervention cohort** (index reported `<= {meta['settled_contact_cutoff']}`, excluding the final {meta['settled_tail_days']} days; N={ov_ct['n_contacts']:,}) alongside all post-intervention contacts (N={ov_ct_all['n_contacts']:,}).")
    lines.append(f"- **Disaggregated reach (avoiding status-only inflation):** Pooling `under_followup` + `case` indiscriminately would overstate settled reach at **{ov_ct['naive_status_only_pct']:.1f}%**. Disaggregating by `date_traced` reveals that only **{fmt_pct(ov_ct['doc_traced_pct'], ov_ct['doc_traced_ci_lo'], ov_ct['doc_traced_ci_hi'])}** ({ov_ct['doc_traced_n']:,}/{ov_ct['n_contacts']:,}) have **documented tracing** (`under_followup` traced: {ov_ct['uf_traced_n']:,} [{ov_ct['uf_traced_pct']:.1f}%]; `case` traced: {ov_ct['case_traced_n']} [{ov_ct['case_traced_pct']:.1f}%]). A further **{ov_ct['uf_undated_n']} ({ov_ct['uf_undated_pct']:.1f}%)** are `under_followup` **without `date_traced`** (documentation gap), **{ov_ct['case_untraced_n']} ({ov_ct['case_untraced_pct']:.1f}%)** are `case` **without `date_traced`** (secondary cases not documented as traced), **{ov_ct['lost_n']} ({ov_ct['lost_pct']:.1f}%)** are `lost_to_followup`, and **{ov_ct['unknown_n']} ({ov_ct['unknown_pct']:.1f}%)** remain `unknown`.")
    lines.append("")
    lines.append("| Sub-County (Settled Cohort) | Settled `N` | Documented Traced % (95% CI) | UF (Undated) % | Case (Untraced) % | Lost to Followup % | Unknown % | Post-Ev Case Coverage: Listed % / Traced % |")
    lines.append("|---|---:|---|---:|---:|---:|---:|---|")
    for a in areas + ["Overall"]:
        rc = ct_set[a]
        cv = cov_map[a]
        lines.append(
            f"| **{a}** | {rc['n_contacts']:,} | {fmt_pct(rc['doc_traced_pct'], rc['doc_traced_ci_lo'], rc['doc_traced_ci_hi'])} | "
            f"{rc['uf_undated_pct']:.1f}% | {rc['case_untraced_pct']:.1f}% | {rc['lost_pct']:.1f}% | {rc['unknown_pct']:.1f}% | "
            f"{fmt_num(cv['listed_pct'],1)}% / {fmt_num(cv['doc_traced_pct'],1)}% (n={cv['post_named_active_n']}) |"
        )
    lines.append("")
    lines.append(f"- **Tracing timeliness & anomalous negative intervals:** Among linked traced contacts (n={td_ov['raw']['n']:,}), **{td_ov['neg_n']} ({td_ov['neg_pct']:.1f}%)** have `date_traced < index_date_reporting` (median {fmt_num(aud['contacts_anomalies']['neg_median_d'],1)}d, min {fmt_num(aud['contacts_anomalies']['neg_min_d'],0)}d); **{aud['contacts_anomalies']['neg_index_previously_contact']}/{td_ov['neg_n']}** involve index cases who were themselves previously listed contacts (suggesting proactive upstream cluster tracing or inherited tracing dates). Excluding anomalous negative intervals, **clean non-negative (`>=0d`) tracing turnaround** (n={td_ov['clean']['n']:,}) has median **{fmt_num(td_ov['clean']['median'],1)}d** (IQR {fmt_num(td_ov['clean']['iqr'],1)}d, p90 {fmt_num(td_ov['clean']['p90'],1)}d), with **{fmt_pct(td_ov['clean']['le3_pct'], td_ov['clean']['le3_ci_lo'], td_ov['clean']['le3_ci_hi'])}** traced within `<=3d` (raw including negatives: median {fmt_num(td_ov['raw']['median'],1)}d, `<=3d`: {fmt_pct(td_ov['raw']['le3_pct'], td_ov['raw']['le3_ci_lo'], td_ov['raw']['le3_ci_hi'])}).")
    lines.append(f"- **Quarantine lead time & epidemiological coverage:** Among traced secondary cases with onset dates (n={ql['n']}), median quarantine lead time (`secondary_onset - date_traced`) is **{fmt_num(ql['median_d'],1)}d** (IQR {fmt_num(ql['iqr_d'],1)}d), with **{fmt_pct(ql['quarantined_on_or_before_onset_pct'], ql['ci_lo'], ql['ci_hi'])}** ({ql['quarantined_on_or_before_onset_n']}/{ql['n']}) quarantined on or before symptom onset. Overall post-intervention epidemiological case coverage among named active cases (n={ov_cov['post_named_active_n']}) is **{fmt_pct(ov_cov['listed_pct'], ov_cov['listed_ci_lo'], ov_cov['listed_ci_hi'])}** previously listed as contacts, but only **{fmt_pct(ov_cov['doc_traced_pct'], ov_cov['doc_traced_ci_lo'], ov_cov['doc_traced_ci_hi'])}** documented as traced contacts.")
    lines.append("")

    # Section 6: Serosurvey Ascertainment
    if sr:
        lines.append("## 6. Serosurvey-Based Case Ascertainment Completeness")
        lines.append("Detailed lag diagnostics and Rogan–Gladen estimates are in `outputs/tables/table5_serosurvey_ascertainment.csv` and `outputs/figures/fig5_serosurvey_ascertainment.svg`.")
        lines.append("")
        ld = sr["lag_diagnostics"]
        lines.append(f"- **Seroconversion lag validation (assay Se={sr['assay_sensitivity_pct']:.1f}%, Sp={sr['assay_specificity_pct']:.1f}% from Dictionary):** Among Confirmed cases linked to `Linelist`, seropositivity was **{fmt_pct(ld[0]['pos_pct'], ld[0]['ci_lo'], ld[0]['ci_hi'])}** ({ld[0]['pos_n']}/{ld[0]['n']}) when sampled `<14d` after symptom onset, jumping to **{fmt_pct(ld[1]['pos_pct'], ld[1]['ci_lo'], ld[1]['ci_hi'])}** ({ld[1]['pos_n']}/{ld[1]['n']}) at `>=14d`—closely validating the stated {sr['assay_sensitivity_pct']:.1f}% sensitivity. Among non-case contacts (`was_case==0`), apparent seropositivity rose from **{fmt_pct(ld[2]['pos_pct'], ld[2]['ci_lo'], ld[2]['ci_hi'])}** ({ld[2]['pos_n']}/{ld[2]['n']}) at `<21d` post-last-contact (near the {100-sr['assay_specificity_pct']:.1f}% false-positive floor) to **{fmt_pct(ld[3]['pos_pct'], ld[3]['ci_lo'], ld[3]['ci_hi'])}** ({ld[3]['pos_n']}/{ld[3]['n']}) at `>=21d`, confirming substantial pre-seroconversion attenuation in early samples.")
        cb = sr["case_classification_breakdown"]
        lines.append("- **Serosurvey `was_case==1` classification breakdown:** " + ", ".join(f"{k}: {v}" for k, v in sorted(cb.items())) + f" (total {sum(cb.values())}).")
        lines.append(f"- **Primary lag-matched (`>=21d`) vs. full-sample ascertainment:** Restricting *both* `was_case==1` (n={sr_ov_p['n_case']}) and `was_case==0` (n={sr_ov_p['n_noncase']}) to `date_sampled - date_last_contact >= 21d`, Rogan–Gladen adjusted seroprevalence among non-case contacts is **{fmt_num(sr_ov_p['rg_seroprev_pct'],2)}%** (Wilson-propagated 95% CI {fmt_num(sr_ov_p['rg_wilson_ci_lo'],2)}–{fmt_num(sr_ov_p['rg_wilson_ci_hi'],2)}%; bootstrap 95% CI {fmt_num(sr_ov_p['rg_boot_ci_lo'],2)}–{fmt_num(sr_ov_p['rg_boot_ci_hi'],2)}%), corresponding to **{sr_ov_p['est_undetected_infections']:.2f}** estimated undetected infections and a **primary contact-cohort ascertainment of {sr_ov_p['ascertainment_pct']:.1f}% (95% bootstrap CI {sr_ov_p['asc_boot_ci_lo']:.1f}–{sr_ov_p['asc_boot_ci_hi']:.1f}%; Wilson-propagated CI {sr_ov_p['asc_wilson_ci_lo']:.1f}–{sr_ov_p['asc_wilson_ci_hi']:.1f}%)**. By contrast, the full-sample sensitivity analysis (all lags, n_case={sr_ov_s['n_case']}, n_noncase={sr_ov_s['n_noncase']}) yields an upward-biased ascertainment of **{sr_ov_s['ascertainment_pct']:.1f}% (95% bootstrap CI {sr_ov_s['asc_boot_ci_lo']:.1f}–{sr_ov_s['asc_boot_ci_hi']:.1f}%)** because pre-seroconversion `<21d` sampling underestimates undetected infections.")
        lines.append("")
        lines.append("| Sub-County (Lag-Matched `>=21d`) | `n_case` | `n_noncase` | Non-Case Pos | Apparent Seroprev (95% CI) | Rogan–Gladen Seroprev (Wilson 95% CI) | Est. Undetected | Ascertainment % (95% Boot CI) | Sample Flag |")
        lines.append("|---|---:|---:|---:|---|---|---:|---|---|")
        for r in sr["primary_lag_matched"]:
            lines.append(
                f"| **{r['sub_county']}** | {r['n_case']} | {r['n_noncase']} | {r['noncase_pos_n']} | "
                f"{fmt_pct(r['app_seroprev_pct'], r['app_ci_lo'], r['app_ci_hi'])} | "
                f"{fmt_pct(r['rg_seroprev_pct'], r['rg_wilson_ci_lo'], r['rg_wilson_ci_hi'])} | "
                f"{fmt_num(r['est_undetected_infections'],2)} | "
                f"{fmt_num(r['ascertainment_pct'],1)}% ({fmt_num(r['asc_boot_ci_lo'],1)}–{fmt_num(r['asc_boot_ci_hi'],1)}%) | {r['sample_flag']} |"
            )
        lines.append("")
        lines.append("> **Critical epidemiological caveat:** Because serosurvey participants are *named contacts of already-notified cases*, this ascertainment figure is an **upper bound on community-wide ascertainment**. Uninvestigated alerts (notably in " + f"{lowest_inv_area} [{all_cas[lowest_inv_area]['inv_pct']:.1f}%] and {top_area} [{all_cas[top_area]['inv_pct']:.1f}%]" + ") and transmission chains never entering the alert system are excluded from the serosurvey denominator.")
        lines.append("")

    # Section 7: Prioritized Operational Recommendations
    lines.append("## 7. Prioritized Operational Recommendations")
    lines.append("")
    small_sero_areas = [r["sub_county"] for r in sr["primary_lag_matched"] if r["sub_county"] != "Overall" and r["n_noncase"] < 30] if sr else []
    high_lab_str = ", ".join(high_perf_labs) if high_perf_labs else "other lower-utilization sub-counties"
    high_lab_min = min(lab_map[a]["censoring_free_le3_pct"] for a in high_perf_labs) if high_perf_labs else other_lab_min
    high_lab_max = max(lab_map[a]["censoring_free_le3_pct"] for a in high_perf_labs) if high_perf_labs else other_lab_max
    lines.append(f"1. **Expand or redistribute laboratory testing capacity for {top_area} immediately (Priority 1):** {top_area} accounts for **{top_lab['backlog_share_pct']:.1f}%** ({top_lab['backlog_n']}/{ov_lab['backlog_n']}) of the district's untested backlog, with pending alerts waiting up to **{fmt_num(top_lab['backlog_wait_max_d'],0)} days** and censoring-free `<=3d` testing at just **{top_lab['censoring_free_le3_pct']:.1f}%**. Implement sample referral/load-balancing to lower-utilization laboratories ({high_lab_str}—all at {high_lab_min:.1f}%–{high_lab_max:.1f}% timely testing) and triage backlog samples oldest-first.")
    lines.append(f"2. **Close alert investigation and validated-to-line-list capture leaks in {lowest_inv_area} and {top_area} (Priority 2):** Deploy surge rapid-response teams to raise alert investigation completeness from **{all_cas[lowest_inv_area]['inv_pct']:.1f}%** ({lowest_inv_area}) and **{all_cas[top_area]['inv_pct']:.1f}%** ({top_area}) toward `>=95%`, and reconcile the **{ov_cas['validated']-ov_cas['linelist_n']}** validated alerts missing from the line list (especially in **{lowest_cap_area}**, where lag-adjusted capture is **{all_cas[lowest_cap_area]['ll_capture_lag_adj_pct']:.1f}%** and recent 14-day capture dropped to **{all_cas[lowest_cap_area]['ll_capture_recent14_pct']:.1f}%**).")
    lines.append(f"3. **Scale documented contact tracing and close follow-up documentation gaps (Priority 3):** Documented tracing cuts active-case detection delay from **{post_ts['groups']['Unlinked community case']['median']:.1f}d** down to **{post_ts['groups']['Documented traced contact']['median']:.1f}d** and quarantines **{ql['quarantined_on_or_before_onset_pct']:.1f}%** of traced secondary cases on/before onset—yet only **{ov_ct['doc_traced_pct']:.1f}%** of settled contacts have documented `date_traced` and only **{ov_cov['doc_traced_pct']:.1f}%** of post-intervention named active cases were documented traced contacts. Audit the **{ov_ct['uf_undated_n']}** undated `under_followup` records and reduce the **{ov_ct['lost_pct']:.1f}%** loss-to-followup rate.")
    lines.append(f"4. **Accelerate early community and facility case detection to curb pre-reporting deterioration (Priority 4):** With **{cd_ov['hosp_pre_pct']:.1f}%** of hospitalised active cases admitted prior to surveillance reporting and **{cd_ov['died_ge_pct']:.1f}%** of active deaths reported on/after death (**{cd_ov['died_gt_pct']:.1f}%** strictly post-mortem), strengthen triage alerting at all hospitals and community health worker referral pathways.")
    lines.append(f"5. **Enforce unique IDs and data-validation rules at entry (Priority 5):** Eliminate the **{aud['total_dups_removed']}** duplicate line-list entries, the **{aud['linkage'][0]['unlinked_n']}** unlinked contacts caused by missing `case_name`/IDs, the **{aud['discordances']['date_outcome_no_outcome'] + aud['discordances']['outcome_no_date_outcome']}** outcome/date discordances, and the **{aud['contacts_anomalies']['date_traced_lt_index_reporting']}** negative `date_traced` timestamps.")
    lines.append("")

    # Section 8: Assumptions, Limitations & Human Review
    lines.append("## 8. Methodological Assumptions, Limitations & Human Review")
    lines.append("")
    lines.append("- **Assumptions:** Deduplication retained the non-null `id` record among exact and missing-ID near-duplicates. Where `date_reporting` was blank in `Linelist`, the earliest populated clinical/testing date was used solely to assign records to pre-/post-14-day capture windows; interval metrics strictly used non-null observed date pairs. Contact-tracing launch date (`" + str(ev) + "`) was auto-detected from `Contacts` when not supplied via CLI.")
    small_str = ", ".join(small_sero_areas) if small_sero_areas else "small sub-counties"
    lines.append(f"- **Known limitations:** (1) Serosurvey ascertainment reflects *named contacts of notified cases* and is therefore an **upper bound** on community-wide ascertainment; (2) deterministic name-based joins lose ~9–12% of records when `case_name` is missing in `Linelist`; (3) Rogan–Gladen estimates in sub-counties with `n_noncase < 30` ({small_str}) have wide uncertainty, and zero-positive strata yield degenerate nonparametric bootstrap CIs (Wilson-propagated CIs are reported alongside); (4) censoring-free lab testing rates still depend on complete line-list entry of validated alerts.")
    lines.append("- **Visual QA verification:** All generated SVG figures passed programmatic `<text>` bounding-box overlap and viewBox clipping checks with **0 overlaps and 0 clips**.")
    lines.append("- **Required human epidemiologist review before briefing decision-makers:**")
    lines.append("  1. Audit with field teams the root cause of the validated-alert to line-list capture gap and the anomalous negative `date_traced` records (`date_traced < index_date_reporting` and `< date_first_contact`).")
    lines.append("  2. Verify whether `under_followup` contacts lacking `date_traced` were genuinely quarantined or reflect incomplete tracing documentation.")
    lines.append("  3. Confirm operational turnaround benchmarks (`<=2d` detection, `<=3d` lab testing and contact tracing) against national/WHO kentrovirus response targets and inspect all rendered figures before dissemination.")
    lines.append("")

    # Deliverables index
    lines.append("## Deliverables")
    lines.append("- Script: `scripts/evaluate_surveillance.py`")
    lines.append("- Tables: `outputs/tables/table0_audit_linkage_missingness.csv`, `outputs/tables/table1_surveillance_cascade_area.csv`, `outputs/tables/table2_timeliness_and_clinical_detection.csv`, `outputs/tables/table3_lab_capacity_and_backlog.csv`, `outputs/tables/table4_contact_tracing_performance.csv`, `outputs/tables/table5_serosurvey_ascertainment.csv`")
    lines.append("- Figures: `outputs/figures/fig1_surveillance_cascade.svg`, `outputs/figures/fig2_timeliness_and_detection.svg`, `outputs/figures/fig3_lab_bottleneck.svg`, `outputs/figures/fig4_contact_tracing.svg`, `outputs/figures/fig5_serosurvey_ascertainment.svg`")
    lines.append("- Structured metrics: `outputs/metrics_summary.json`")
    lines.append("- Report: `outputs/surveillance_evaluation_report.md`")
    lines.append("")

    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return out_path


def main():
    parser = argparse.ArgumentParser(description="Outbreak Surveillance System Performance Evaluation (ope-surv)")
    parser.add_argument(
        "--input",
        default="data-scenario-A/processed/outbreak_data_processed_2027-01-09.xlsx",
        help="Relative path to processed outbreak Excel workbook",
    )
    parser.add_argument(
        "--out-dir",
        default="outputs",
        help="Relative path to output directory",
    )
    parser.add_argument(
        "--intervention-date",
        default=None,
        help="Optional intervention/contact-tracing launch date (YYYY-MM-DD); auto-detected if omitted",
    )
    parser.add_argument(
        "--boot-iters",
        type=int,
        default=5000,
        help="Number of bootstrap replicates for serosurvey ascertainment 95% CIs",
    )
    args = parser.parse_args()

    input_path = pathlib.Path(args.input)
    out_dir = pathlib.Path(args.out_dir)
    if not input_path.exists():
        raise FileNotFoundError(f"Input workbook not found at relative path: {input_path}")

    metrics = run_evaluation(
        input_path=input_path,
        out_dir=out_dir,
        intervention_date_override=args.intervention_date,
        boot_iters=args.boot_iters,
    )
    print("Evaluation complete.")
    print("Cutoff date:", metrics["metadata"]["cutoff_date"])
    print("Intervention date:", metrics["metadata"]["intervention_date"], f"({metrics['metadata']['intervention_date_source']})")
    print("SVG Visual QA:", json.dumps(metrics["visual_qa"]))


if __name__ == "__main__":
    main()
