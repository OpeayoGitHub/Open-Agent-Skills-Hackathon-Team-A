# Outbreak Surveillance System Performance Evaluation

**Data source:** `data-scenario-A/processed/outbreak_data_processed_2027-01-09.xlsx`  
**Observation window:** 2026-06-27 to 2027-01-08 (data cutoff: **2027-01-08**)  
**Contact-tracing launch date:** 2026-12-02 (`auto_detected_from_contacts`)  
**Population denominator:** 350,000 across 5 sub-counties (Bartebar, Lova, Selteli, Surte, Tesasa)

> **Privacy compliance:** All personal identifiers (`case_name`, `from`, `to`, `contact_name`, `named_by`) were treated as PII and excluded from all tables, figures, JSON outputs, and narrative text.

## Executive Surveillance Scorecard

| Domain | Core Indicator | District Performance (95% CI) | Worst-Performing Area / Bottleneck |
|---|---|---|---|
| **Data Quality & Linkage** | Line-list duplicates removed; `Contacts.from` linkage loss | 84 dups removed (1801 -> 1717); 328/3561 (9.2%) unlinked | 6 field(s) flagged MAR; 198 negative `date_traced` records |
| **Alert Investigation** | `Investigated / Alerts` | 82.6% (81.7–83.4%) (5,967/7,226) | Selteli: 70.6% (67.9–73.1%) |
| **Line-List Capture** | `Linelist / Validated` (excl. final 14d) | 87.8% (86.1–89.4%) (1,387/1,579) | Selteli: 80.2% (73.8–85.4%) (recent 14d: 61.3%) |
| **Detection Timeliness** | Active `onset -> reporting` median (IQR); `<=2d` | 5.0d (IQR 7.0d, p90 16.0d); `<=2d`: 31.9% (28.5–35.6%) | Pre-report hosp: 54.1% (49.2–58.9%); Report `>=` death: 36.4% (31.2–41.9%) |
| **Laboratory Testing** | Censoring-free `<=3d` test rate (`rep <= cut-3d`) | 89.0% (87.3–90.4%) (1,338/1,504) | Surte: 67.0% (62.5–71.1%); 99/125 (79.2%) of backlog (max wait 43d) |
| **Contact Tracing Reach** | Settled post-ev documented traced (`date_traced` populated) | 56.9% (55.0–58.8%) (1,513/2,660) | Undated `under_followup`: 6.9%; Lost: 27.1%; Case coverage (traced): 27.8% (24.0–32.0%) |
| **Case Ascertainment** | Lag-matched (`>=21d`) contact-cohort ascertainment | 86.8% (boot 95% CI 75.3–98.5%) | Upper bound on community ascertainment; 3/5 areas have `n_noncase < 30` |

## 1. Cross-Sheet Data Quality, Missingness & Linkage Audit
Full audit results are saved in `outputs/tables/table0_audit_linkage_missingness.csv`.

- **Deduplication:** The raw `Linelist` contained **1,801** rows. Removing **41** exact duplicates and **43** missing-ID near-duplicates (retaining the non-null `id` record) yielded **1,717** clean validated-alert records (**674** Confirmed, **125** Suspected, **918** Not a case; **799** active cases) with **0** conflicting-ID duplicates. `Alerts`, `Contacts`, and `Serosurvey` contained zero exact or key duplicates.
- **Chronology & cross-field discordances:** `Linelist` had **0** date inversions across all five chronological checks (`onset <= reporting`, `reporting <= test`, `onset <= admission`, `onset <= outcome`, `admission <= outcome`). However, substantial cross-field discordances exist: **131** records have `date_outcome` populated with a blank `outcome`, **153** have `outcome` populated with a blank `date_outcome`, and **60** hospitalised records lack `date_admission`. In `Contacts`, **109** contacts have `date_traced < date_first_contact` and **198/1457** (13.6%) linked traced contacts have `date_traced < index_date_reporting` (median -6.0d, min -32d); **144/198** (72.7%) occur where the index case was themselves previously listed as a contact.
- **Conditional missingness & MAR flags:** Using conditional denominators (`date_admission` among hospitalised records only; `date_outcome` among resolved outcomes only; `date_traced` among `under_followup` and `case` contacts separately), **6** fields triggered MAR flags (`chi2 p < 0.05` or max/min ratio `>= 1.5x`): `Linelist.date_onset` (9.6%, p=0.565, ratio=1.55x), `Linelist.date_test` (7.3%, p=4.01e-31, ratio=15.19x), `Linelist.date_admission` (9.1%, p=0.44, ratio=1.76x), `Linelist.date_outcome` (11.4%, p=0.352, ratio=1.65x), `Contacts.date_traced (under_followup)` (14.1%, p=4.36e-12, ratio=4.49x), `Contacts.date_traced (status==case)` (63.0%, p=0.0109, ratio=1.47x).
- **Cross-table linkage loss:** Because `case_name` is missing in 176/1717 (10.3%) of `Linelist` records, deterministic name-based joins lose: `Contacts.from -> Linelist.case_name`: 328/3561 (9.2%); `Contacts.to (was_case==1) -> Linelist.case_name`: 43/427 (10.1%); `Serosurvey.named_by -> Linelist.case_name`: 54/600 (9.0%); `Serosurvey.contact_name (was_case==1) -> Linelist.case_name`: 12/102 (11.8%). `Serosurvey` linked 100% (600/600) to `Contacts` on `(named_by, contact_name)`.

## 2. Alert-to-Case Cascade & Reporting Completeness
Detailed metrics by sub-county and pre-/post-intervention period are in `outputs/tables/table1_surveillance_cascade_area.csv` and visualised in `outputs/figures/fig1_surveillance_cascade.svg`.

| Sub-County | Alerts | Alert Rate (/100k PY) | Discarded Non-Case Rate (/100k PY) | Investigation % (95% CI) | Validation Yield % (95% CI) | LL Capture Excl. Last 14d % (95% CI) | Lab Testing % (95% CI) | Positivity % (95% CI) |
|---|---:|---:|---:|---|---|---|---|---|
| **Bartebar** | 1,219 | 3336 | 2285 | 79.2% (76.8–81.3%) | 29.2% (26.4–32.2%) | 83.7% (78.3–88.0%) | 95.8% (92.4–97.7%) | 32.7% (27.0–39.1%) |
| **Lova** | 1,515 | 3212 | 2402 | 84.8% (82.9–86.5%) | 30.0% (27.6–32.6%) | 88.2% (84.3–91.3%) | 98.6% (96.7–99.4%) | 31.6% (26.9–36.7%) |
| **Selteli** | 1,196 | 6368 | 3716 | 70.6% (67.9–73.1%) | 30.5% (27.4–33.6%) | 80.2% (73.8–85.4%) | 96.9% (93.4–98.6%) | 40.3% (33.5–47.5%) |
| **Surte** | 1,597 | 5277 | 2329 | 73.5% (71.3–75.6%) | 50.9% (48.1–53.8%) | 87.3% (84.0–90.0%) | 81.4% (77.9–84.5%) | 70.3% (65.8–74.4%) |
| **Tesasa** | 1,699 | 3086 | 2813 | 100.0% (99.8–100.0%) | 26.0% (24.0–28.2%) | 94.3% (91.5–96.3%) | 98.8% (97.2–99.5%) | 27.7% (23.6–32.3%) |
| **Overall** | 7,226 | 3847 | 2620 | 82.6% (81.7–83.4%) | 32.9% (31.8–34.1%) | 87.8% (86.1–89.4%) | 92.7% (91.4–93.9%) | 42.3% (39.9–44.8%) |

- **Geographic inequity in alert investigation:** Investigation completeness ranges from **70.6%** in **Selteli** (leaving 352 alerts uninvestigated) and **73.5%** in **Surte**, up to **100.0%** in **Tesasa**.
- **Baseline surveillance sensitivity:** Annualised alert generation spans from **3,086/100k PY** in **Tesasa** to **6,368/100k PY** in **Selteli**, with discarded non-case alert rates between **2,285** and **3,716/100k PY**.
- **Structural under-capture vs. recent entry lag:** Across the district, overall `Linelist / Validated` capture is **87.4%** (1,717/1,965). Excluding the final 14 days (`<= 2026-12-25`), capture remains **87.8%** (ranging from **80.2%** in **Selteli** to **94.3%** in **Tesasa**), proving persistent structural under-capture rather than solely recent entry lag. In **Selteli**, recent 14-day capture drops further to **61.3%** (46/75), compounding structural loss with acute data-entry delay.

## 3. Timeliness of Detection, Reporting & Clinical Deterioration
Full stratified intervals and clinical deterioration indicators are in `outputs/tables/table2_timeliness_and_clinical_detection.csv` and `outputs/figures/fig2_timeliness_and_detection.svg`.

- **Overall detection delay (`onset -> reporting`):** Among active cases (n=658), median delay is **5.0 days** (IQR 2.0–9.0d, p90 16.0d, mean 6.55d), with only **31.9% (28.5–35.6%)** reported within `<=2d`, **40.4% (36.7–44.2%)** within `<=3d`, and **32.4% (28.9–36.0%)** delayed `>7d`. Confirmed cases (median 4.0d) and Suspected cases (median 5.0d) are reported faster than `Not a case` alerts (median 7.0d).
- **Pre-reporting clinical deterioration:** Across the district, **54.1% (49.2–58.9%)** (219/405) of hospitalised active cases were admitted **before** surveillance reporting (`date_admission < date_reporting`), and **36.4% (31.2–41.9%)** (112/308) of active deaths were reported **on or after** death—including **32.1% (27.2–37.6%)** (99/308) strictly **post-mortem** (`date_reporting > date_outcome`).
- **Bias-free pre- vs. post-intervention comparison:** Pre-intervention active onsets (`< 2026-12-02`, n=249) had median `onset -> reporting` of **6.0d** (mean 8.66d, p90 20.0d). A naive raw post-intervention onset cohort through 2027-01-08 appears to drop to median **4.0d** (mean 5.27d) due to right-truncation. Controlling for right-truncation using an **uncensored post-intervention onset cohort** (`2026-12-02` to `2026-12-19`, excluding the final 20d = `max(14, ceil(p90))`, n=195), median delay improved modestly to **5.0d** (mean 7.21d, Mann–Whitney p=0.009269). The paired **reporting-date cohort** shows median **5.0d** (pre, n=185) vs. **4.0d** (post, n=473, Mann–Whitney p=0.02874).
- **Contact-tracing effect on detection speed:** In the post-intervention active cohort, **documented traced contacts** (n=120) achieved a median `onset -> reporting` of **0.0d** (`<=2d`: 65.8% (57.0–73.7%)), versus **5.0d** for **listed-but-untraced contacts** (n=151, Mann–Whitney p=5.33e-11) and **6.0d** for **unlinked community cases** (n=158, Mann–Whitney p=2.98e-10).

## 4. Censoring-Aware Laboratory Turnaround, Capacity & Backlogs
Complete laboratory metrics and weekly demand-vs-throughput series are in `outputs/tables/table3_lab_capacity_and_backlog.csv` and `outputs/figures/fig3_lab_bottleneck.svg`.

| Sub-County | Tested-Only Turnaround Med (IQR; p90) | Pending Backlog `n` (% of District) | Backlog Wait Med / Max (Oldest Report) | Censoring-Free `<=3d` Test Rate (95% CI) | Still Untested Among `rep <= cut-3d` (95% CI) | Peak Weekly Demand vs. Tests |
|---|---|---:|---|---|---|---|
| **Bartebar** | 1.0d (2.0d; 2.0d) | 10 (8.0%) | 1.5d / 4d (2027-01-04) | 95.2% (91.5–97.4%) | 1.4% (0.5–4.1%) | 31 vs. 29/wk |
| **Lova** | 1.0d (2.0d; 2.0d) | 5 (4.0%) | 0.5d / 1d (2027-01-07) | 100.0% (98.8–100.0%) | 0.0% (0.0–1.2%) | 33 vs. 38/wk |
| **Selteli** | 1.0d (2.0d; 2.0d) | 6 (4.8%) | 1.0d / 1d (2027-01-07) | 100.0% (97.7–100.0%) | 0.0% (0.0–2.3%) | 35 vs. 19/wk |
| **Surte** | 2.0d (2.0d; 6.0d) | 99 (79.2%) | 7.0d / 43d (2026-11-26) | 67.0% (62.5–71.1%) | 15.2% (12.2–18.8%) | 65 vs. 35/wk |
| **Tesasa** | 1.0d (2.0d; 2.0d) | 5 (4.0%) | 1.0d / 2d (2027-01-06) | 98.9% (97.2–99.6%) | 0.0% (0.0–1.0%) | 33 vs. 31/wk |
| **Overall** | 1.0d (2.0d; 3.0d) | 125 (100.0%) | 5.0d / 43d (2026-11-26) | 89.0% (87.3–90.4%) | 4.9% (3.9–6.1%) | 190 vs. 138/wk |

- **Severe hidden bottleneck in Surte:** Evaluating tested-only records gives a misleadingly fast median turnaround of **2.0d** in **Surte** (IQR 2.0d, p90 6.0d). In reality, **Surte** holds **99/125 (79.2%)** of the entire district's untested backlog, with pending alerts waiting a median of **7.0 days** and up to **43 days** (oldest pending report: **2026-11-26**; 43 waiting `>7d`).
- **Censoring-free timely testing & capacity ceiling:** Among validated alerts reported at least 3 days before cutoff (`<= 2027-01-05`), censoring-free `<=3d` testing drops to **67.0% (62.5–71.1%)** in **Surte** (with **15.2% (12.2–18.8%)** still untested), compared with **95.2%–100.0%** across all other sub-counties. Weekly throughput in **Surte** plateaued at a maximum of **35 tests/week** (recent 4-week mean: 28.5/wk) while validated alert demand surged to **65/week** (recent 4-week mean: 51.8/wk).

## 5. Contact-Tracing Performance (Disaggregated & Right-Truncation-Aware)
Detailed tables are in `outputs/tables/table4_contact_tracing_performance.csv` and visualised in `outputs/figures/fig4_contact_tracing.svg`.

- **Contact elicitation:** Among post-intervention named active cases, **95.1% (92.8–96.7%)** (451/474) elicited `>=1` contact (Confirmed: **98.7% (96.9–99.4%)**; Suspected: **82.2% (73.6–88.4%)**), yielding a median of **5.0** (IQR 4.0, mean 5.59) contacts per named active case.
- **Right-censored tail & settled cohort:** Because `unknown` contact status spikes sharply in the final days before cutoff (reaching **51.9%** on 2027-01-08 and **38.5%** on 2027-01-07), reach is evaluated on the **settled post-intervention cohort** (index reported `<= 2027-01-03`, excluding the final 5 days; N=2,660) alongside all post-intervention contacts (N=3,161).
- **Disaggregated reach (avoiding status-only inflation):** Pooling `under_followup` + `case` indiscriminately would overstate settled reach at **70.9%**. Disaggregating by `date_traced` reveals that only **56.9% (55.0–58.8%)** (1,513/2,660) have **documented tracing** (`under_followup` traced: 1,359 [51.1%]; `case` traced: 154 [5.8%]). A further **183 (6.9%)** are `under_followup` **without `date_traced`** (documentation gap), **191 (7.2%)** are `case` **without `date_traced`** (secondary cases not documented as traced), **720 (27.1%)** are `lost_to_followup`, and **53 (2.0%)** remain `unknown`.

| Sub-County (Settled Cohort) | Settled `N` | Documented Traced % (95% CI) | UF (Undated) % | Case (Untraced) % | Lost to Followup % | Unknown % | Post-Ev Case Coverage: Listed % / Traced % |
|---|---:|---|---:|---:|---:|---:|---|
| **Bartebar** | 414 | 59.4% (54.6–64.0%) | 3.9% | 7.5% | 27.3% | 1.9% | 76.7% / 39.7% (n=73) |
| **Lova** | 473 | 59.0% (54.5–63.3%) | 4.9% | 6.8% | 28.5% | 0.8% | 63.6% / 30.7% (n=88) |
| **Selteli** | 281 | 49.8% (44.0–55.6%) | 10.0% | 8.9% | 28.1% | 3.2% | 50.0% / 19.0% (n=58) |
| **Surte** | 1,192 | 56.3% (53.5–59.1%) | 9.0% | 7.0% | 25.3% | 2.3% | 60.2% / 22.9% (n=201) |
| **Tesasa** | 300 | 59.0% (53.4–64.4%) | 3.0% | 6.3% | 30.3% | 1.3% | 72.2% / 35.2% (n=54) |
| **Overall** | 2,660 | 56.9% (55.0–58.8%) | 6.9% | 7.2% | 27.1% | 2.0% | 63.5% / 27.8% (n=474) |

- **Tracing timeliness & anomalous negative intervals:** Among linked traced contacts (n=1,457), **198 (13.6%)** have `date_traced < index_date_reporting` (median -6.0d, min -32d); **144/198** involve index cases who were themselves previously listed contacts (suggesting proactive upstream cluster tracing or inherited tracing dates). Excluding anomalous negative intervals, **clean non-negative (`>=0d`) tracing turnaround** (n=1,259) has median **2.0d** (IQR 1.0d, p90 3.0d), with **90.4% (88.6–91.9%)** traced within `<=3d` (raw including negatives: median 1.0d, `<=3d`: 91.7% (90.2–93.0%)).
- **Quarantine lead time & epidemiological coverage:** Among traced secondary cases with onset dates (n=132), median quarantine lead time (`secondary_onset - date_traced`) is **2.0d** (IQR 7.0d), with **74.2% (66.2–80.9%)** (98/132) quarantined on or before symptom onset. Overall post-intervention epidemiological case coverage among named active cases (n=474) is **63.5% (59.1–67.7%)** previously listed as contacts, but only **27.8% (24.0–32.0%)** documented as traced contacts.

## 6. Serosurvey-Based Case Ascertainment Completeness
Detailed lag diagnostics and Rogan–Gladen estimates are in `outputs/tables/table5_serosurvey_ascertainment.csv` and `outputs/figures/fig5_serosurvey_ascertainment.svg`.

- **Seroconversion lag validation (assay Se=92.7%, Sp=98.5% from Dictionary):** Among Confirmed cases linked to `Linelist`, seropositivity was **2.1% (0.4–10.9%)** (1/48) when sampled `<14d` after symptom onset, jumping to **92.0% (75.0–97.8%)** (23/25) at `>=14d`—closely validating the stated 92.7% sensitivity. Among non-case contacts (`was_case==0`), apparent seropositivity rose from **1.8% (0.8–4.2%)** (5/274) at `<21d` post-last-contact (near the 1.5% false-positive floor) to **4.5% (2.4–8.0%)** (10/224) at `>=21d`, confirming substantial pre-seroconversion attenuation in early samples.
- **Serosurvey `was_case==1` classification breakdown:** Confirmed case: 80, Not linked to Linelist: 12, Suspected case: 10 (total 102).
- **Primary lag-matched (`>=21d`) vs. full-sample ascertainment:** Restricting *both* `was_case==1` (n=48) and `was_case==0` (n=224) to `date_sampled - date_last_contact >= 21d`, Rogan–Gladen adjusted seroprevalence among non-case contacts is **3.25%** (Wilson-propagated 95% CI 1.03–7.15%; bootstrap 95% CI 0.38–6.51%), corresponding to **7.28** estimated undetected infections and a **primary contact-cohort ascertainment of 86.8% (95% bootstrap CI 75.3–98.5%; Wilson-propagated CI 75.0–95.4%)**. By contrast, the full-sample sensitivity analysis (all lags, n_case=102, n_noncase=498) yields an upward-biased ascertainment of **92.5% (95% bootstrap CI 85.2–99.4%)** because pre-seroconversion `<21d` sampling underestimates undetected infections.

| Sub-County (Lag-Matched `>=21d`) | `n_case` | `n_noncase` | Non-Case Pos | Apparent Seroprev (95% CI) | Rogan–Gladen Seroprev (Wilson 95% CI) | Est. Undetected | Ascertainment % (95% Boot CI) | Sample Flag |
|---|---:|---:|---:|---|---|---:|---|---|
| **Bartebar** | 7 | 23 | 1 | 4.3% (0.8–21.0%) | 3.1% (0.0–21.4%) | 0.72 | 90.7% (60.1–100.0%) | SMALL_SAMPLE (n_noncase<30) |
| **Lova** | 7 | 37 | 1 | 2.7% (0.5–13.8%) | 1.3% (0.0–13.5%) | 0.49 | 93.5% (60.3–100.0%) | OK |
| **Selteli** | 5 | 19 | 3 | 15.8% (5.5–37.6%) | 15.7% (4.4–39.5%) | 2.98 | 62.7% (24.3–100.0%) | SMALL_SAMPLE (n_noncase<30) |
| **Surte** | 22 | 120 | 5 | 4.2% (1.8–9.4%) | 2.9% (0.3–8.6%) | 3.51 | 86.2% (68.5–100.0%) | OK |
| **Tesasa** | 7 | 25 | 0 | 0.0% (0.0–13.3%) | 0.0% (0.0–13.0%) | 0.00 | 100.0% (100.0–100.0%) | SMALL_SAMPLE (n_noncase<30); ZERO_POS_BOOT_DEGENERATE |
| **Overall** | 48 | 224 | 10 | 4.5% (2.4–8.0%) | 3.3% (1.0–7.2%) | 7.28 | 86.8% (75.3–98.5%) | OK |

> **Critical epidemiological caveat:** Because serosurvey participants are *named contacts of already-notified cases*, this ascertainment figure is an **upper bound on community-wide ascertainment**. Uninvestigated alerts (notably in Selteli [70.6%] and Surte [73.5%]) and transmission chains never entering the alert system are excluded from the serosurvey denominator.

## 7. Prioritized Operational Recommendations

1. **Expand or redistribute laboratory testing capacity for Surte immediately (Priority 1):** Surte accounts for **79.2%** (99/125) of the district's untested backlog, with pending alerts waiting up to **43 days** and censoring-free `<=3d` testing at just **67.0%**. Implement sample referral/load-balancing to lower-utilization laboratories (Lova, Selteli, Tesasa—all at 98.9%–100.0% timely testing) and triage backlog samples oldest-first.
2. **Close alert investigation and validated-to-line-list capture leaks in Selteli and Surte (Priority 2):** Deploy surge rapid-response teams to raise alert investigation completeness from **70.6%** (Selteli) and **73.5%** (Surte) toward `>=95%`, and reconcile the **248** validated alerts missing from the line list (especially in **Selteli**, where lag-adjusted capture is **80.2%** and recent 14-day capture dropped to **61.3%**).
3. **Scale documented contact tracing and close follow-up documentation gaps (Priority 3):** Documented tracing cuts active-case detection delay from **6.0d** down to **0.0d** and quarantines **74.2%** of traced secondary cases on/before onset—yet only **56.9%** of settled contacts have documented `date_traced` and only **27.8%** of post-intervention named active cases were documented traced contacts. Audit the **183** undated `under_followup` records and reduce the **27.1%** loss-to-followup rate.
4. **Accelerate early community and facility case detection to curb pre-reporting deterioration (Priority 4):** With **54.1%** of hospitalised active cases admitted prior to surveillance reporting and **36.4%** of active deaths reported on/after death (**32.1%** strictly post-mortem), strengthen triage alerting at all hospitals and community health worker referral pathways.
5. **Enforce unique IDs and data-validation rules at entry (Priority 5):** Eliminate the **84** duplicate line-list entries, the **328** unlinked contacts caused by missing `case_name`/IDs, the **284** outcome/date discordances, and the **198** negative `date_traced` timestamps.

## 8. Methodological Assumptions, Limitations & Human Review

- **Assumptions:** Deduplication retained the non-null `id` record among exact and missing-ID near-duplicates. Where `date_reporting` was blank in `Linelist`, the earliest populated clinical/testing date was used solely to assign records to pre-/post-14-day capture windows; interval metrics strictly used non-null observed date pairs. Contact-tracing launch date (`2026-12-02`) was auto-detected from `Contacts` when not supplied via CLI.
- **Known limitations:** (1) Serosurvey ascertainment reflects *named contacts of notified cases* and is therefore an **upper bound** on community-wide ascertainment; (2) deterministic name-based joins lose ~9–12% of records when `case_name` is missing in `Linelist`; (3) Rogan–Gladen estimates in sub-counties with `n_noncase < 30` (Bartebar, Selteli, Tesasa) have wide uncertainty, and zero-positive strata yield degenerate nonparametric bootstrap CIs (Wilson-propagated CIs are reported alongside); (4) censoring-free lab testing rates still depend on complete line-list entry of validated alerts.
- **Visual QA verification:** All generated SVG figures passed programmatic `<text>` bounding-box overlap and viewBox clipping checks with **0 overlaps and 0 clips**.
- **Required human epidemiologist review before briefing decision-makers:**
  1. Audit with field teams the root cause of the validated-alert to line-list capture gap and the anomalous negative `date_traced` records (`date_traced < index_date_reporting` and `< date_first_contact`).
  2. Verify whether `under_followup` contacts lacking `date_traced` were genuinely quarantined or reflect incomplete tracing documentation.
  3. Confirm operational turnaround benchmarks (`<=2d` detection, `<=3d` lab testing and contact tracing) against national/WHO kentrovirus response targets and inspect all rendered figures before dissemination.

## Deliverables
- Script: `scripts/evaluate_surveillance.py`
- Tables: `outputs/tables/table0_audit_linkage_missingness.csv`, `outputs/tables/table1_surveillance_cascade_area.csv`, `outputs/tables/table2_timeliness_and_clinical_detection.csv`, `outputs/tables/table3_lab_capacity_and_backlog.csv`, `outputs/tables/table4_contact_tracing_performance.csv`, `outputs/tables/table5_serosurvey_ascertainment.csv`
- Figures: `outputs/figures/fig1_surveillance_cascade.svg`, `outputs/figures/fig2_timeliness_and_detection.svg`, `outputs/figures/fig3_lab_bottleneck.svg`, `outputs/figures/fig4_contact_tracing.svg`, `outputs/figures/fig5_serosurvey_ascertainment.svg`
- Structured metrics: `outputs/metrics_summary.json`
- Report: `outputs/surveillance_evaluation_report.md`
