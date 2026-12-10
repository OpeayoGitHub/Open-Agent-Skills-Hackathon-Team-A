# Surveillance System Performance Evaluation: Kentrovirus Outbreak, Ante District

**Data extract:** Morning of 9 January 2027 (complete through 8 January 2027)  
**Source dataset:** `data-scenario-A/processed/outbreak_data_processed_2027-01-09.xlsx` and `data-scenario-A/processed/areas.geojson`  
**Analysis script:** `scripts/evaluate_surveillance.py` (zero-dependency Python standard library)

---

## Executive Summary

Across 196 days of surveillance (27 June 2026 – 8 January 2027; population 350,000 across 5 sub-counties), Ante District's surveillance system detected **7,226 alerts**, investigated **5,967 (82.6%)**, validated **1,965**, and captured **1,717 unique validated alerts** in the line list (**674 confirmed**, **125 suspected/untested**, **918 ruled out**).

Overall system performance is **mixed and sharply uneven across sub-counties**, characterized by **four major operational bottlenecks**:

1. **Upstream alert attrition and line-list capture loss (most acute in Selteli and Bartebar):** District-wide, **17.4% of alerts (1,259/7,226)** were never investigated — peaking at **29.4% uninvestigated in Selteli** and **26.5% in Surte**, compared with **0.0% in Tesasa (100% investigated)**. Furthermore, **248 validated alerts (12.6%)** recorded in the aggregate `Alerts` tally do not appear in the deduplicated line list (**25.3% missing in Selteli**, **16.3% in Bartebar**). Serosurvey linkage confirms that **Selteli has the lowest estimated case ascertainment among named contacts (62.0% at >=21-day sampling lag; 11.6% apparent seropositivity among non-case contacts)** versus **~100% in Tesasa**.
2. **Severe late case detection before clinical deterioration:** Among confirmed and suspected cases, median onset-to-reporting delay is **5.0 days** (IQR 2.0–9.0; mean 6.55 days), with only **31.9% reported within <=2 days** and **32.4% delayed >7 days**. As a consequence, **54.1% (219/405)** of hospitalized cases were admitted **before** being reported to surveillance, and **36.4% (112/308)** of deaths were reported **on or after the day of death** (**32.1%** strictly post-mortem; peaking at **62.5%** in Bartebar and **41.7%** in Surte).
3. **Acute laboratory capacity overload in Surte:** While Bartebar, Lova, Selteli, and Tesasa maintained **95.8%–98.8% testing completeness** and **1.0–2.0 day** median turnaround (with all untested cases reported only Jan 4–8), **Surte collapsed to 81.4% testing completeness**. Surte holds **99 of the district's 125 untested suspected cases (79.2%)**, stretching back to **26 November 2026** (waiting up to **43 days**, median **7.0 days**). Post-Dec 2, Surte's test turnaround tripled to median **3.0 days** (mean **4.15 days**, p90 **9.0 days**) and test positivity reached **70.3%**, reflecting a flat laboratory throughput ceiling (~26–35 tests/week) overrun by 33–62 validated alerts/week.
4. **Uniform ~26% contact tracing attrition despite strong speed and clear epidemiological payoff:** After contact tracing began on 2 December 2026, **95.1%** of named cases elicited contacts (median 5.0 contacts/case) and clean tracing turnaround was fast (**median 2.0 days**, 90.4% within <=3 days). Traced contacts who developed illness were reached **on or before symptom onset 74.2% of the time (98/132)** and achieved a **0.0-day median onset-to-reporting delay** compared with **6.0 days** for unlinked cases. However, across the settled post-Dec 2 cohort (index cases reported Dec 2 – Jan 3), **26.4% (586/2,217)** of named contacts were **lost to follow-up** uniformly across all five sub-counties (25.6%–27.6%), limiting active-trace coverage to **27.8%** of post-Dec 2 cases (**63.5%** from any listed contact).

---

## Sub-County Surveillance Performance Scorecard

| Sub-County | Pop. | Alert Inv. (%) | LL Capture of Validated (%) | Lab Tested (%) | Suspected Backlog (max wait) | O2R Delay Med (IQR), d | Post-Dec 2 R2T Med (Mean), d | Reported >= Death (%) | Settled Contact Reach (%) | Post-Dec 2 Cases from Known Contacts (%) | Est. Contact Ascertainment (lag >=21d) | Overall Status |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---|
| **Tesasa** | 102,600 | **100.0%** | **92.5%** | **98.8%** | 5 (2d) | **4.0** (1.5–6.0) | **1.0** (1.17) | **18.0%** | 71.1% | 72.2% | **100.0%** | Strongest (referral bed strain) |
| **Lova** | 87,900 | 84.8% | 89.9% | 98.6% | 5 (1d) | **4.0** (0.8–11.0) | **1.0** (1.04) | 31.8% | 72.9% | 63.6% | 94.4% | Good (moderate contact/late-tail gap) |
| **Bartebar** | 68,100 | 79.2% | 83.7% | 95.8% | 10 (4d) | 4.5 (1.0–11.3) | 2.0 (1.56) | **62.5%** | 70.9% | **76.7%** | 90.8% | Moderate (severe post-mortem delay) |
| **Selteli** | 35,000 | **70.6%** | **74.7%** | 96.9% | 6 (1d) | **4.0** (2.0–8.0) | **1.0** (1.21) | 22.2% | 71.0% | **50.0%** | **62.0%** | Critical (upstream detection & LL gap) |
| **Surte** | 56,400 | 73.5% | 89.1% | **81.4%** | **99 (43d)** | **5.0** (2.0–10.0) | **3.0 (4.15)** | 41.7% | 72.7% | 60.2% | 86.0% | Critical (lab overload & epicentre strain) |
| **District** | **350,000** | **82.6%** | **87.4%** | **92.7%** | **125 (43d)** | **5.0 (2.0–9.0)** | **2.0 (1.94)** | **36.4%** | **72.1%** | **63.5%** | **86.3%** | **Uneven; Surte & Selteli priority** |

*Full tables: `outputs/tables/01_surveillance_cascade_by_subcounty.csv`, `03_timeliness_metrics_summary.csv`, `05_testing_and_lab_backlog.csv`, `06_contact_tracing_performance.csv`, `07_serosurvey_ascertainment.csv`.*

![Surveillance Completeness Across the Outbreak Cascade by Sub-County](figures/fig1_surveillance_cascade_subcounty.svg)

---

## 1. Data Audit & Methodological Safeguards

Pre-analysis validation of the processed workbook uncovered **four critical data integrity issues** that must be accounted for to avoid distorted surveillance metrics (full audit in `outputs/tables/08_data_quality_audit.csv`):

1. **Duplicate rows in the processed `Linelist` (84/1,801 rows, 4.7%):** The sheet contains 1,801 rows, of which 84 are duplicates: 32 exact duplicates sharing the same `id`, 9 exact duplicates with blank `id`, and **43 near-duplicates identical across all 14 other columns where one copy has a blank `id`**. Deduplicating on all non-`id` columns (retaining the row with populated `id`) yields exactly **1,717 unique validated alerts** (674 confirmed, 918 ruled out, 125 suspected), matching the situation briefing exactly.
2. **Uniform ~9–11% item missingness and cross-field discordance:** After deduplication, core identifiers and dates (`id`, `case_name`, `sex`, `age`, `date_onset`, `date_reporting`) are each missing in **8.7%–10.6%** of records across all five sub-counties. Missing `case_name` on **176 records (10.3%; 83 among confirmed/suspected cases)** breaks deterministic name-based linkage to `Contacts` (**75/720 unique naming cases** and **43/427 secondary cases** cannot be linked to `Linelist`). Additionally, **131 records** have a populated `date_outcome` but blank `outcome` (explaining why only 371 confirmed/suspected deaths have `outcome="died"` recorded vs 418 true deaths in the briefing), **153** have `outcome` without `date_outcome`, and **60/662** hospitalized records lack `date_admission`. No chronological inversions (`onset > reporting`, `reporting > test`, `onset > admission`, or `onset > outcome`) exist in `Linelist`.
3. **Anomalous negative contact-tracing intervals (198/1,457, 13.6%):** In `Contacts`, 198 linked traced contacts have `date_traced` earlier than their naming case's `date_reporting` (min `-32` days), and **109/1,721 (6.3%)** have `date_traced` earlier than `date_first_contact`. In **72.7% (144/198)** of negative rows, the naming case was *themselves* a previously listed contact (118 previously traced), suggesting upstream cluster/household tracing dates were copied or mis-entered onto downstream links. Both raw and clean non-negative (`>=0` days) tracing delays are reported below.
4. **Right-censoring and seroconversion lag:**
   - For **contact tracing**, index cases reported in the final 5 days (4–8 January 2027) show **21.1% `unknown` status** (92/435) versus **0.4%–3.1%** in earlier December weeks. We therefore evaluate tracing reach on the **settled cohort** (index cases reported 2 Dec 2026 – 3 Jan 2027, n=2,217) alongside all post-Dec 2 contacts (n=2,652).
   - For the **Serosurvey** (n=600 contacts bled 14–28 days after `date_last_contact`; assay sensitivity 92.7%, specificity 98.5%), **47 of 48 confirmed cases sampled <14 days after symptom onset tested antibody-negative**, whereas **23 of 25 (92.0%) sampled >=14 days after onset tested positive** (matching assay sensitivity). Because the median incubation period after last contact is ~8 days, bleeding contacts 14–20 days post-exposure frequently misses seroconversion (0/158 non-case contacts bled at 14–17d tested positive vs 10/224 = 4.5% at >=21d). Ascertainment estimates are therefore presented both across all lags and restricted to `>=21` days post-last-contact.

---

## 2. Case Detection, Alert Cascade & Ascertainment Completeness

### Alert Generation and Investigation
- Across the district, the system generated **3,847 alerts per 100,000 person-years** and discarded **489 non-case alerts per 100,000 person-years**, indicating active alert generation across all sub-counties (highest raw alert rates in Selteli at 6,368/100k/yr and Surte at 5,277/100k/yr).
- However, **alert investigation completeness** varied sharply by sub-county and **did not improve after the December 2 response escalation** (83.0% pre-Dec 2 vs 81.4% post-Dec 2):
  - **Tesasa:** 100.0% (1,699/1,699)
  - **Lova:** 84.8% (1,285/1,515)
  - **Bartebar:** 79.2% (965/1,219)
  - **Surte:** 73.5% (1,174/1,597 — **423 uninvestigated alerts**)
  - **Selteli:** **70.6%** (844/1,196 — **352 uninvestigated alerts**)
- Alert validation rate among investigated alerts rose from **19.4%–22.7%** in July–September to **50.9%** in December and **57.0%** in January (and **70.0%** post-Dec 2 in Surte), tracking surging kentrovirus prevalence relative to background endemic febrile illness.

### Validated-Alert to Line-List Capture Gap
- Aggregate `Alerts.Validated` totals **1,965**, whereas the deduplicated `Linelist` contains **1,717** records — a **248-record (12.6%) attrition gap**.
- While part of this gap in Tesasa reflects late-December/early-January entry lag (pre-Dec 15 reporting-adjusted gap only ~6 records), **persistent under-entry occurs across Bartebar (16.3% total gap, 46 records), Surte (10.9%, 65 records), Lova (10.1%, 39 records), and most severely Selteli (25.3%, 65 records, worsening sharply after Dec 15)**.

### Serosurvey-Based Case Ascertainment
Cross-linking the 600 serosurveyed contacts to `Contacts` (`was_case`) and `Linelist` reveals how many true infections among contacts escaped detection (`outputs/tables/07_serosurvey_ascertainment.csv`):

- Overall, **102/600 (17.0%)** serosurveyed contacts were notified cases (`was_case = 1`). Among the **498 non-case contacts** (`was_case = 0`), **15 tested seropositive (3.01%; Rogan-Gladen true seroprevalence 1.66%, 95% CI 0.37%–3.74%)**.
- Restricting non-cases to samples drawn **>=21 days after last contact** (n=224, mitigating seroconversion lag) yields **10/224 positive (4.46%; Rogan-Gladen 3.25%)**, implying an **86.3% district-wide ascertainment rate among named contacts** (92.5% across all lags).
- **Sub-county disparities are stark:**
  - **Selteli:** **11.6% (5/43)** of non-case contacts were seropositive (Rogan-Gladen **11.1%**, 95% CI 3.9%–25.2%; rising to **15.8% / RG 15.7%** at >=21d lag), giving an estimated contact ascertainment of only **62.0%–69.7%** — directly corroborating Selteli's poor alert investigation (70.6%) and line-list capture (74.7%).
  - **Surte:** **3.3% (8/246)** non-case seropositivity (RG **1.9%**; **2.9%** at >=21d lag), implying **86.0%–90.3%** ascertainment among contacts.
  - **Bartebar & Lova:** Low undetected contact seropositivity (RG 0.0%–3.1%), implying **90.8%–94.4%** ascertainment at >=21d lag.
  - **Tesasa:** **0/69 (0.0%)** non-case contacts tested positive, consistent with near-complete (~100%) ascertainment among named contacts.
- *Important caveat:* Because serosurvey participants were sampled exclusively from *named contacts of listed cases*, true **community-wide** ascertainment (including infections never linked to any notified case) is lower than these contact-cohort estimates — particularly in Selteli and Surte where 26%–29% of alerts go uninvestigated.

![Line-List Data Completeness and Serosurvey Ascertainment](figures/fig5_completeness_and_serosurvey.svg)

---

## 3. Reporting Completeness & Data Quality

- **Core demographic and temporal completeness** in the deduplicated `Linelist` (n=1,717) sits consistently around **89%–91%** (`id` 90.6%, `case_name` 89.7%, `sex` 90.3%, `age` 89.4%, `date_onset` 90.4%, `date_reporting` 91.3%), with **100.0%** completeness for `case_type` and `sub_county`. Missingness is uniform across sub-counties (~7%–12% per field), indicating systemic data-entry/export omissions rather than a single-site failure.
- **Clinical outcome completeness** is substantially weaker: among confirmed and suspected cases (n=799), `outcome` is recorded for **70.8% (566)** and `date_outcome` for **71.3% (570)**, with **58 confirmed/suspected records** having a `date_outcome` but blank `outcome` and **38** having `outcome` without `date_outcome`.
- **Contact exposure dates** in `Linelist` are recorded for **35.4%–36.8%** of confirmed/suspected cases (283–294/799), whereas the dedicated `Contacts` table achieves **100.0%** completeness on names, sub-county, contact demographics, `date_first_contact`, `was_case`, and `status`, and **96.6%** on `date_last_contact`.
- **Identifier integrity:** Replacing name-based cross-table joins with mandatory unique person/alert IDs would eliminate both the 4.7% duplicate-row rate and the 10.4% unlinked naming-case rate between `Contacts` and `Linelist`.

---

## 4. Timeliness of Case Detection, Reporting & Clinical Care

![Surveillance Timeliness Dashboard](figures/fig2_timeliness_distributions.svg)

### Onset-to-Reporting Delay
- **All validated alerts (n=1,418):** Median **6.0 days** (IQR 3.0–12.0; mean 8.30; p90 19.0; max 52).
- **Confirmed + Suspected cases (n=658):** Median **5.0 days** (IQR 2.0–9.0; mean 6.55; p90 16.0; max 38). Confirmed cases (median **4.0 days**) and suspected cases (**5.0 days**) are reported faster than non-cases (**7.0 days**, IQR 4.0–14.0), likely reflecting greater severity and active contact tracing.
- **Temporal trend:** Median onset-to-reporting for confirmed/suspected cases improved modestly from **5.0 days** pre-Dec 2 (24.9% <=2d) to **4.0 days** post-Dec 2 (34.7% <=2d), driven almost entirely by **traced contacts**.
- **Profound impact of contact tracing on detection speed (Post-Dec 2):**
  - **Actively traced contacts (n=120):** Median **0.0 days** (IQR 0.0–6.25; mean 4.62d)
  - **Listed but untraced contacts (n=151):** Median **6.0 days** (IQR 2.0–10.0; mean 6.57d)
  - **Unlinked community cases (n=158):** Median **6.0 days** (IQR 2.0–12.0; mean 7.87d)
- **Sub-county differences:** Tesasa has the tightest distribution (median **4.0d**, IQR 1.5–6.0), whereas **Surte** (median **5.0d**, IQR 2.0–10.0), **Bartebar** (median **4.5d**, IQR 1.0–11.3, 38.2% >7d), and **Lova** (median **4.0d**, IQR 0.8–11.0, 36.5% >7d) exhibit long right tails of severely delayed notifications.

### Pre-Reporting Hospitalization, Post-Mortem Detection & Hospital Capacity Strain
- **Hospitalization outpaces surveillance:** Median onset-to-admission is **4.0 days** (IQR 2.0–5.0) — *faster* than onset-to-reporting (**5.0 days**). Consequently, **54.1% (219/405)** of hospitalized confirmed/suspected cases were admitted **before** surveillance reporting (median `date_admission - date_reporting` = **-1.0 day**, IQR -6.0 to +2.0), consistently 49%–56% across every sub-county and unchanged post-Dec 2 (56.0% pre vs 53.3% post). Hospital-based alert notification is not triggering timely line-list entry.
- **Post-mortem reporting is alarmingly high:** Among confirmed/suspected deaths with both dates (n=308), **32.1% (99)** were reported strictly **after** death and **36.4% (112)** on or after the day of death — worsening slightly post-Dec 2 (37.6% vs 33.7% pre-Dec 2). **Bartebar (62.5%, 15/24)** and **Surte (41.7%, 68/163)** are worst affected, compared with **Tesasa (18.0%, 9/50)**.
- **All five hospitals exceeded outbreak bed capacity by 196%–271%:** Peak occupancy reached 45/23 beds (196%) in Surte, 52/22 (236%) in Tesasa Referral Hospital (which absorbed **74 cross-district referrals**, including 45 from Surte), 25/10 (250%) in Lova, 18/8 (225%) in Bartebar, and 19/7 (271%) in Selteli.

---

## 5. Testing Completeness, Turnaround & Laboratory Capacity

![Laboratory Capacity Bottleneck in Surte](figures/fig3_surte_lab_bottleneck.svg)

- **District-wide testing completeness** stands at **92.7% (1,592/1,717)** overall, falling sharply in December (**92.2%**) and January (**59.2%**).
- **The backlog is overwhelmingly a Surte laboratory capacity crisis:**
  - **Bartebar (95.8%, 10 suspected), Lova (98.6%, 5), Selteli (96.9%, 6), and Tesasa (98.8%, 5):** Together account for only **26 suspected cases (20.8% of backlog)**, **all reported between 4–8 January 2027** (median wait 0.5–1.5 days — normal routine turnaround). Their post-Dec 2 reporting-to-test turnaround remained **1.0–2.0 days** (mean 1.04–1.56d, p90 2.0–3.0d).
  - **Surte (81.4%, 99 suspected):** Holds **79.2% of the district's entire untested backlog**, with untested cases dating back to **26 November 2026** (median wait **7.0 days**, IQR 3.0–13.3, max **43 days**). Surte's weekly validated alerts surged from 18–27/week in early November to **33–62/week** in late November–January, while weekly tests performed plateaued at **26–35 tests/week** (max 9/day; Dec–Jan active-day mean 4.44/day).
  - Consequently, Surte's `reporting_to_test` turnaround tripled from **1.0 day** (mean 1.31d, p90 3.0d) pre-Dec 2 to **3.0 days** (mean **4.15d**, p90 **9.0d**, max **16d**) post-Dec 2, pushing median `onset_to_test` for Surte cases to **8.0 days** (vs 4.0–6.0 days elsewhere).
- **Test positivity rate** escalated from **2.4%–2.5%** in July–August to **46.7%** in November, **69.9%** in December, and **78.0%** in January (and **70.3%** overall in Surte vs **27.7%–40.3%** elsewhere), confirming that testing capacity is severely outpaced by epidemic incidence in Surte.

---

## 6. Contact Tracing Completeness, Coverage & Timeliness

![Contact Tracing Performance](figures/fig4_contact_tracing_performance.svg)

- **Case interview & contact elicitation:** Only confirmed and suspected cases name contacts (`0/825` non-cases). Post-Dec 2, **95.1% (451/474)** of named confirmed/suspected cases elicited at least one contact (**98.7%** of confirmed cases; **82.2%** of suspected cases), naming a median of **5.0 contacts/case** (IQR 3.0–7.0; mean 4.95; highest in Bartebar at 6.0 and lowest in Surte/Tesasa at 4.0).
- **Follow-up reach and attrition (Post-Dec 2):**
  - Across all 2,652 contacts linked to post-Dec 2 index cases: **57.0% (1,512)** `under_followup`, **11.7% (311)** became `case`, **26.6% (705)** `lost_to_followup`, and **4.7% (124)** `unknown`.
  - Excluding the right-censored final week (4–8 Jan, where 21.1% are still pending `unknown`), the **settled cohort (2 Dec – 3 Jan, n=2,217)** shows **72.1% successfully reached** (**58.4%** `under_followup` + **13.7%** `case`), **26.4% (586) lost to follow-up**, and only **1.4% (32) remaining `unknown`**.
  - Remarkably, settled contact reach (**70.9%–72.9%**) and loss-to-followup (**25.6%–27.6%**) are **nearly identical across all five sub-counties**, pointing to a district-wide structural barrier (e.g., community trust, mobility, or tracing staffing ratios) rather than a single-sub-county anomaly.
- **Tracing timeliness & quarantine before onset:**
  - Excluding the 198 anomalous negative records, clean tracing turnaround (`date_traced - index_date_reporting`, n=1,259) is **median 2.0 days** (IQR 1.0–2.0; mean 2.27d; **78.1% <=2 days**, **90.4% <=3 days**), consistent across all five sub-counties (median 2.0 days everywhere).
  - Among **132 traced secondary cases** with onset dates, **85 (64.4%)** were quarantined strictly **before** symptom onset and **13 (9.8%)** on the day of onset (**74.2% quarantined on or before onset**, median lead time **+2.0 days**, IQR -1.0 to +6.0).
- **Epidemiological coverage of new cases:** Post-Dec 2, **63.5% (301/474)** of named confirmed/suspected cases were previously listed contacts, and **27.8% (132/474)** had been actively traced prior to/around diagnosis. Coverage was highest in **Bartebar (76.7% known / 39.7% traced)** and **Tesasa (72.2% / 35.2%)**, and lowest in **Selteli (50.0% / 19.0%)** and **Surte (60.2% / 22.9%)**.

---

## 7. Prioritized Operational Recommendations

| Priority | Target Area | Bottleneck Addressed | Concrete Action |
|---|---|---|---|
| **1 (Immediate)** | **Surte** (Laboratory) | 99-case backlog (79% of district total, wait up to 43d); 3.0d median / 9.0d p90 turnaround | Surge Surte lab capacity from ~30 to >=65 tests/week via sample referral/load-sharing to Lova & Tesasa labs (currently <4 tests/day), prioritize oldest suspected cases and hospitalized patients, and deploy rapid triage testing. |
| **2 (Immediate)** | **Selteli & Surte** (Alert Investigation & LL Entry) | 29.4% & 26.5% uninvestigated alerts; 25.3% validated-to-LL loss & ~62% contact ascertainment in Selteli | Deploy additional rapid-response investigation teams to Selteli and Surte; audit and reconcile the 248 validated alerts missing from the line list (starting with Selteli's post-Dec 15 gap of ~48 records). |
| **3 (High)** | **All Sub-Counties** (esp. **Bartebar & Surte**) | 54.1% admitted before reporting; 36.4% reported on/after death (62.5% in Bartebar) | Embed real-time surveillance liaison officers at all 5 hospitals (and community death reporting channels) so every suspected admission triggers same-day line-list entry and immediate contact elicitation rather than waiting for post-admission investigation. |
| **4 (High)** | **District-Wide** (Contact Tracing) | Uniform 26.4% loss to follow-up; only 27.8% of new cases actively traced | Strengthen community engagement and quarantine support packages to cut loss-to-followup from 26% to <10%; expand contact elicitation to the 17.8% of suspected cases currently not naming contacts (especially in Surte while lab results are pending). |
| **5 (Medium)** | **Data Management & Surveillance IT** | 4.7% duplicate rows, ~10% missing core fields, 131 missing outcomes with dates, 198 negative tracing dates | Enforce unique system-generated person IDs across `Alerts`, `Linelist`, `Contacts`, and `Serosurvey`; add automated validation rules preventing duplicate entry, blank `outcome` when `date_outcome` is filled, and `date_traced < date_first_contact` / `index_date_reporting`; standardize serosurvey sampling at >=21 days post-last-contact. |

---

## Reproducible Outputs Index

- **Script:** `scripts/evaluate_surveillance.py`
- **Summary Tables (`outputs/tables/`):**
  - `01_surveillance_cascade_by_subcounty.csv`
  - `02_linelist_data_completeness.csv`
  - `03_timeliness_metrics_summary.csv`
  - `04_monthly_surveillance_trends.csv`
  - `05_testing_and_lab_backlog.csv`
  - `06_contact_tracing_performance.csv`
  - `07_serosurvey_ascertainment.csv`
  - `08_data_quality_audit.csv`
- **Figures (`outputs/figures/`):**
  - `fig1_surveillance_cascade_subcounty.svg`
  - `fig2_timeliness_distributions.svg`
  - `fig3_surte_lab_bottleneck.svg`
  - `fig4_contact_tracing_performance.svg`
  - `fig5_completeness_and_serosurvey.svg`
- **Structured Metrics:** `outputs/surveillance_evaluation_metrics.json`
