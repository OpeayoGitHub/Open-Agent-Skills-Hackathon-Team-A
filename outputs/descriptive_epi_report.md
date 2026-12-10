# Kentrovirus Outbreak — Ante District — Descriptive Epidemiology Report (Time, Place & Person)

**Data cutoff (inferred from maximum observed date):** `2027-01-08` (extract filename date: `2027-01-09`) | **Input:** `data-scenario-A/processed/outbreak_data_processed_2027-01-09.xlsx` & `data-scenario-A/processed/areas.geojson`
**Reference intervention date:** `2026-12-02` (Contact tracing started)

## 1. Executive Summary

- **Case burden & classification:** After removing **41** exact duplicates and **43** missing-ID near-duplicates (0 conflicting-ID duplicates) from **1,801** raw rows, the deduplicated line list contains **1,717** validated alerts: **674 Confirmed**, **125 Suspected** (pending test), and **918 Not a case** (ruled out; excluded from case counts and attack rates). Total **Active cases (Confirmed + Suspected, C+S) = 799**. Overall laboratory test positivity is **42.3% (39.9–44.8%)** (674/1,592 tested alerts).
- **Time & right-truncation:** The earliest active-case symptom onset was **2026-07-06** (ISO week **2026-W28**, in **Tesasa**); earlier records back to 2026-06-27 (2026-W26) were solely `Not a case` background alerts. Empirical onset-to-reporting delay among active cases has median **5.0 days** (IQR 2.0–9.0, p90 = **16.0 days**), defining a **16-day right-censoring window** (`2026-12-24` to `2027-01-08`). By reporting date (avoiding onset truncation), recent 14-day momentum is **Last 14d (2026-12-26..2027-01-08): 244 Active vs prior 14d: 180 (+64, +35.6%)**.
- **Place & active hotspots:** District-wide cumulative attack rates are **19.26 (17.83–20.77)** (Confirmed) and **22.83 (21.27–24.47)** (Active C+S) per 10,000 across 350,000 residents. **Surte** leads both cumulative burden (71.6/10,000; n=404) and recent 14-day reporting incidence (18.4/10,000; 25.7% of its cases in the last 14 days), while later-affected areas show the highest recent concentration — led by **Bartebar** (42.9% of its cases in the last 14 days; 5.3/10,000) and **Selteli** (second-highest recent 14-day rate at 9.4/10,000; 40.7% in the last 14 days).
- **Person & censoring-aware severity:** Active cases have median age **25.0 years** (IQR 15.0–39.0) and balanced sex distribution (M:F = **0.98** among known sex). Observed Active attack rates peak in the **15-64** age band (29.9/10,000) and are lowest in **5-14** (10.7/10,000). Among **Confirmed cases (primary benchmark)**, **65.9% (62.2–69.4%)** (444/674) were hospitalised. Because death occurs much faster than recovery (median **8.0d** vs **17.0d**), crude known-outcome CFR is upward-biased (**67.1% (62.9–71.0%)**); restricting to the **uncensored cohort** (`onset <= 2026-12-06`, >= 33d follow-up) yields a Confirmed CFR of **61.5% (55.7–67.0%)** (naive lower bound: **50.7% (47.0–54.5%)**; Active C+S uncensored cohort sensitivity: **59.6% (53.8–65.1%)**).

## 2. Pre-Analysis Data Quality, Missingness & MAR Audit

Full audit metrics are saved in [`tables/table0_data_quality_audit.csv`](tables/table0_data_quality_audit.csv).

- **Deduplication:** 1,801 raw rows -> **41** exact duplicates removed -> **43** near-duplicates identical on all fields except a missing `id` removed (retaining the non-null `id` record) -> **1,717** unique records (**0** conflicting-ID duplicates, **0** duplicate non-null IDs).
- **Chronology & bounds:** **0** violations across all five chronological checks (`onset <= reporting`, `reporting <= test`, `onset <= admission`, `onset <= outcome`, `admission <= outcome`), **0** dates after cutoff `2027-01-08`, **0** negative ages, and **0** ages >120 years (observed age range: 1–90 years).
- **Conditional missingness & outcome discrepancies:**
  - *Hospital admission dates (conditional on hospitalised cases only):* Among **662** hospitalised records overall, **60** (9.1%) lack `date_admission` (Active: **48/492** [9.8%]; Confirmed: **44/444** [9.9%]). Zero records have `date_admission` without `hospital`.
  - *Outcome dates (conditional on resolved outcomes only):* Among **1337** records with a populated `outcome`, **153** (11.4%) lack `date_outcome` (Active: **54/566** [9.5%]).
  - *Recorded `date_outcome` with blank `outcome` label:* **131** records overall (**58** Active: 54 Confirmed, 4 Suspected; plus 73 Not a case) have a recorded `date_outcome` yet blank `outcome`. These represent unlabelled resolved outcomes rather than true ongoing illnesses and must be reconciled during human review.
- **Denominator alignment:** Geographic unit names align 1:1 across line list, census population, and GeoJSON boundaries (`aligned=True`). Census population lacks a sex breakdown, so sex-specific attack rates are **not** computed. Sub-county population age proportions are virtually identical to the district standard (maximum difference across all `area x age_group` cells: **0.00 percentage points**).
- **Privacy verification:** Personal names (`case_name`) were excluded from all analytical structures and verified absent from all outputs.

### Non-Random Missingness (MAR) Flags (`p < 0.05` or max/min stratum ratio `>= 1.5x`)

| Cohort | Field | Stratifier | Min Stratum | Max Stratum | Ratio | Chi-Square p | Classification |
|---|---|---|---|---|---|---|---|
| All | `date_onset` | sub_county | Bartebar: 16/236 (6.8%) | Surte: 56/533 (10.5%) | 1.55x | 0.565 | **MAR (non-random)** |
| All | `outcome` | sub_county | Surte: 104/533 (19.5%) | Selteli: 55/192 (28.6%) | 1.47x | 0.033 | **MAR (non-random)** |
| Active (C+S) | `date_onset` | sub_county | Bartebar: 4/84 (4.8%) | Surte: 47/404 (11.6%) | 2.44x | 0.412 | **MAR (non-random)** |
| Active (C+S) | `date_reporting` | sub_county | Bartebar: 4/84 (4.8%) | Surte: 44/404 (10.9%) | 2.29x | 0.141 | **MAR (non-random)** |
| Active (C+S) | `sex` | sub_county | Bartebar: 7/84 (8.3%) | Lova: 19/113 (16.8%) | 2.02x | 0.140 | **MAR (non-random)** |
| Active (C+S) | `outcome` | sub_county | Surte: 89/404 (22.0%) | Selteli: 38/81 (46.9%) | 2.13x | <0.001 | **MAR (non-random)** |
| Active (C+S) | `age` | sex (f vs m) | m: 23/353 (6.5%) | f: 44/359 (12.3%) | 1.88x | 0.009 | **MAR (non-random)** |

## 3. Time Analysis (Epidemic Curves, Right-Truncation & Delays)

![Epidemic curves by time](figures/fig1_time_epicurves.svg)

Supporting tables: [`tables/table2_epicurve_weekly.csv`](tables/table2_epicurve_weekly.csv), [`tables/table2b_epicurve_daily_recent.csv`](tables/table2b_epicurve_daily_recent.csv), and [`tables/table5_delays_and_cfr_cohorts.csv`](tables/table5_delays_and_cfr_cohorts.csv).

- **Outbreak start vs. background alerts:** The first active case had symptom onset on **2026-07-06** (ISO week **2026-W28**) in **Tesasa**. Earlier ISO weeks back to **2026-W26** (earliest onset `2026-06-27`) contain exclusively `Not a case` alerts reflecting baseline syndromic surveillance.
- **Epidemic trajectory & right-censoring:** Weekly active onsets rose through late 2026, peaking outside the censoring window in **2026-W50** (n=88; 79 Confirmed, 9 Suspected), while reporting peaked in **2026-W53** (n=117). Because 90% of active cases are reported within **16 days** of symptom onset, onset counts from **`2026-12-24` to `2027-01-08`** are subject to right-truncation; in addition, final week 2027-W01 partial: 5/7 days (2027-01-04 to 2027-01-08).
- **Recent 14-day momentum (by reporting date):** In the last complete 14-day window (`2026-12-26` to `2027-01-08`), **244** Active cases were reported (154 Confirmed, 90 Suspected), compared with **180** (164 Confirmed, 16 Suspected) in the preceding 14 days (`2026-12-12` to `2026-12-25`): an absolute change of **+64** cases (**+35.6%**).
- **Missing-onset sensitivity check:** **81** of 799 Active cases (**10.1%**) lack `date_onset` (73 of these have `date_reporting`). Among cases reported in the last 14 days, **27/244 (11.1%)** lack `date_onset`, compared with **18/180 (10.0%)** in the preceding 14 days — confirming that excluding missing-onset records does not create an artificial drop in recent momentum, though it understates absolute onset-curve heights by ~10.1%.

### Key Reporting and Clinical Intervals (Active C+S Cases)

| Interval | n | Median (days) | IQR (days) | 90th Percentile | Mean (days) | Range (days) |
|---|---:|---:|---|---:|---:|---|
| onset -> reporting | 658 | 5.0 | 2.0–9.0 | 16.0 | 6.55 | 0–38 |
| reporting -> test | 619 | 1.0 | 1.0–2.0 | 4.0 | 1.83 | 0–16 |
| onset -> admission | 407 | 4.0 | 2.0–5.0 | 6.0 | 3.84 | 0–10 |
| onset -> death | 308 | 8.0 | 5.0–10.0 | 13.0 | 8.10 | 1–23 |
| onset -> recovery | 152 | 17.0 | 11.0–25.0 | 32.9 | 19.41 | 4–67 |
| admission -> death | 250 | 4.0 | 2.0–7.0 | 9.1 | 4.42 | 0–18 |
| admission -> recovery | 70 | 12.0 | 6.0–20.5 | 26.2 | 14.30 | 1–48 |

### Bias-Free Pre- vs. Post-Intervention Delay Comparison (`2026-12-02`: Contact tracing started)

Comparing all post-event onsets up to `2027-01-08` against pre-event onsets introduces severe **right-truncation bias** (recent onsets can only appear in the line list if reported quickly; naive post-event median = **4.0d**, mean = 5.27d). Restricting post-event onsets to those with at least **16 days** of follow-up (`2026-12-02` to `2026-12-23`) and pairing with a reporting-date cohort yields:

| Cohort Comparison (`onset -> reporting`, Active C+S) | n | Median (days) | IQR (days) | Mean (days) | Mann-Whitney p |
|---|---:|---:|---|---:|---:|
| Pre-event onset (`< 2026-12-02`) | 249 | 6.0 | 3.0–12.0 | 8.66 | — |
| Post-event onset **uncensored** (`2026-12-02`..`2026-12-23`) | 244 | 5.0 | 2.0–11.0 | 6.88 | 0.002 |
| Pre-event reporting (`< 2026-12-02`) | 185 | 5.0 | 3.0–9.0 | 6.68 | — |
| Post-event reporting (`>= 2026-12-02`) | 473 | 4.0 | 1.0–10.0 | 6.50 | 0.029 |

## 4. Place Analysis (Spatial Spread, Cumulative vs. Recent Burden)

![Geographic maps and area incidence curves](figures/fig2_place_map_and_incidence.svg)

Full area-level metrics are in [`tables/table3_place_summary.csv`](tables/table3_place_summary.csv).

- **Spatial spread sequence (by first active onset):** **Tesasa** (`2026-07-06`) -> **Surte** (`2026-08-14`) -> **Lova** (`2026-08-20`) -> **Selteli** (`2026-11-10`) -> **Bartebar** (`2026-11-17`).
- **Cumulative vs. recent hotspot contrast:** **Surte** leads both cumulative burden (71.6/10,000; n=404) and recent 14-day reporting incidence (18.4/10,000; 25.7% of its cases in the last 14 days), while later-affected areas show the highest recent concentration — led by **Bartebar** (42.9% of its cases in the last 14 days; 5.3/10,000) and **Selteli** (second-highest recent 14-day rate at 9.4/10,000; 40.7% in the last 14 days).
- **Age-standardisation check:** Because census age distributions are virtually identical across all 5 sub-counties (max stratum difference 0.00 pp), direct age-standardised attack rates (both known-age and missing-age-adjusted) track crude attack rates closely; spatial disparities are therefore **not** an artifact of population age structure.

| Sub-County | Pop | Density (/km²) | First Onset | Conf | Susp | Active (C+S) | Positivity (95% CI) | Cumul. Active AR /10k (95% CI) | Direct ASR (MCAR-adj) /10k | Recent 14d Rate /10k (95% CI) | % Cases in Last 14d | Med Delay (d) |
|---|---:|---:|---|---:|---:|---:|---|---:|---:|---:|---:|---:|
| Tesasa | 102,600 | 158.3 | 2026-07-06 | 112 | 5 | 117 | 27.7% (23.6–32.3%) | 11.4 (9.4–13.7) | 11.4 | 3.1 (2.1–4.4) | 27.4% | 4.0 |
| Surte | 56,400 | 60.4 | 2026-08-14 | 305 | 99 | 404 | 70.3% (65.8–74.4%) | 71.6 (64.8–79.0) | 71.6 | 18.4 (15.1–22.3) | 25.7% | 5.0 |
| Lova | 87,900 | 129.9 | 2026-08-20 | 108 | 5 | 113 | 31.6% (26.9–36.7%) | 12.9 (10.6–15.5) | 12.9 | 4.4 (3.2–6.1) | 34.5% | 4.0 |
| Selteli | 35,000 | 61.0 | 2026-11-10 | 75 | 6 | 81 | 40.3% (33.5–47.5%) | 23.1 (18.4–28.8) | 23.1 | 9.4 (6.5–13.2) | 40.7% | 4.0 |
| Bartebar | 68,100 | 140.3 | 2026-11-17 | 74 | 10 | 84 | 32.7% (27.0–39.1%) | 12.3 (9.8–15.3) | 12.3 | 5.3 (3.7–7.3) | 42.9% | 4.5 |
| **District Total** | 350,000 | 105.5 | 2026-07-06 | 674 | 125 | 799 | 42.3% (39.9–44.8%) | 22.8 (21.3–24.5) | 22.8 | 7.0 (6.1–7.9) | 30.5% | 5.0 |

## 5. Person & Clinical Severity Analysis (Demographics, Attack Rates & Censoring-Aware CFR)

![Demographics, age-specific attack rates, and censoring-aware CFR](figures/fig3_person_demographics_severity.svg)

Supporting tables: [`tables/table4_person_age_rates_severity.csv`](tables/table4_person_age_rates_severity.csv), [`tables/table4b_age_sex_pyramid.csv`](tables/table4b_age_sex_pyramid.csv), and [`tables/table5_delays_and_cfr_cohorts.csv`](tables/table5_delays_and_cfr_cohorts.csv).

### 5.1 Age and Sex Profile

| Case Group | N | Age Median (IQR) | Age Mean (Range) | Age Missing n (%) | Female n | Male n | M:F Ratio (known) | Sex Missing n (%) |
|---|---:|---|---|---|---:|---:|---:|---|
| Confirmed | 674 | 25.0 (15.0–39.0) | 27.8 (1–89) | 67 (9.9%) | 311 | 284 | 0.91 | 79 (11.7%) |
| Suspected | 125 | 26.0 (17.0–41.0) | 29.1 (1–90) | 10 (8.0%) | 48 | 69 | 1.44 | 8 (6.4%) |
| Active (C+S) | 799 | 25.0 (15.0–39.0) | 28.0 (1–90) | 77 (9.6%) | 359 | 353 | 0.98 | 87 (10.9%) |
| Not a case | 918 | 18.0 (9.0–33.0) | 22.9 (1–89) | 105 (11.4%) | 416 | 423 | 1.02 | 79 (8.6%) |

The 5-year age–sex pyramid (`fig3`, Panel A) plots **645** of 799 Active (C+S) cases, excluding **154** cases for missing demographics (age only=67, sex only=77, both=10).

### 5.2 Age-Specific Attack Rates (Missingness-Transparent)

Because **77 (9.6%)** Active cases (and **67 [9.9%]** Confirmed cases) lack recorded age, observed age-specific attack rates are **downward-biased**. Proportional-allocation MCAR sensitivity rates are shown alongside observed rates. **Important MAR caveat:** Step 1 flagged **non-random age missingness by sex** among Active cases (f: 12.3% vs m: 6.5%, ratio = **1.88x**, chi-square `p = 0.009`). Therefore, uniform MCAR scaling (`1 / (1 - 0.096)`) is approximate and may under-correct strata with higher female representation.

| Age Group | Population | Conf n | Conf AR /10k (95% CI) | Conf AR (MCAR-scaled) | Active n | Active AR /10k (95% CI) | Active AR (MCAR-scaled) |
|---|---:|---:|---|---:|---:|---|---:|
| 0-4 | 53,465 | 53 | 9.91 (7.43–12.97) | 11.01 | 61 | 11.41 (8.73–14.66) | 12.63 |
| 5-14 | 101,021 | 93 | 9.21 (7.43–11.28) | 10.22 | 108 | 10.69 (8.77–12.91) | 11.83 |
| 15-64 | 177,601 | 442 | 24.89 (22.62–27.32) | 27.63 | 532 | 29.95 (27.46–32.61) | 33.15 |
| 65+ | 17,913 | 19 | 10.61 (6.39–16.56) | 11.78 | 21 | 11.72 (7.26–17.92) | 12.97 |
| **All ages** | 350,000 | 674 | 19.26 (17.83–20.77) | 19.26 | 799 | 22.83 (21.27–24.47) | 22.83 |

### 5.3 Clinical Severity: Hospitalisation & Censoring-Aware CFR

- **Primary benchmark vs. sensitivity:** **Confirmed cases** serve as the primary clinical-severity benchmark (untested Suspected cases contain a mixture of true cases and other illnesses that can dilute severity); **Active (C+S)** is reported alongside as a sensitivity check given the laboratory testing backlog (n=125 Suspected).
- **Hospitalisation:** Among Confirmed cases, **444/674** (**65.9%**, 95% CI 62.2–69.4%) were hospitalised (of whom 44 [9.9%] lack `date_admission`). Among Active (C+S) cases, **492/799** (**61.6%**, 95% CI 58.2–64.9%) were hospitalised (48 [9.8%] lacking `date_admission`).
- **Why censoring-aware CFR is mandatory:** Median `onset -> death` (**8.0 days**, p90 = 13.0d) is less than half of median `onset -> recovery` (**17.0 days**, p90 = **32.9 days**). Consequently, fatal cases resolve much earlier than survivors, biasing crude known-outcome CFR upward during active growth. The **uncensored cohort** restricts to cases with `date_onset <= 2026-12-06` (`cutoff - max(21d, ceil(p90_recovery))` = `33 days` follow-up).

| Age Group | Conf Hosp % (95% CI) | Conf Naive CFR (95% CI) | **Conf Uncensored Cohort CFR (95% CI)** | Conf Known-Outcome CFR (95% CI) | Conf Pending (Cohort Pend.) | Active Uncensored Cohort CFR (95% CI) |
|---|---|---|---|---|---:|---|
| 0-4 | 60.4% (46.9–72.4%) | 41.5% (29.3–54.9%) | 61.5% (35.5–82.3%) | 62.9% (46.3–76.8%) | 18 (2) | 61.5% (35.5–82.3%) |
| 5-14 | 63.4% (53.3–72.5%) | 44.1% (34.4–54.2%) | 63.2% (47.3–76.6%) | 64.1% (51.8–74.7%) | 29 (9) | 60.0% (44.6–73.7%) |
| 15-64 | 66.7% (62.2–71.0%) | 53.8% (49.2–58.4%) | 61.5% (54.5–68.1%) | 68.2% (63.1–72.9%) | 93 (22) | 59.4% (52.5–65.9%) |
| 65+ | 63.2% (41.0–80.9%) | 36.8% (19.1–59.0%) | 40.0% (11.8–76.9%)† (n=5<10) | 53.8% (29.1–76.8%) | 6 (1) | 40.0% (11.8–76.9%)† (n=5<10) |
| **All ages** | 65.9% (62.2–69.4%) | 50.7% (47.0–54.5%) | **61.5% (55.7–67.0%)** | 67.1% (62.9–71.0%) | 164 (39) | 59.6% (53.8–65.1%) |

*†Fewer than 10 resolved cases in the uncensored cohort; interpret wide CI with caution.*

### 5.4 Area-Level Severity (With Comparability Caution)

> **Caution:** Do **not** compare crude known-outcome CFRs directly across sub-counties with markedly different outbreak start dates and pending-outcome proportions (pending outcomes among Active cases range from **22.0%** to **46.9%** across sub-counties). Where fewer than 10 resolved cases exist in the uncensored cohort (`onset <= 2026-12-06`), cohort CFR is suppressed.

| Sub-County | Conf Resolved (Pending %) | Conf Naive CFR (95% CI) | Conf Uncensored Cohort CFR (95% CI) | Conf Known-Outcome CFR (95% CI) | Active Uncensored Cohort CFR (95% CI) |
|---|---:|---|---|---|---|
| Tesasa | 80 (28.6%) | 50.0% (40.9–59.1%) | 66.0% (52.2–77.6%) | 70.0% (59.2–78.9%) | 66.0% (52.2–77.6%) |
| Surte | 262 (14.1%) | 57.7% (52.1–63.1%) | 63.0% (55.4–70.0%) | 67.2% (61.3–72.6%) | 59.8% (52.3–66.8%) |
| Lova | 80 (25.9%) | 49.1% (39.8–58.4%) | 53.1% (36.4–69.1%) | 66.2% (55.4–75.7%) | 53.1% (36.4–69.1%) |
| Selteli | 42 (44.0%) | 41.3% (30.9–52.6%) | 70.6% (46.9–86.7%) | 73.8% (58.9–84.7%) | 70.6% (46.9–86.7%) |
| Bartebar | 46 (37.8%) | 35.1% (25.2–46.5%) | 35.7% (16.3–61.2%) | 56.5% (42.2–69.8%) | 35.7% (16.3–61.2%) |

## 6. Limitations, Scope Boundaries & Human Epidemiologist Review

- **Ascertainment & surveillance sensitivity:** All attack rates and incidence figures reflect *ascertained* alerts entering the line list. Differential alert investigation and laboratory testing capacity across sub-counties can distort apparent attack rates, test positivity, and the Confirmed-to-Suspected mix.
- **Outcome censoring & missing-outcome labels:** Uncensored cohort CFR still assumes that remaining pending/unlabelled outcomes within the cohort (Confirmed: 39/317) are not strongly selective for death or survival. In addition, 58 Active cases have a recorded `date_outcome` but blank `outcome` label, representing an important data-completeness gap.
- **Missing demographic denominators & MAR age missingness:** Census population data lack a sex breakdown (preventing sex-specific attack rates), and proportional allocation of missing age assumes MCAR despite observed non-random age missingness by sex among Active cases.
- **Scope boundary:** This descriptive analysis deliberately excludes raw data ETL, full alert-investigation cascade evaluation, contact-tracing coverage/performance, serosurvey ascertainment modelling, hospital bed-occupancy modelling, and transmission (`Rt`) forecasting.
- **Required human epidemiologist review prior to external distribution:**
  1. Verify deduplication decisions (specifically the 43 missing-ID near-duplicates) and confirm case-definition alignment with Ministry of Health standards.
  2. Confirm that the empirical right-censoring window (16 days) and uncensored CFR cutoff (`2026-12-06`) reflect field reporting lags.
  3. Assess whether high recent 14-day incidence hotspots reflect genuine transmission surges versus expanded testing/reporting, reconcile blank-label `date_outcome` records, and visually verify all figures.
