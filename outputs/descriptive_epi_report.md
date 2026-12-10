# Kentrovirus Outbreak — Ante District: Time–Place–Person Descriptive Epidemiology Report

**Data source:** `data-scenario-A/processed/outbreak_data_processed_2027-01-09.xlsx` and `data-scenario-A/processed/areas.geojson`
**Inferred data cutoff date:** `2027-01-08` (maximum observed date across all line-list date fields)
**Reproducible command:** `python scripts/descriptive_epi.py --xlsx data-scenario-A/processed/outbreak_data_processed_2027-01-09.xlsx --geojson data-scenario-A/processed/areas.geojson --out-dir outputs --title "Kentrovirus Outbreak — Ante District" --event-date 2026-12-02 --event-label "Contact tracing & isolation started"` (all numbers, tables, and figures generated programmatically)

## Executive Summary

- **Outbreak scale & case classification:** After removing **84** duplicate records (41 exact duplicates and 43 missing-ID near-duplicates; 0 conflicting-ID duplicates) from 1,801 raw rows, the deduplicated line list contains **1,717** validated alerts: **799 active cases** (**674 Confirmed** + **125 Suspected** pending laboratory testing) and **918 ruled out (`Not a case`)**. Overall laboratory test positivity among tested alerts is **42.3% (39.9–44.8%)** (674/1,592; 92.7% tested).
- **Time & momentum (right-truncation-aware):** Active symptom onsets span **2026-07-06** to **2027-01-08**, peaking at **109** active cases in ISO week **2026-W52** (and **117** active reports in **2026-W53**). Because the empirical 90th-percentile onset-to-reporting delay is **16 days** (median 5.0 days, IQR 2.0–9.0), onset counts from **2026-12-24** onward are right-censored. By reporting date (avoiding right-censoring), the last 14 days (`2026-12-26` to `2027-01-08`) recorded **244** active cases versus **180** in the preceding 14 days (**+64**, **35.6%**; Confirmed: 154 vs 164, Suspected: 90 vs 16).
- **Place (cumulative burden vs. active hotspots):** The district cumulative active (C+S) attack rate is **22.8 (21.3–24.5) per 10,000** (Confirmed: 19.3 (17.8–20.8) per 10,000; population 350,000). Transmission began earliest in **Tesasa** (`2026-07-06`) and spread across all 5 sub-counties. **Surte** leads both cumulative burden (**71.6 (64.8–79.0) per 10,000**; 404 active cases, including 99/125 [79.2%] of all untested suspected cases in **Surte**) and recent 14-day incidence (**18.4 (15.1–22.3) per 10,000**), followed in recent 14-day incidence by **Selteli** (**9.4 (6.5–13.2) per 10,000**, 44.6% of its cases in the last 14 days).
- **Person & censoring-aware clinical severity:** Active cases have a median age of **25.0 years** (IQR 15.0–39.0) with balanced sex distribution (49.6% male, M:F = 0.98 among known sex). Age-specific active attack rates are highest in **15-64** (**30.0 (27.5–32.6)/10k** observed; **33.1/10k** MCAR-adjusted for 9.6% missing age). Overall hospitalisation is **61.6% (58.2–64.9%)** (492/799). Because onset-to-death (median **8.0d**) is much shorter than onset-to-recovery (median **17.0d**, p90 **32.9d**), overall known-outcome CFR (**65.5% (61.5–69.3%)**) is upward-biased. The **uncensored cohort CFR** (onset ≤ `2026-12-06`, ≥33 days follow-up) is **59.6% (53.8–65.1%)** (171/287 resolved; naive lower bound across all active cases: **46.4% (43.0–49.9%)**).

### Key Summary Indicators (`outputs/tables/table1_overview_summary.csv`)

| Domain | Indicator | Estimate | 95% CI / Spread | Notes |
|---|---|---|---|---|
| Data | Data cutoff date (inferred max date) | 2027-01-08 |  | Deduplicated from 1801 raw rows (41 exact + 43 missing-ID near-dups removed) |
| Case counts | Total validated alerts (deduplicated) | 1717 |  | Confirmed + Suspected + Not a case |
| Case counts | Active cases (Confirmed + Suspected, C+S) | 799 |  | Confirmed=674, Suspected=125 |
| Case counts | Ruled out (Not a case) | 918 |  | Retained as surveillance comparator only |
| Surveillance | Test positivity (Confirmed / [Confirmed + Not a case]) | 42.3% | 42.3% (39.9–44.8%) | 674/1592 tested (92.7% of validated alerts tested) |
| Time | First to last active symptom onset | 2026-07-06 to 2027-01-08 |  | Active with onset: 718/799 (89.9%) |
| Time | Empirical right-censoring window (p90 onset->reporting) | 16 days |  | Onset->reporting median 5.0d (IQR 2.0–9.0d); shaded from 2026-12-24 |
| Time | Recent 14d vs preceding 14d active reports | 244 vs 180 |  | Change: +64 (35.6%); 2026-12-26..2027-01-08 vs 2026-12-12..2026-12-25 |
| Place | District cumulative Confirmed AR (per 10,000) | 19.3 | 19.3 (17.8–20.8) | Population = 350,000 |
| Place | District cumulative Active (C+S) AR (per 10,000) | 22.8 | 22.8 (21.3–24.5) | Population = 350,000 |
| Place | District recent 14d Active incidence (per 10,000) | 7.0 | 7.0 (6.1–7.9) | By reporting date |
| Person | Active cases median age (years) | 25.0 | IQR 15.0–39.0 | Range 1–90; missing age n=77 (9.6%) |
| Person | Active cases sex distribution (known sex) | 49.6% M / 50.4% F | M:F = 0.98 | M=353, F=359, missing=87 |
| Severity | Hospitalisation proportion (Active C+S) | 61.6% | 61.6% (58.2–64.9%) | 492/799; 48 hospitalised lack date_admission |
| Severity | Naive CFR (Active C+S; lower bound) | 46.4% | 46.4% (43.0–49.9%) | 371/799; pending/missing outcome=233 (29.2%) |
| Severity | Known-outcome CFR (Active C+S; upper-biased) | 65.5% | 65.5% (61.5–69.3%) | 371/566 resolved outcomes |
| Severity | Uncensored-cohort CFR (onset <= 2026-12-06) | 59.6% | 59.6% (53.8–65.1%) | 171/287 resolved (n=328, pending=41, naive=52.1%) |

## 1. Pre-Analysis Data Quality Audit & Case Definitions

Full audit outputs are recorded in [`outputs/tables/table0_data_quality_audit.csv`](tables/table0_data_quality_audit.csv). Personal names (`case_name`) are treated strictly as PII and are excluded from all outputs.

- **Deduplication:** Starting from **1,801** raw rows, **41** exact duplicates and **43** near-duplicates (identical across all non-ID fields with one missing `id`; non-null `id` retained) were removed, leaving **1,717** unique records (0 conflicting-ID duplicates, 0 remaining duplicate non-null IDs, 0 duplicate non-null names).
- **Date chronology & bounds:** Zero chronological violations across all tested date pairs (`onset_le_reporting`: 0/1418, `reporting_le_test`: 0/1455, `onset_le_admission`: 0/554, `onset_le_outcome`: 0/1196, `admission_le_outcome`: 0/479, `first_contact_le_last_contact`: 0/258, `first_contact_le_onset`: 0/258), **0** dates after cutoff (`2027-01-08`), and **0** negative ages.
- **Outcome & hospitalisation field discrepancies (Active C+S):** **54** active cases have an `outcome` recorded with a blank `date_outcome`, **58** have a `date_outcome` recorded with a blank `outcome` (counted as pending/missing outcome in CFR denominators; all records: 153 and 131), and **48** hospitalised active cases lack `date_admission` (60 across all records; 0 have `date_admission` without `hospital`).
- **Denominator alignment:** Sub-county keys align 1:1 across Linelist, `Population`, and `areas.geojson` (unmatched vs Population: 0; vs GeoJSON: 0; population total mismatches: 0). The census `Population` table provides `0-4, 5-14, 15-64, 65+` age bands by sub-county but **does not include sex**; therefore sex-specific attack rates are intentionally not computed.

### Case Definitions Applied
- **Confirmed case (`n = 674`):** Validated alert testing positive.
- **Suspected case (`n = 125`):** Validated alert not yet tested / pending laboratory confirmation.
- **Active cases (`C+S`, `n = 799`):** Confirmed + Suspected cases combined, used as the primary epidemiological burden denominator due to substantial laboratory backlog.
- **Ruled out (`Not a case`, `n = 918`):** Validated alert testing negative; excluded from all case counts and attack rates and retained only for test positivity (`Confirmed / [Confirmed + Not a case]`) and surveillance trend comparison.

### Missingness Profile Among Active Cases (C+S) by Sub-County and Sex

| Stratum | N | Missing onset | Missing reporting | Missing age | Missing sex | Missing outcome | Missing date_outcome | Missing date_admission |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Overall Active (C+S)** | 799 | 81 (10.1%) | 68 (8.5%) | 77 (9.6%) | 87 (10.9%) | 233 (29.2%) | 229 (28.7%) | 355 (44.4%) |
| Tesasa | 117 | 11 (9.4%) | 7 (6.0%) | 10 (8.5%) | 16 (13.7%) | 37 (31.6%) | 35 (29.9%) | 54 (46.2%) |
| Surte | 404 | 47 (11.6%) | 44 (10.9%) | 41 (10.1%) | 37 (9.2%) | 89 (22.0%) | 94 (23.3%) | 178 (44.1%) |
| Lova | 113 | 12 (10.6%) | 6 (5.3%) | 12 (10.6%) | 19 (16.8%) | 33 (29.2%) | 32 (28.3%) | 39 (34.5%) |
| Selteli | 81 | 7 (8.6%) | 7 (8.6%) | 6 (7.4%) | 8 (9.9%) | 38 (46.9%) | 39 (48.1%) | 41 (50.6%) |
| Bartebar | 84 | 4 (4.8%) | 4 (4.8%) | 8 (9.5%) | 7 (8.3%) | 36 (42.9%) | 29 (34.5%) | 43 (51.2%) |
| Male | 353 | 35 (9.9%) | 33 (9.3%) | 23 (6.5%) | 0 (0.0%) | 97 (27.5%) | 115 (32.6%) | 163 (46.2%) |
| Female | 359 | 41 (11.4%) | 25 (7.0%) | 44 (12.3%) | 0 (0.0%) | 103 (28.7%) | 91 (25.3%) | 156 (43.5%) |
| Missing sex | 87 | 5 (5.7%) | 10 (11.5%) | 10 (11.5%) | 87 (100.0%) | 33 (37.9%) | 23 (26.4%) | 36 (41.4%) |

Missingness for `date_onset`, `date_reporting`, `age`, and `sex` is broadly uniform (~7–14%) across sub-counties and between sexes (missing age ranges from 7.4% to 10.6% across sub-counties, and 6.5% in males vs 12.3% in females), supporting approximate MCAR for demographic missingness. By contrast, missing `outcome` varies markedly by sub-county, driven by differences in outbreak start dates and ongoing right-censoring of recent cases.

## 2. Time Analysis (Right-Truncation-Aware)

See [`outputs/figures/fig1_time_epicurves.svg`](figures/fig1_time_epicurves.svg), [`outputs/tables/table2_epicurve_weekly.csv`](tables/table2_epicurve_weekly.csv), [`outputs/tables/table2b_epicurve_daily_recent.csv`](tables/table2b_epicurve_daily_recent.csv), and [`outputs/tables/table5_delays_and_cfr_cohorts.csv`](tables/table5_delays_and_cfr_cohorts.csv).

![Epidemic Curves by Time](figures/fig1_time_epicurves.svg)

- **Epidemic trajectory & partial final week:** The outbreak persisted at low levels from ISO week `2026-W26` before accelerating steeply in November–December 2026. The final ISO week `2027-W01` is **incomplete**, covering only **5 of 7 days** (`2027-01-04` through `2027-01-08`).
- **Right-censoring diagnosis:** Among active cases with both dates (`n = 658`), onset-to-reporting delay has median **5.0 days** (IQR 2.0–9.0, p90 **16.0 days**). Accordingly, the last **16 days** (`2026-12-24` to `2027-01-08`) are shaded on onset-date curves. Pairing Panel A (onset) with Panel B (reporting) demonstrates that the sharp apparent downturn at the tail of the onset curve is largely a right-censoring artifact while reporting volume remains elevated.
- **Recent 14-day momentum (reporting date):** Comparing `2026-12-26`–`2027-01-08` against `2026-12-12`–`2026-12-25`: active C+S reports changed from **180** to **244** (**+64**, **35.6%**); Confirmed cases moved from **164** to **154** (-10), while Suspected (untested) cases rose from **16** to **90** (+74), reflecting an accumulating testing backlog; `Not a case` reports moved from **56** to **56**.
- **Missing-onset sensitivity check:** **81/799** (10.1%) active cases lack `date_onset`. Among those with a reporting date (`n = 73`), **27** (37.0%) were reported in the last 14 days, closely matching the **33.0%** (217/658) recent share among cases with known onset — indicating that excluding missing-onset records does not materially distort recent trend direction.

### Clinical & Surveillance Delay Distributions (Days)

| Interval | Group | n | Median | IQR (Q1–Q3) | p90 | Mean | Range |
|---|---|---:|---:|---|---:|---:|---|
| `onset_to_reporting` | Active (C+S) | 658 | 5.0 | 2.0–9.0 (7.0) | 16.0 | 6.6 | 0–38 |
| `reporting_to_test` | Confirmed | 619 | 1.0 | 1.0–2.0 (1.0) | 4.0 | 1.8 | 0–16 |
| `reporting_to_test` | Not a case | 836 | 1.0 | 0.0–2.0 (2.0) | 2.0 | 1.1 | 0–9 |
| `onset_to_admission` | Active (C+S) | 407 | 4.0 | 2.0–5.0 (3.0) | 6.0 | 3.8 | 0–10 |
| `onset_to_death` | Active (C+S) died | 308 | 8.0 | 5.0–10.0 (5.0) | 13.0 | 8.1 | 1–23 |
| `onset_to_recovery` | Active (C+S) recovered | 152 | 17.0 | 11.0–25.0 (14.0) | 32.9 | 19.4 | 4–67 |
| `admission_to_death` | Active (C+S) died | 250 | 4.0 | 2.0–7.0 (5.0) | 9.1 | 4.4 | 0–18 |
| `admission_to_recovery` | Active (C+S) recovered | 70 | 12.0 | 6.0–20.5 (14.5) | 26.2 | 14.3 | 1–48 |

### Pre- vs. Post-Intervention Onset-to-Reporting Delay (`Contact tracing & isolation started`, `2026-12-02`)

| Cohort | Definition | n | Median (d) | IQR (Q1–Q3) | Mean (d) | Interpretation |
|---|---|---:|---:|---|---:|---|
| `pre_event_onset_cohort` | Onset < 2026-12-02 | 249 | 6.0 | 3.0–12.0 | 8.7 | Unbiased baseline onset cohort |
| `post_event_onset_cohort_adjusted` | 2026-12-02 <= Onset <= 2026-12-23 | 244 | 5.0 | 2.0–11.0 | 6.9 | Right-truncation-adjusted (excludes last 16d onsets) |
| `post_event_onset_cohort_unadjusted_BIASED` | Onset >= 2026-12-02 (through cutoff) | 409 | 4.0 | 0.0–7.0 | 5.3 | WARNING: Artificially downward-biased by right-truncation |
| `pre_event_reporting_cohort` | Reporting < 2026-12-02 | 185 | 5.0 | 3.0–9.0 | 6.7 | Reporting-date comparator (pre-event) |
| `post_event_reporting_cohort` | Reporting >= 2026-12-02 | 473 | 4.0 | 1.0–10.0 | 6.5 | Reporting-date comparator (post-event) |

Using a right-truncation-free post-event onset cohort (restricting to onsets with ≥16 days follow-up), median onset-to-reporting delay shifted modestly from **6.0 days** (mean 8.7d) pre-event to **5.0 days** (mean 6.9d) post-event — noticeably smaller than the biased unadjusted comparison (4.0d median, 5.3d mean). In the complementary reporting-date cohort comparison, median delay moved from **5.0d** (mean 6.7d) to **4.0d** (mean 6.5d).

## 3. Place Analysis (Cumulative vs. Recent Incidence & Spatial Spread)

See [`outputs/figures/fig2_place_map_and_incidence.svg`](figures/fig2_place_map_and_incidence.svg) and [`outputs/tables/table3_place_summary.csv`](tables/table3_place_summary.csv).

![Spatial Burden and Sub-County Incidence Trajectories](figures/fig2_place_map_and_incidence.svg)

| Sub-County (Order by 1st Onset) | 1st–Last Onset | Pop (Density/km²) | C / S / C+S (NaC) | % Tested & Positivity (95% CI) | Cum. C+S AR /10k (95% CI) | Age-Std AR /10k (MCAR) | Recent 14d Inc /10k (95% CI) | % Cases in Last 14d | Med O→R Delay |
|---|---|---:|---|---:|---:|---:|---:|---:|---:|
| Tesasa | 2026-07-06 to 2027-01-06 | 102,600 (158) | 112 / 5 / **117** (292) | 98.8% tested; 27.7% (23.6–32.3%) | 11.4 (9.4–13.7) | 11.4 | 3.1 (2.1–4.4) | 29.1% (32) | 4.0d |
| Surte | 2026-08-14 to 2027-01-08 | 56,400 (60) | 305 / 99 / **404** (129) | 81.4% tested; 70.3% (65.8–74.4%) | 71.6 (64.8–79.0) | 71.6 | 18.4 (15.1–22.3) | 28.9% (104) | 5.0d |
| Lova | 2026-08-20 to 2027-01-08 | 87,900 (130) | 108 / 5 / **113** (234) | 98.6% tested; 31.6% (26.9–36.7%) | 12.9 (10.6–15.5) | 12.9 | 4.4 (3.2–6.1) | 36.4% (39) | 4.0d |
| Selteli | 2026-11-10 to 2027-01-07 | 35,000 (61) | 75 / 6 / **81** (111) | 96.9% tested; 40.3% (33.5–47.5%) | 23.1 (18.4–28.8) | 23.1 | 9.4 (6.5–13.2) | 44.6% (33) | 4.0d |
| Bartebar | 2026-11-17 to 2027-01-08 | 68,100 (140) | 74 / 10 / **84** (152) | 95.8% tested; 32.7% (27.0–39.1%) | 12.3 (9.8–15.3) | 12.3 | 5.3 (3.7–7.3) | 45.0% (36) | 4.5d |
| **District Total** | 2026-07-06 to 2027-01-08 | 350,000 (105) | 674 / 125 / **799** (918) | 92.7% tested; 42.3% (39.9–44.8%) | 22.8 (21.3–24.5) | 22.8 | 7.0 (6.1–7.9) | 33.4% (244) | 5.0d |

- **Spatial spread sequence:** First active symptom onsets progressed from **Tesasa** (`2026-07-06`) → **Surte** (`2026-08-14`) → **Lova** (`2026-08-20`) → **Selteli** (`2026-11-10`) → **Bartebar** (`2026-11-17`).
- **Age-standardisation check:** Across all 5 sub-counties, census age-group proportions differ by at most **0.00 percentage points**. Consequently, direct age-standardised active attack rates (MCAR-scaled for missing age; known-age unscaled rates also in `table3_place_summary.csv`) are virtually identical to crude rates, confirming that demographic age structure does not explain inter-area burden differences.
- **Active hotspots vs. historical burden & testing backlog:** **Surte** dominates both cumulative active attack rate (71.6/10k) and laboratory backlog (99/125 suspected cases in Surte; only 81.4% of validated alerts tested, with 70.3% positivity). Meanwhile, newer-affected sub-counties show high proportions of their cases reported in the last 14 days (e.g., Surte: 28.9% [18.4/10k], Selteli: 44.6% [9.4/10k], Bartebar: 45.0% [5.3/10k], Lova: 36.4% [4.4/10k], Tesasa: 29.1% [3.1/10k]), demonstrating that transmission is actively expanding beyond the earliest epicentre.

## 4. Person & Clinical Severity Analysis (Censoring-Aware)

See [`outputs/figures/fig3_person_demographics_severity.svg`](figures/fig3_person_demographics_severity.svg), [`outputs/tables/table4_person_age_rates_severity.csv`](tables/table4_person_age_rates_severity.csv), [`outputs/tables/table4b_age_sex_pyramid.csv`](tables/table4b_age_sex_pyramid.csv), and [`outputs/tables/table5_delays_and_cfr_cohorts.csv`](tables/table5_delays_and_cfr_cohorts.csv).

![Person Demographics, Age Attack Rates, and Censoring-Aware CFR](figures/fig3_person_demographics_severity.svg)

### Age & Sex Summary by Case Classification

| Group | N | Age Median (IQR) | Age Mean (Range) | Missing Age | Male / Female (Known Sex) | M:F Ratio | Missing Sex |
|---|---:|---|---|---:|---|---:|---:|
| Confirmed | 674 | 25.0 (15.0–39.0) | 27.8 (1–89) | 67 (9.9%) | 284 (47.7%) / 311 (52.3%) | 0.91 | 79 (11.7%) |
| Suspected | 125 | 26.0 (17.0–41.0) | 29.1 (1–90) | 10 (8.0%) | 69 (59.0%) / 48 (41.0%) | 1.44 | 8 (6.4%) |
| Active (C+S) | 799 | 25.0 (15.0–39.0) | 28.0 (1–90) | 77 (9.6%) | 353 (49.6%) / 359 (50.4%) | 0.98 | 87 (10.9%) |
| Not a case | 918 | 18.0 (9.0–33.0) | 22.9 (1–89) | 105 (11.4%) | 423 (50.4%) / 416 (49.6%) | 1.02 | 79 (8.6%) |

The age–sex pyramid (`fig3` Panel A) plots **645** active cases with both age and sex recorded, excluding **154** active cases (**67** missing age only, **77** missing sex only, **10** missing both).

### Age-Specific Attack Rates (with Missing-Age Bias Sensitivity) & Clinical Severity

**Missing-age downward bias warning:** **77/799** (9.6%) active cases lack recorded age, which biases observed age-specific attack rates downward by ~9.6%. Under an MCAR assumption, proportional allocation scales each observed age-band rate by **1.107×**.

| Age Group | Pop | C+S (C / S) | Observed C+S AR /10k (95% CI) | MCAR-Adj AR /10k | Hospitalised (95% CI) | Pending/Missing Outcome | Naive CFR (95% CI) | Known-Outcome CFR (95% CI) | Uncensored Cohort CFR (95% CI) |
|---|---:|---|---:|---:|---:|---:|---:|---:|---:|
| 0-4 | 53,465 | 61 (53/8) | 11.4 (8.7–14.7) | 12.6 | 34 (55.7%; 43.3–67.5%) | 25 (41.0%) | 36.1% (25.2–48.6%) | 61.1% (44.9–75.2%) | 61.5% (35.5–82.3%) [n=13] |
| 5-14 | 101,021 | 108 (93/15) | 10.7 (8.8–12.9) | 11.8 | 61 (56.5%; 47.1–65.4%) | 40 (37.0%) | 38.9% (30.2–48.3%) | 61.8% (49.9–72.4%) | 60.0% (44.6–73.7%) [n=40] |
| 15-64 | 177,601 | 532 (442/90) | 30.0 (27.5–32.6) | 33.1 | 332 (62.4%; 58.2–66.4%) | 138 (25.9%) | 49.1% (44.8–53.3%) | 66.2% (61.4–70.7%) | 59.4% (52.5–65.9%) [n=202] |
| 65+ | 17,913 | 21 (19/2) | 11.7 (7.3–17.9) | 13.0 | 13 (61.9%; 40.9–79.2%) | 8 (38.1%) | 33.3% (17.2–54.6%) | 53.8% (29.1–76.8%) | NA [<10 res; n=5] |
| Missing age | — | 77 (67/10) | NA | — | 52 (67.5%; 56.5–76.9%) | 22 (28.6%) | 50.6% (39.7–61.5%) | 70.9% (57.9–81.2%) | 63.0% (44.2–78.5%) [n=27] |
| Overall (All Active) | 350,000 | 799 (674/125) | 22.8 (21.3–24.5) | 22.8 | 492 (61.6%; 58.2–64.9%) | 233 (29.2%) | 46.4% (43.0–49.9%) | 65.5% (61.5–69.3%) | 59.6% (53.8–65.1%) [n=287] |

- **Hospitalisation:** **492/799** active cases (**61.6% (58.2–64.9%)**) were hospitalised (`hospital` or `date_admission` recorded); **48** of these hospitalised active cases lack `date_admission`.
- **Censoring-aware CFR interpretation:** In the recent cohort (onset > `2026-12-06`, `n = 390`), **42.8%** of outcomes are still pending/missing, inflating the known-outcome CFR to **75.3%** (168/223). Restricting to the **uncensored cohort** (onset ≤ `2026-12-06`, `n = 328`, pending/missing 12.5%) yields a far less biased CFR of **59.6% (53.8–65.1%)** (naive lower bound within uncensored cohort: 52.1%; Confirmed-only uncensored cohort CFR: 61.5% (55.7–67.0%)).
- **Caution on inter-area CFR comparisons:** Crude known-outcome CFRs across sub-counties **must not** be compared directly because sub-counties entered the outbreak at very different dates and carry markedly different pending-outcome proportions (ranging from 22.0% to 46.9% pending/missing outcome; see `table3_place_summary.csv` and `table5_delays_and_cfr_cohorts.csv`).

## 5. Methodological Assumptions, Limitations & Human Review

- **Ascertainment & surveillance bias:** All attack rates reflect *ascertained* (investigated and validated) cases only. Differential alert investigation and laboratory testing capacity across sub-counties (notably the large untested suspected backlog and high test positivity in Surte) can distort apparent attack rates and test positivity.
- **Outcome censoring & missingness assumptions:** Even in the uncensored cohort (onset ≤ `2026-12-06`), **41** (12.5%) cases lack a recorded outcome (including active records with `date_outcome` populated but blank `outcome`); the uncensored cohort CFR assumes missing outcomes are not strongly selective for death or survival.
- **MCAR assumption for missing age:** Proportional-allocation sensitivity attack rates assume age is missing completely at random across age bands.
- **Scope boundaries:** Per descriptive epidemiology scope, raw ETL, full alert-investigation cascade evaluation, contact-tracing coverage/performance, serosurvey ascertainment modelling, hospital bed-occupancy modelling, and transmission (`Rt`)/forecasting models are deferred to dedicated analyses.
- **Human epidemiologist review required before operational distribution:**
  1. Verify deduplication rules (especially the 43 missing-ID near-duplicate resolutions) and alignment of case classifications with Ministry of Health definitions.
  2. Confirm that the empirical right-censoring window (16 days) and uncensored CFR follow-up threshold (33 days) reflect current field reporting and clinical discharge lags.
  3. Review whether rising recent 14-day incidence in newly affected sub-counties reflects genuine transmission surges versus expanded surveillance/testing, and visually inspect all figures before briefing decision-makers.
