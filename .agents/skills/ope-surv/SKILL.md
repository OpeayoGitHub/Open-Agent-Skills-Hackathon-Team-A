---
name: ope-surv
description: Evaluates outbreak surveillance system performance from processed surveillance tables (Alerts, Linelist, Contacts, and optional Serosurvey and Population data). Measures alert-to-case cascade completeness, reporting/data quality with conditional missingness and MAR checks, censoring-aware detection/reporting/laboratory timeliness and backlogs, contact-tracing coverage and attrition (disaggregating documented tracing from status-only records), and lag-matched serosurvey case ascertainment with 95% confidence intervals. Use when asked to evaluate surveillance system performance, timeliness and completeness of case detection, reporting, testing, laboratory bottlenecks, contact tracing, or under-ascertainment. Do not use for Time–Place–Person descriptive epidemiology alone, raw data cleaning/ETL, hospital bed-occupancy modelling, or epidemic forecasting.
---

# Outbreak Surveillance Performance Evaluation (`ope-surv`)

## Scope
This skill evaluates **how well an outbreak surveillance system is performing**, covering timeliness and completeness of case detection, reporting, laboratory testing, contact tracing, and case ascertainment.

- **In scope:** Cross-sheet data-quality & linkage audit, alert-to-line-list cascade, reporting/item completeness, censoring-aware detection/reporting/testing timeliness, pre-reporting hospitalisation and post-mortem reporting, laboratory capacity & backlogs, contact-tracing reach/attrition/timeliness, and serosurvey-based ascertainment completeness with 95% confidence intervals.
- **Out of scope (defer to sibling skills):** Raw data cleaning/ETL, Time–Place–Person burden/choropleth profiling (`ope-epi`), hospital bed-occupancy/capacity modelling (`Hospitals` bed load), and transmission/forecast modelling (`Rt`).

## Inputs
- **Required:**
  - Processed outbreak dataset (`.xlsx`, `.csv`, or `.parquet`) containing at minimum a **line list** (`case_type`, `sub_county`, `date_onset`, `date_reporting`, `date_test`, `date_admission`, `outcome`, `date_outcome`) and, where available, **aggregate alerts** (`Alerts`), **contact tracing** (`Contacts`), **serosurvey** (`Serosurvey`), **population denominators** (`Population`), and a **data dictionary**.
- **Optional:**
  - Known intervention / response escalation date (e.g., launch of contact tracing) and serosurvey assay sensitivity/specificity (read from data dictionary or prompt; never invent values).

## Tools and resources
- **Check the runtime environment first** before choosing a stack:
  - **Preferred Python stack:** `pandas`, `openpyxl`, `matplotlib`, `scipy`.
  - **Preferred R stack:** `tidyverse`, `readxl`, `ggplot2`, `lubridate`, `janitor`.
  - **Zero-dependency fallback (if data packages are unavailable):** Python standard library (`zipfile` + `xml.etree.ElementTree` supporting **both** `sharedStrings` and `inlineStr` and all standard/custom Excel date `numFmtId`s, `csv`, `json`, `math`, clean SVG output).
- Use **relative paths only** in all scripts. Derive all cutoff dates, geographic unit names, axis ceilings, and thresholds dynamically from the data — never hardcode scenario-specific constants.

## Instructions

### 1. Discover inputs and run cross-sheet audit & linkage checks
1. Inspect all available sheets/files and read the data dictionary before writing analysis code. Infer the **data cutoff date** from metadata or maximum observed date.
2. **Audit and deduplicate across every relevant table:**
   - **Line list:** Detect and remove exact duplicates and missing-ID near-duplicates (retaining non-null ID records); flag any conflicting-ID duplicates. Validate date chronology (`onset <= reporting`, `reporting <= test`, `onset <= admission`, `onset <= outcome`, `admission <= outcome`).
   - **Alerts, Contacts, Serosurvey:** Check for duplicate rows, date bounds, and chronological anomalies — explicitly check `Contacts` for `date_traced < date_first_contact` and `date_traced < index_date_reporting`. Report both raw and clean non-negative (`>= 0d`) tracing intervals when anomalies exist.
   - **Conditional missingness & MAR audit:** Compute missingness for core line-list fields overall and by geographic unit. Use **conditional denominators** for conditionally applicable fields (`date_admission` among **hospitalised** cases only; `date_outcome` among **resolved outcomes** only; `date_traced` among `under_followup` and `status=='case'` contacts). Quantify cross-field discordances (e.g., `date_outcome` present with blank `outcome`, and `outcome` present with blank `date_outcome`). Test demographic/date missingness across areas (chi-square `p < 0.05` or max/min ratio `>= 1.5x`) and flag non-random (MAR) patterns.
   - **Linkage integrity:** Quantify cross-table join loss (e.g., contacts or serosurvey participants failing name/ID linkage to `Linelist` due to missing `case_name`/ID).
3. **Stop-and-report conditions:** Stop and inform the user if required line-list/alert tables are missing, if fewer than 10 active cases exist, or if unresolved conflicting-ID duplicates or widespread chronological inversions (`> 5%` of line-list rows) prevent valid evaluation.
4. **Privacy rule:** Treat all personal names (`case_name`, `from`, `to`, `contact_name`, `named_by`) strictly as PII even if fictional. Never print personal names in tables, figures, JSON, or reports.

### 2. Alert cascade & reporting completeness
1. For each geographic unit and overall (plus by time period / pre- vs. post-intervention if an event date exists), compute with **95% Wilson CIs**:
   - Alert investigation completeness (`Investigated / Alerts`)
   - Validation yield (`Validated / Investigated`)
   - **Validated-alert to line-list capture** (`Linelist records / Alerts.Validated`) — separate recent entry-lag near cutoff (e.g., excluding final 14 days) from persistent structural under-capture
   - Laboratory testing completeness (`Tested / Linelist records`) and test positivity (`Confirmed / [Confirmed + Not a case]`).
2. When population denominators exist, compute annualised **alert rate** and **discarded non-case alert rate** per 100,000 person-years to assess baseline surveillance sensitivity across areas.

### 3. Timeliness of detection, reporting & laboratory testing (censoring-aware)
1. Summarise key intervals (`onset -> reporting`, `reporting -> test`, `onset -> test`, `reporting -> admission`, `reporting -> death`) with `n`, median, IQR, p90, mean, range, and `%` within operational benchmarks (`<=2d`, `<=3d`, `>7d`) with **95% Wilson CIs** — stratified by case classification, geographic unit, and period.
2. **Pre-reporting clinical deterioration (key operational indicators):**
   - Compute `%` of hospitalised active cases admitted **before** surveillance reporting (`date_admission < date_reporting`) with 95% Wilson CI.
   - Compute `%` of active deaths reported **on or after** the day of death (`date_reporting >= date_outcome`) and strictly **post-mortem** (`>`) with 95% Wilson CIs, overall, by area, and pre- vs. post-intervention.
3. **Bias-free pre- vs. post-intervention delay comparison:**
   - Never compare raw post-event onsets through cutoff against pre-event onsets (right-truncation artificially lowers recent delays). Pair an **uncensored post-event onset cohort** (`event_date <= onset <= cutoff - max(14d, p90_delay)`) with a **reporting-date cohort** comparator and a non-parametric test (e.g., Mann–Whitney).
4. **Censoring-aware laboratory turnaround & backlog (mandatory when untested cases exist):**
   - Evaluating `reporting -> test` *only among tested alerts* severely understates turnaround where backlogs exist. Always report all four together by geographic unit:
     1. Tested-only turnaround (`median`, `IQR`, `p90`, pre- vs. post-intervention)
     2. **Untested backlog profile** (`n` suspected/untested, share of total backlog, oldest pending report date, median and max wait time `cutoff - date_reporting`)
     3. **Censoring-free timely-testing rate:** `%` tested within `<=3 days` (and `%` still untested) among **all** validated alerts reported at least 3 days before cutoff (`date_reporting <= cutoff - 3d`), with **95% Wilson CIs**
     4. Weekly laboratory throughput (`tests/week`) contrasted against incoming validated alert demand (`alerts/week`) to expose capacity ceilings.
5. **Contact-tracing effect on detection speed:** Compare `onset -> reporting` across **documented traced contacts** (`date_traced` populated), **listed-but-untraced contacts**, and **unlinked community cases**.

### 4. Contact-tracing performance (disaggregated & right-truncation-aware)
1. **Elicitation:** Report `%` of named active cases eliciting `>=1` contact (Confirmed vs. Suspected) and contacts per case (median, IQR, mean) by area.
2. **Settled post-intervention cohort:** Identify the right-censored tail (index cases reported in the final ~5–7 days where `unknown` status spikes) and evaluate reach on the **settled cohort** alongside all post-intervention contacts.
3. **Do not conflate status-only records with documented tracing:** Never pool `under_followup` + all `status=='case'` into a single undifferentiated "reached" figure without checking `date_traced`. Explicitly disaggregate settled contacts into mutually exclusive categories (with **95% Wilson CIs** on key rates):
   - **Documented traced (`date_traced` populated):** split into `under_followup (traced)` and `case (traced)`
   - **`under_followup` without `date_traced`** (documentation gap)
   - **`case` without `date_traced`** (secondary case not documented as traced)
   - **`lost_to_followup`**
   - **`unknown` / pending**
4. **Tracing timeliness & epidemiological coverage:**
   - Report tracing turnaround (`date_traced - index_date_reporting`) both raw and **clean non-negative (`>=0d`)**, explicitly quantifying anomalous negative intervals and investigating their cause (e.g., index cases who were themselves previously traced contacts).
   - Among traced secondary cases with onset dates, compute quarantine lead time (`secondary_onset - date_traced`) and `%` quarantined on or before symptom onset (with 95% CI).
   - Compute epidemiological case coverage: `%` of post-intervention named active cases who were (a) previously listed contacts and (b) **documented traced** contacts, by area (with 95% CIs).

### 5. Serosurvey-based ascertainment completeness (when serosurvey exists)
1. **Diagnose seroconversion lag first:** Check seropositivity among known Confirmed cases by `date_sampled - date_onset` (`<14d` vs. `>=14d`, verifying against stated assay sensitivity) and among non-case contacts (`was_case == 0`) by `date_sampled - date_last_contact` (`<21d` vs. `>=21d`).
2. **Rogan–Gladen adjustment with uncertainty:** Compute apparent and Rogan–Gladen adjusted seroprevalence (`(p_app + Sp - 1) / (Se + Sp - 1)`, clipped to `[0, 1]`) with **95% CIs** (propagated binomial/Wilson or nonparametric bootstrap).
3. **Cohort-matched ascertainment (no mixed denominators):**
   - Never divide full-sample `was_case=1` across *all* lags by a `>=21d`-lag non-case seroprevalence applied to all non-cases without also computing the **strictly lag-matched cohort**!
   - Compute contact ascertainment (`notified_cases / [notified_cases + est_undetected_infections]`) with **95% bootstrap CIs** on:
     1. **Primary — Lag-matched mature cohort** (restricting *both* `was_case=1` and `was_case=0` contacts to `date_sampled - date_last_contact >= 21 days`, reporting exact `n_case` and `n_noncase`), AND
     2. **Sensitivity — Full serosurvey sample** (all lags, explicitly noting downward bias in undetected infections from pre-seroconversion sampling).
   - Disaggregate `was_case=1` serosurveyed contacts by line-list classification (`Confirmed`, `Suspected`, `Not linked to Linelist`). Flag small-sample strata (`n_noncase < 30`) where CIs are wide, and explicitly state that contact-cohort ascertainment is an **upper bound** on community-wide ascertainment.

### 6. Reproducible script, programmatic report & mandatory visual QA
1. Write a clean, parameterized analysis script in `scripts/evaluate_surveillance.py` (or `.R`) using relative paths only.
2. **Zero hand-transcribed numbers:** The script must generate **all** CSV tables, structured metrics JSON (if desired), **all** figures, **and** `outputs/surveillance_evaluation_report.md` programmatically from the same computed metrics so prose and tables can never contradict each other.
3. Run the script end-to-end and fix any errors. **Mandatory visual/layout verification:**
   - For **SVG** outputs, run a programmatic bounding-box overlap check across all `<text>` elements and adjust layout until **zero text overlaps** remain.
   - For **PNG** outputs (`matplotlib`/`ggplot2`), visually inspect every rendered figure and fix any clipping or text collisions.
   - Use colourblind-safe palettes and clear titles, subtitles, sample sizes (`N`), and cutoff dates.

## Outputs
Save all deliverables relative to the project root:
- `scripts/evaluate_surveillance.py` (or `.R`) — reproducible, parameterized evaluation pipeline.
- `outputs/tables/`:
  - `table0_audit_linkage_missingness.csv` — deduplication, cross-sheet anomalies (incl. negative tracing dates), conditional missingness, MAR flags, and cross-table linkage loss.
  - `table1_surveillance_cascade_area.csv` — alert rates, investigation %, validation yield, line-list capture % (overall & lag-adjusted), testing %, positivity %, all with 95% Wilson CIs.
  - `table2_timeliness_and_clinical_detection.csv` — reporting/testing/clinical intervals, pre-reporting hospitalisation %, post-mortem reporting %, bias-free pre/post-intervention delay cohorts, and tracing-status detection speeds (with 95% CIs).
  - `table3_lab_capacity_and_backlog.csv` — tested turnaround, untested backlog wait times, censoring-free `<=3d` timely-testing rate (with 95% CIs), and weekly throughput vs. demand.
  - `table4_contact_tracing_performance.csv` — elicitation, settled vs. all post-intervention contacts disaggregated by `date_traced` vs. status-only, clean vs. raw tracing delays, quarantine-before-onset %, and case coverage (with 95% CIs).
  - `table5_serosurvey_ascertainment.csv` — seroconversion lag check, Rogan–Gladen seroprevalence, and lag-matched + full-sample contact ascertainment with 95% bootstrap CIs (when serosurvey exists).
- `outputs/figures/` (PNG at >=200 DPI or clean SVG, 0 text overlaps):
  - `fig1_surveillance_cascade.*` — sub-county cascade completeness with 95% CIs.
  - `fig2_timeliness_and_detection.*` — onset-to-reporting by tracing status, pre-reporting hospitalisation, and post-mortem reporting by area.
  - `fig3_lab_bottleneck.*` — weekly lab throughput vs. validated alert demand & censoring-free timely-testing rate / backlog wait times.
  - `fig4_contact_tracing.*` — disaggregated settled contact outcomes (documented traced vs. undated vs. lost) & epidemiological coverage.
  - `fig5_serosurvey_ascertainment.*` — seroconversion lag diagnostic & lag-matched ascertainment by area with 95% CIs (when serosurvey exists).
- `outputs/surveillance_evaluation_report.md` — programmatically generated executive scorecard, domain findings, prioritized operational recommendations, assumptions, and limitations linking all tables and figures.

## Success criteria
1. **Cross-sheet integrity & privacy:** Line-list deduplication, cross-table linkage loss, conditional missingness denominators, MAR flags, and negative `Contacts` tracing dates are all audited in `table0`; zero personal names appear in any output.
2. **Censoring-aware timeliness & lab bottlenecks:** Pre/post-intervention onset-to-reporting uses an uncensored onset cohort + reporting-date comparator; laboratory turnaround pairs tested-only times with untested backlog wait times and a censoring-free `<=3d` testing rate including still-untested alerts.
3. **Uninflated contact-tracing metrics:** Settled cohort excludes the right-censored final days; documented tracing (`date_traced` populated) is strictly separated from undated `under_followup` and untraced `status=='case'` records; clean (`>=0d`) and raw tracing delays are both reported.
4. **Lag-matched ascertainment & full uncertainty:** Every key surveillance rate includes 95% CIs; serosurvey ascertainment diagnoses seroconversion lag, reports a strictly lag-matched (`>=21d`) cohort with 95% bootstrap CIs, flags small samples, and notes the contact-cohort upper-bound caveat.
5. **Reproducibility, visual QA & scope discipline:** Running the script cleanly generates every table, figure (verified to 0 text overlaps), and the Markdown report with exact numerical agreement, zero hardcoded dataset constants, and zero spillover into hospital bed-occupancy modelling or raw ETL.

## Limitations and human review
- **Known limits:** Serosurvey ascertainment reflects *named contacts of notified cases* and therefore overestimates true community-wide ascertainment where alerts go uninvestigated; deterministic name-based joins undercount true links when `case_name` is blank; Rogan–Gladen estimates on small sub-county samples have wide uncertainty; censoring-free lab testing rates still depend on complete entry of validated alerts into the line list.
- **Human epidemiologist review required before sharing with decision-makers:**
  - Audit the root cause of the validated-alert to line-list capture gap and anomalous negative `date_traced` records with field surveillance teams.
  - Verify whether `under_followup` contacts lacking `date_traced` were genuinely quarantined or represent incomplete follow-up documentation.
  - Confirm operational turnaround benchmarks (`<=2d` detection, `<=3d` testing/tracing) against national/WHO response targets and visually verify all figures before briefing.
