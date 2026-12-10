---
name: ope-epi
description: Conducts reproducible Time–Place–Person descriptive epidemiological analysis of an infectious disease outbreak from line-list, population, and optional spatial boundary data. Performs pre-analysis data-quality and missingness audits, right-truncation-aware epidemic curves and delay comparisons, cumulative and recent spatial attack-rate mapping, and censoring-aware demographic and severity (CFR/hospitalisation) analysis with 95% confidence intervals. Use when asked to describe an outbreak by time, place, and person, produce epidemic curves, demographic profiles, or sub-county attack rates. Do not use for raw data cleaning/ETL, deep alert-cascade/contact-tracing/serosurvey evaluations, hospital bed-occupancy modelling, or epidemic forecasting.
---

# Time–Place–Person Descriptive Epidemiology (`ope-epi`)

## Scope
This skill covers **Time–Place–Person descriptive epidemiology** and the **pre-analysis data-readiness checks** required for valid descriptive estimates.

- **In scope:** Line-list deduplication and quality/missingness audit, case definitions, weekly and recent daily epidemic curves, right-truncation diagnosis, onset-to-reporting/clinical delay summaries, cumulative and recent geographic attack rates and maps, age–sex profiles, and censoring-aware clinical severity (hospitalisation and CFR) with 95% confidence intervals.
- **Out of scope (defer to sibling skills):** Raw data cleaning/ETL, full alert-investigation cascades, contact-tracing coverage/performance, serosurvey/ascertainment modelling, hospital bed-occupancy modelling, and transmission modelling (`Rt`/forecasts).

## Inputs
- **Required:**
  - Processed outbreak **line list** (`.xlsx`, `.csv`, or `.parquet`) containing at minimum: record ID (optional if dedupable), case classification (e.g., Confirmed / Suspected / Not a case), symptom onset and/or reporting dates, geographic unit, and demographic/outcome fields (`age`, `sex`, `hospital`/`date_admission`, `outcome`, `date_outcome`).
  - **Data dictionary** (sheet or metadata file, if bundled) to verify column semantics and extract/cutoff date.
- **Optional (use when present):**
  - **Population denominators** by geographic unit and age group (and sex if available) for attack rates and age-standardisation.
  - **Geographic boundaries** (`.geojson`, `.gpkg`, or shapefile) for choropleth mapping.
  - **Known intervention or key event dates** (e.g., start of contact tracing/isolation) from the briefing or prompt.

## Tools and resources
- **Check the runtime environment first** before choosing a stack:
  - **Preferred Python stack:** `pandas`, `openpyxl`, `matplotlib` (plus `geopandas`/`shapely` for maps, `scipy` for CIs).
  - **Preferred R stack:** `tidyverse`, `readxl`, `sf`, `ggplot2`, `lubridate`, `janitor`.
  - **Zero-dependency fallback (if data packages are unavailable):** Python standard library (`zipfile` + `xml.etree.ElementTree` supporting **both** `sharedStrings` and `inlineStr` and all standard/custom Excel date `numFmtId`s, `csv`, `json`, `math`, clean SVG output).
- Use **relative paths only** in all scripts. Never hardcode outbreak names, cutoff dates, geographic unit names, axis ceilings, or colour bin thresholds — derive all of them dynamically from the data.

## Instructions

### 1. Discover data and run pre-analysis quality audit
1. Inspect all relevant inputs and read the data dictionary (if present) before writing analysis code. Infer the **data cutoff / extract date** from metadata or maximum observed date (never hardcode).
2. **Audit and deduplicate the line list** before computing any metric:
   - Check exact duplicates, near-duplicates identical on all fields except a missing ID (retain the non-null ID record), and **conflicting-ID duplicates** (same person/record with different non-null IDs).
   - Validate date chronology (`onset <= reporting`, `reporting <= test`, `onset <= admission`, `onset <= outcome`, `admission <= outcome`) and plausible age/date bounds (no dates after cutoff, no negative ages).
   - Quantify **missingness** for key fields (`date_onset`, `date_reporting`, `age`, `sex`, `sub_county`, `outcome`) **overall and stratified by geographic unit and sex**. Use **conditional denominators** for conditionally applicable fields — report `date_admission` missingness among **hospitalised cases only** (never across all cases, which conflates non-hospitalised patients with missing data), and `date_outcome` missingness among **resolved outcomes** (`outcome` populated).
   - **Test for non-random missingness (MCAR vs. MAR):** For demographic/date fields (`age`, `sex`, `date_onset`, `date_reporting`), compare missingness across geographic units and sexes (e.g., Pearson chi-square test or max/min stratum ratio). Explicitly flag any stratum difference with `p < 0.05` or relative rate `>= 1.5x` as **non-random (MAR)** rather than claiming MCAR.
   - Check for outcome discrepancies (e.g., `date_outcome` present with blank `outcome`, or `outcome` present with blank `date_outcome`).
3. **Stop-and-report conditions:**
   - Stop and inform the user if required files/columns are missing, if fewer than 10 active cases exist (report a concise line-list summary table instead of stratified rates/maps), or if conflicting-ID duplicates or widespread chronological errors (`> 5%` of records) cannot be resolved unambiguously.
4. **Privacy rule:** Treat personal names as PII even if fictional. Never print individual names in reports, tables, or figures.

### 2. Define case groups and denominators explicitly
1. Partition records cleanly into:
   - **Confirmed cases**
   - **Suspected cases** (untested/pending)
   - **Active cases (Confirmed + Suspected, C+S)** — essential whenever lab testing backlogs exist
   - **Ruled out (`Not a case`)** — never include in case counts or attack rates; retain only as an internal background-surveillance / censoring comparator and for test positivity (`Confirmed / [Confirmed + Not a case]`).
2. Verify that geographic names and age-group boundaries align 1:1 between the line list, population table, and boundary file. Flag any unmatched keys or missing demographic denominators (e.g., if census lacks sex breakdown, do not compute sex-specific attack rates).

### 3. Time analysis (right-truncation-aware)
1. **Epidemic curves:**
   - Produce **weekly (ISO week, Monday start)** curves across the full span (including zero-count weeks) stacked by Confirmed vs. Suspected, with `Not a case` overlaid/contrasted if available. In prose, distinguish the **first active-case onset ISO week** (Confirmed/Suspected) from earlier weeks that contain only `Not a case` background alerts.
   - Produce a **daily epidemic curve** for the recent active phase (e.g., last 42 days) with a 7-day rolling mean to show short-term momentum.
   - Pair the **onset-date curve** with a **reporting-date curve** so right-censoring is visually unmistakable.
2. **Explicit right-censoring window & partial weeks:**
   - Estimate the right-censoring window from the empirical **onset-to-reporting delay** (at least the 75th–90th percentile, e.g., last 10–14 days before cutoff). Shade this window on onset-date figures and annotate any partial final ISO week (stating exact days covered).
   - **Missing onset sensitivity check:** Report `n` (`%`) of active cases missing `date_onset` and verify via `date_reporting` whether excluding them materially distorts recent trends.
3. **Recent momentum:** Compare the last complete 14-day window (by reporting date, avoiding censored onset tail) against the preceding 14-day window (absolute change and `%` change).
4. **Timeliness & pre/post-event delay comparisons (bias-free):**
   - Summarise key line-list intervals (`onset -> reporting`, `reporting -> test`, `onset -> admission`, `onset -> death`, `onset -> recovery`, `admission -> death`, `admission -> recovery`) with `n`, median, IQR, mean, and range.
   - If comparing delays **before vs. after an intervention/event date**, **do not** compare all post-event onsets up to the cutoff against pre-event onsets (right-truncation artificially shrinks recent onset delays). Restrict the post-event onset cohort to cases with adequate follow-up (`onset <= cutoff - max(14 days, p90_delay)`) **and** report a reporting-date cohort comparison alongside it.

### 4. Place analysis (cumulative vs. recent & comparable scales)
1. For each geographic unit (plus district/overall total), compute:
   - First and last onset dates (spatial spread sequence)
   - Counts: Confirmed, Suspected, C+S, Not a case, `%` tested, test positivity (`%` with 95% Wilson CI)
   - **Cumulative attack rate** (Confirmed and C+S per 10,000, with **95% Poisson/Wilson CIs**)
   - **Recent 14-day incidence rate** (by reporting date, per 10,000, with 95% CI) and share of cases occurring in the last 14 days — so decision-makers distinguish active hotspots from historical burden
   - Population density (if area is available) and median onset-to-reporting delay.
   - If population denominators exist by `area x age_group`, check whether age structure differs across areas and compute **direct age-standardised attack rates** (using the overall study population as standard) alongside crude rates.
2. **Visualisations:**
   - **Choropleth map** (if boundaries provided): show cumulative attack rate and either a side-by-side recent 14-day incidence map or clear callout annotations. Place area labels at the **visual centre / largest polygon interior** (e.g., `representative_point()` in GeoPandas or bounding-box center of the largest ring — never an unweighted vertex average across multi-polygons) and verify labels do not collide.
   - **Area-stratified epidemic curves (small multiples):** order by first onset date (or peak rate). Plot **incidence rate per 10,000 on a shared y-axis** so areas are directly comparable; if showing raw counts with a free y-axis for an outlier area, explicitly pair or annotate the scale difference prominently.

### 5. Person & clinical severity analysis (censoring-aware)
1. **Age and sex profile:**
   - Report median, IQR, mean, and range of age for Confirmed, Suspected, and `Not a case`; report sex distribution and M:F ratio among known sex (explicitly noting missing sex).
   - Plot an **age–sex pyramid** (5- or 10-year bands where counts allow) of C+S cases, stating the exact number excluded for missing age or sex.
2. **Age-specific attack rates (missingness-transparent):**
   - Compute Confirmed and C+S attack rates per 10,000 with **95% CIs** for the census age bands.
   - Explicitly flag the **downward bias** from missing age (`n_missing_age`, `%`) and report a **proportional-allocation sensitivity rate** (scaling by `1 / (1 - missing_age_prop)` under MCAR). If Step 1 flagged non-random age missingness by sex or area (`p < 0.05` or `>= 1.5x` ratio), explicitly caveat that MCAR scaling is approximate and may under-correct the affected stratum.
3. **Clinical severity (hospitalisation & CFR):**
   - Report **Confirmed** cases as the **primary clinical-severity benchmark** (since untested Suspected cases include a mix of non-cases that can dilute true fatality and hospitalisation), and report **Active (C+S)** alongside it as a sensitivity check when testing backlogs are substantial.
   - Report hospitalisation proportion (`hospital` or `date_admission` present) with 95% Wilson CI, noting `n` (`%`) of hospitalised cases lacking `date_admission`.
   - **Censoring-aware CFR (mandatory during active outbreaks):** Because `onset -> death` is typically much shorter than `onset -> recovery`, known-outcome CFR is upward-biased during epidemic growth. Always compute and present all three for **Confirmed** (primary) and **Active (C+S)** (sensitivity) — overall, by age group, and by area where `n >= 10` resolved:
     1. **Naive CFR** (`deaths / all cases`, lower bound)
     2. **Known-outcome CFR** (`deaths / [deaths + recovered]`, upper-biased under growth)
     3. **Uncensored cohort CFR** (restricting to cases with onset at least `max(21 days, p90 onset-to-recovery)` before cutoff, where outcomes are largely resolved), each with **95% Wilson CIs** and explicit pending/missing outcome counts.
   - Explicitly warn against comparing crude known-outcome CFRs across areas with very different outbreak start dates or pending-outcome proportions.

### 6. Reproducible script, programmatic report & visual check
1. Write a clean, parameterized analysis script in `scripts/` (e.g., `scripts/descriptive_epi.py` or `scripts/descriptive_epi.R`) using relative paths only.
2. **Zero hand-transcribed numbers:** The script must generate **all** CSV tables, **all** figures, **and** the Markdown report (`outputs/descriptive_epi_report.md`) programmatically from the same computed metrics so prose and tables can never drift out of sync.
3. Run the script end-to-end and fix any errors. **Mandatory visual/layout verification:**
   - For **SVG** outputs, run a programmatic bounding-box overlap check across all `<text>` elements (legends, panel titles, axis tick labels, partial-week notes, map callouts) and adjust coordinates/spacing until **zero text overlaps** remain.
   - For **PNG** outputs (`matplotlib`/`ggplot2`), visually inspect every rendered image and fix any clipping, crowding, or overlapping text.
   - Confirm colourblind-safe palettes (e.g., blue/amber/teal/vermilion) and clear titles, subtitles, sample sizes (`N`), and cutoff dates.

## Outputs
Save all deliverables relative to the project root:
- `scripts/descriptive_epi.py` (or `.R`) — reproducible, parameterized analysis pipeline.
- `outputs/tables/`:
  - `table0_data_quality_audit.csv` — deduplication counts, date chronology checks, and missingness by area/sex.
  - `table1_overview_summary.csv` — core Time–Place–Person KPIs with 95% CIs.
  - `table2_epicurve_weekly.csv` and `table2b_epicurve_daily_recent.csv` — weekly (onset & reporting) and recent daily counts.
  - `table3_place_summary.csv` — area-level cumulative AR, age-standardised AR (if applicable), recent 14-day incidence, positivity, delays, and 95% CIs.
  - `table4_person_age_rates_severity.csv` and `table4b_age_sex_pyramid.csv` — census age-group ARs (observed + missingness sensitivity), hospitalisation, and censoring-aware CFRs with 95% CIs.
  - `table5_delays_and_cfr_cohorts.csv` — clinical/reporting delays (including right-truncation-adjusted pre/post event comparison) and uncensored vs. recent CFR cohorts.
- `outputs/figures/` (PNG at >=200 DPI or clean SVG):
  - `fig1_time_epicurves.*` — weekly onset vs. reporting curves (with shaded censoring window & event line) + recent daily curve with 7-day rolling mean.
  - `fig2_place_map_and_incidence.*` — choropleth map (cumulative & recent incidence) + shared-scale area incidence curves.
  - `fig3_person_demographics_severity.*` — age–sex pyramid + age-specific ARs with 95% CIs + censoring-aware CFR comparison.
- `outputs/descriptive_epi_report.md` — programmatically generated executive & technical report linking all tables and figures, explicitly stating case definitions, assumptions, biases, and data limitations.

## Success criteria
1. **Data integrity & privacy:** Exact and partial duplicates are detected and logged in `table0_data_quality_audit.csv`; missingness uses conditional denominators (`date_admission` among hospitalised, `date_outcome` among resolved) and flags non-random missingness (`p < 0.05` or `>= 1.5x` ratio); zero personal names appear in any output.
2. **Right-truncation discipline:** Onset-date epi curves shade the data-derived censoring window and are paired with reporting-date curves; narrative cites the first active-case onset week (not background `Not a case` weeks); any pre- vs. post-event delay comparison uses a right-truncation-free cohort.
3. **Censoring-aware severity & uncertainty:** All key rates (attack rates, positivity, hospitalisation, CFR) include 95% confidence intervals; CFR reports naive, known-outcome, and uncensored-cohort estimates side by side with **Confirmed** as primary benchmark and **Active (C+S)** as sensitivity.
4. **Spatial & demographic comparability:** Area epidemic curves are comparable on population-rate scales (and age-standardised ARs are checked when age-by-area denominators exist); recent 14-day incidence is contrasted with cumulative burden; missing-age downward bias on ARs is quantified and caveated if non-random.
5. **Full reproducibility, visual polish & scope discipline:** Running the script cleanly reproduces every table, figure (with zero text overlaps verified), and the Markdown report with identical numbers, zero hardcoded dataset constants, and no spillover into out-of-scope surveillance/contact-tracing/hospital-bed modelling.

## Limitations and human review
- **Known limits:** Descriptive rates reflect *ascertained* cases only — differential surveillance sensitivity across areas (alert investigation, lab testing capacity) can distort apparent attack rates and positivity; cohort CFR still assumes missing outcomes are not strongly selective for survival or death; proportional allocation of missing age assumes MCAR.
- **Human epidemiologist review required before sharing with decision-makers:**
  - Verify deduplication decisions (especially partial/missing-ID matches) and case-definition alignment with Ministry of Health standards.
  - Confirm that right-censoring windows and uncensored CFR cohort cutoffs reflect operational reporting lags in the field.
  - Review whether high-incidence hotspots reflect genuine transmission surges versus sudden increases in testing/reporting, and visually verify all maps and figures before distribution.
