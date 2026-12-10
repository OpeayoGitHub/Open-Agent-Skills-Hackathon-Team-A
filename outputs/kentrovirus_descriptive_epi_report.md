# Descriptive Epidemiology of the Kentrovirus Outbreak in Ante District, Kirriia

**Data cutoff:** January 8, 2027 (extract taken January 9, 2027)  
**Source data:** `data-scenario-A/processed/outbreak_data_processed_2027-01-09.xlsx`, `data-scenario-A/processed/areas.geojson`  
**Reproducible analysis script:** `scripts/descriptive_epi.py`

---

## Executive Summary

Between **July 6, 2026** and **January 8, 2027**, Ante District (population 350,000 across 5 sub-counties) recorded **799 kentrovirus cases** in the deduplicated line list (**674 confirmed** and **125 untested suspected** cases), alongside **918 ruled-out alerts** (`Not a case`), yielding a district-wide cumulative attack rate of **22.8 confirmed + suspected cases per 10,000 residents** (**19.3 confirmed per 10,000**) and an overall test positivity of **42.3%** (`674 / 1,592`).

Key findings across **time**, **place**, and **person**:

- **Time — Active expansion, not yet peaking:** After a prolonged smoldering phase from July to September 2026 (0–7 cases/week), incidence accelerated rapidly from October onward, reaching **109 confirmed + suspected cases** by symptom onset in ISO week `2026-W52` (week starting Dec 21). Although onset-based counts dip in `2026-W53` (76) and partial `2027-W01` (37 over 5 days), **reporting-date counts (`117` in W53; `98` in 5 days of W01) and validated alerts (`190` in W53; `144` in 5 days of W01) continued rising through January 8**, demonstrating that the apparent onset-curve downturn reflects right-censoring and testing lag rather than epidemic control. Following the **December 2, 2026** launch of contact tracing and isolation, median onset-to-reporting delay shortened from **6.0 days** (IQR 3–12) to **4.0 days** (IQR 0–7).
- **Place — Originated in Tesasa, epicenter in Surte, now district-wide:** The earliest confirmed case had onset on **July 6, 2026 in Tesasa**, followed by spread to **Surte** (Aug 14) and **Lova** (Aug 20), and later seeding of **Selteli** (Nov 10) and **Bartebar** (Nov 17). **Surte** is the overwhelming epicenter, accounting for **50.6% of all cases** (`404 / 799`: 305 confirmed, 99 suspected) despite holding only 16.1% of the district population, with an attack rate of **71.6 per 10,000** (54.1 confirmed/10,000) — **5–6× higher** than Tesasa (11.4/10,000), Bartebar (12.3/10,000), and Lova (12.9/10,000). **79.2% of all untested suspected cases (`99 / 125`)** are in Surte, where test positivity has reached **70.3%**.
- **Person — Working-age adults disproportionately affected; high fatality across all ages:** Confirmed cases have a median age of **25 years** (IQR 15–39; range 1–89), with nearly equal sex distribution (**52.3% female**, **47.7% male** among known sex; M:F ratio 0.91). Working-age adults (**15–64 years**) experience an attack rate of **30.0 C+S per 10,000** (24.9 confirmed/10,000) — **more than 2.5× higher** than children `0–4` (11.4/10,000), `5–14` (10.7/10,000), and adults `65+` (11.7/10,000). Disease severity is extreme: **65.9%** of confirmed cases (`444 / 674`) were hospitalized, and the **known-outcome case fatality ratio (CFR) among confirmed cases is 67.1%** (`342 / 510`; naive CFR 50.7% with 164 pending/missing outcomes), remaining above 62% in children and working-age adults alike.
- **Health system & surveillance strain:** All five sub-county hospitals exceeded their set-aside outbreak bed capacity in late December 2026 / early January 2027 (even under conservative bounds excluding admissions with missing dates). **Tesasa Referral Hospital** absorbed **74 referrals** from other sub-counties (including 45 from Surte), and contact-tracing serosurvey data indicate **38.8% (`19 / 49`)** of antibody-positive contacts were never captured as line-list cases.

---

## 1. Data Quality, Deduplication & Case Definitions

Before analysis, all sheets in `outbreak_data_processed_2027-01-09.xlsx` were audited for duplicates, missingness, and chronological consistency:

| Check | Finding | Action / Interpretation |
|---|---|---|
| **Line-list duplicates** | Raw `Linelist` has **1,801 rows**, containing **84 duplicate records**: **41 exact duplicates** plus **43 duplicates** identical across all columns except a missing `id`. Zero conflicting non-null `id` values exist across duplicate groups. | Deduplicated on all columns except `id` (retaining the non-null `id` record), yielding exactly **1,717 unique records** (`674 Confirmed`, `125 Suspected`, `918 Not a case`), matching the briefing totals. |
| **Date chronology** | Zero invalid orderings for `onset → reporting`, `reporting → test`, `onset → admission`, `onset → outcome`, or `first_contact → last_contact`. Six records had `date_last_contact > date_onset` (plausible ongoing household contact after symptom onset). | Retained all records; no dates altered. |
| **Missingness (C+S, n = 799)** | `age`: 77 (9.6%), `sex`: 87 (10.9%), `date_onset`: 81 (10.1%), `date_reporting`: 71 (8.9%), `outcome`: 233 (29.2%). Also 48 hospitalized C+S cases have `hospital` recorded without `date_admission`. | Complete-case denominators are reported explicitly for every rate and distribution. |
| **Outcome completeness** | Recorded `outcome == 'died'` accounts for **371 C+S deaths** (`342 confirmed`, `29 suspected`), whereas the situation brief notes 418 true deaths among non-ruled-out alerts. Specifically, **58 C+S records** have a `date_outcome` populated with a blank `outcome`, while **175** have neither (pending/unresolved). | Both **known-outcome CFR** (`deaths / [deaths + recovered]`) and **naive CFR** (`deaths / all cases`) are reported; blank outcomes are not imputed. |
| **Alerts vs. Line-list gap** | `Alerts` records **1,965 validated alerts**, whereas the deduplicated line list holds **1,717 records** (**87.4% capture**), with the widest gap in Selteli (**74.7%**, 192/257) and Bartebar (**83.7%**, 236/282). | Highlighted as a surveillance completeness gap alongside investigation rates. |

**Case definitions used:**
- **Confirmed case:** Investigated and validated alert with a positive laboratory test (`n = 674`).
- **Suspected case:** Investigated and validated alert not yet tested (`n = 125`).
- **Confirmed + Suspected (C+S):** Combined active case total (`n = 799`), essential because testing backlogs (especially in Surte) leave many likely true cases classified as Suspected.
- **Not a case (ruled out):** Validated alert testing negative (`n = 918`), used as an internal background-surveillance comparator.

Full KPI table: [`tables/table1_overview_summary.csv`](tables/table1_overview_summary.csv).

---

## 2. Outbreak Description by Time

![Epidemic curves by onset date, reporting date, and validated alerts](figures/fig1_epicurve_time.svg)

### Epidemic Trajectory & Phases
1. **Smoldering undetected phase (July – September 2026; `2026-W28` to `2026-W39`):**
   - The earliest confirmed case had symptom onset on **July 6, 2026** (`2026-W28`) in Tesasa.
   - Only **25 confirmed cases** (0–7 per week) occurred across the first 12 weeks, masked against a steady background of **23–39 ruled-out alerts per week** from other febrile illnesses.
2. **Sustained exponential growth (October – December 2026; `2026-W40` to `2026-W52`):**
   - Weekly C+S cases rose steadily from **10** in `W40` (Sep 28) to **23** in `W43` (Oct 19), **40** in `W46` (Nov 9), **57** in `W48` (Nov 23), **88** in `W50` (Dec 7), and **109** in `W52` (Dec 21–27: 87 confirmed, 22 suspected).
   - Untested suspected cases first appeared in `W48` (4 cases) and grew rapidly each week as laboratory capacity saturated (`W49`: 7, `W50`: 9, `W51`: 15, `W52`: 22, `W53`: 31, `W01`: 21).
3. **Recent period & right-censoring (`2026-W53` to `2027-W01`; Dec 28 – Jan 8):**
   - Onset-date counts drop to **76 C+S** in `W53` and **37 C+S** in partial `W01` (5 days, Jan 4–8).
   - **Three independent signals prove this decline is a right-censoring artifact rather than a true downturn:**
     1. **Reporting-date cases continued rising:** `W51` = 82 C+S → `W52` = 102 → `W53` = **117** (84 confirmed, 33 suspected) → partial `W01` = **98 in 5 days** (~137/week annualized).
     2. **Surveillance alerts continued rising:** Weekly validated alerts rose from `145` (`W51`) → `162` (`W52`) → **`190`** (`W53`) → **`144` in 5 days of `W01`** (~202/week annualized).
     3. **Ruled-out (`Not a case`) onset counts collapsed artificially** from a stable baseline of ~25–39/week across July–mid-December to `19` in `W52`, `12` in `W53`, and `0` in `W01` — reflecting the combined onset-to-reporting (median 5 days) and reporting-to-test lags.

### Timeliness & Pre- vs. Post-Intervention Delays (December 2, 2026)

| Time Interval | Subgroup | n | Median (days) | IQR (days) | Mean (days) | Range |
|---|---|---:|---:|---|---:|---|
| Onset → Reporting (C+S) | All periods | 658 | **5.0** | 2.0 – 9.0 | 6.6 | 0 – 38 |
| Onset → Reporting (C+S) | Pre–Dec 2, 2026 | 249 | **6.0** | 3.0 – 12.0 | 8.7 | 0 – 38 |
| Onset → Reporting (C+S) | Post–Dec 2, 2026 | 409 | **4.0** | 0.0 – 7.0 | 5.3 | 0 – 33 |
| Reporting → Test (Confirmed) | All periods | 619 | **1.0** | 1.0 – 2.0 | 1.8 | 0 – 16 |
| Onset → Hospital Admission (C+S) | All periods | 407 | **4.0** | 2.0 – 5.0 | 3.8 | 0 – 10 |
| Onset → Death (Confirmed) | Fatal cases | 283 | **8.0** | 5.0 – 10.0 | 8.2 | 1 – 23 |
| Onset → Recovery (Confirmed) | Recovered cases | 135 | **17.0** | 11.0 – 25.0 | 20.1 | 4 – 67 |
| Admission → Death (Confirmed) | Hospitalized fatal | 225 | **4.0** | 2.0 – 7.0 | 4.6 | 0 – 18 |
| Admission → Recovery (Confirmed) | Hospitalized recovered | 65 | **12.0** | 6.0 – 21.0 | 14.7 | 2 – 48 |

The rapid progression from symptom onset to death (median **8 days**, vs. **17 days** to recovery) means newly reported cases still have unresolved clinical trajectories, inflating known-outcome CFR slightly relative to recovery-lagged cohorts while lowering naive CFR.

Detailed weekly tables: [`tables/table2_weekly_epicurve_onset.csv`](tables/table2_weekly_epicurve_onset.csv), [`tables/table3_weekly_epicurve_reporting.csv`](tables/table3_weekly_epicurve_reporting.csv), [`tables/table6_delays.csv`](tables/table6_delays.csv).

---

## 3. Outbreak Description by Place

![Choropleth attack-rate map and sub-county onset epidemic waves](figures/fig2_place_map_and_waves.svg)

### Geographic Burden & Spatial Diffusion

| Sub-County | Population | Density (/km²) | First Onset | Confirmed | Suspected | Total C+S | Confirmed AR (/10k) | C+S AR (/10k) | Test Positivity | Confirmed CFR (Known) |
|---|---:|---:|---|---:|---:|---:|---:|---:|---:|---:|
| **Surte** | 56,400 | 60.4 | 2026-08-14 | 305 | 99 | **404** | **54.1** | **71.6** | **70.3%** | 67.2% (176/262) |
| **Selteli** | 35,000 | 61.0 | 2026-11-10 | 75 | 6 | **81** | **21.4** | **23.1** | **40.3%** | 73.8% (31/42) |
| **Lova** | 87,900 | 129.9 | 2026-08-20 | 108 | 5 | **113** | 12.3 | 12.9 | 31.6% | 66.2% (53/80) |
| **Bartebar** | 68,100 | 140.3 | 2026-11-17 | 74 | 10 | **84** | 10.9 | 12.3 | 32.7% | 56.5% (26/46) |
| **Tesasa** | 102,600 | 158.3 | 2026-07-06 | 112 | 5 | **117** | 10.9 | 11.4 | 27.7% | 70.0% (56/80) |
| **Ante District** | **350,000** | **105.5** | **2026-07-06** | **674** | **125** | **799** | **19.3** | **22.8** | **42.3%** | **67.1% (342/510)** |

Key geographic patterns:
- **Staged geographic spread:** Transmission originated in **Tesasa** (earliest onset July 6, 2026), spread west/southwest into **Surte** (Aug 14) and **Lova** (Aug 20) — consistent with the inter-sub-county mixing matrix where Tesasa shares its strongest external contact links with Lova (6.8%) and Surte (3.9%), and Surte's strongest external link is with Tesasa (8.2%) — and later expanded northeast into **Selteli** (Nov 10) and **Bartebar** (Nov 17), which have the strongest mixing ties to each other (6.8% of Selteli's external contacts go to Bartebar) and to Lova (6.8% of Bartebar's contacts).
- **Extreme concentration in Surte:** Despite being the most sparsely populated sub-county (60.4 residents/km²), **Surte** bears **50.6% of all district cases** (`404 / 799`) and an attack rate (**71.6 / 10,000**) more than **3× higher than Selteli** and **5.5–6.3× higher than Lova, Bartebar, and Tesasa**. Surte also experiences the longest median onset-to-reporting delay (**5.0 days**, mean 7.0 days) and longest reporting-to-test delay (**2.0 days**, max 16 days, vs. 1.0 day in Tesasa, Lova, and Selteli), alongside **99 untested suspected cases (79.2% of the district backlog)** and **70.3% test positivity**.
- **Rapid late-stage escalation in Selteli and Bartebar:** Although **Selteli** (population 35,000) recorded its first case only on November 10, it already has the **second-highest attack rate (23.1 / 10,000)** and **second-highest test positivity (40.3%)**, combined with the **lowest alert investigation rate (70.6%)** and **lowest linelist capture of validated alerts (74.7%)**, signaling substantial under-ascertained spread in the northeast.

Full sub-county table: [`tables/table4_place_subcounty.csv`](tables/table4_place_subcounty.csv).

---

## 4. Outbreak Description by Person

![Age-sex pyramid and census age-group attack rates and CFR](figures/fig3_person_demographics_severity.svg)

### Age and Sex Distribution
- **Age:** Confirmed cases have a median age of **25.0 years** (IQR 15–39, mean 27.8, range 1–89; `n = 607` with known age) and suspected cases are nearly identical (median **26.0 years**, IQR 17–41; `n = 115`). By contrast, ruled-out alerts (`Not a case`) are significantly younger (median **18.0 years**, IQR 9–33; `n = 813`), reflecting routine pediatric febrile illnesses in the surveillance stream.
- **Sex:** Cases are balanced by sex. Among confirmed cases with known sex (`n = 595`), **311 (52.3%) are female** and **284 (47.7%) are male** (M:F ratio **0.91**); among all C+S cases with known sex (`n = 712`), **359 (50.4%) are female** and **353 (49.6%) are male** (M:F ratio **0.98**). Hospitalization (66.2% female vs. 65.8% male) and confirmed known-outcome CFR (66.7% female vs. 65.5% male) show no meaningful sex difference.

### Age-Specific Attack Rates & Clinical Severity (Census Age Groups)

| Age Group | Population (% of District) | Confirmed | C+S | Confirmed AR (/10k) | C+S AR (/10k) | Hospitalized (Confirmed) | Known-Outcome CFR (Confirmed) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **0–4 yr** | 53,465 (15.3%) | 53 | 61 | 9.9 | 11.4 | 60.4% (32/53) | 62.9% (22/35) |
| **5–14 yr** | 101,021 (28.9%) | 93 | 108 | 9.2 | 10.7 | 63.4% (59/93) | 64.1% (41/64) |
| **15–64 yr** | 177,601 (50.7%) | **442** | **532** | **24.9** | **30.0** | **66.7%** (295/442) | **68.2%** (238/349) |
| **65+ yr** | 17,913 (5.1%) | 19 | 21 | 10.6 | 11.7 | 63.2% (12/19) | 53.8% (7/13) |
| *Missing age* | — | *67* | *77* | — | — | — | *69.4% (34/49)* |
| **Total** | **350,000 (100%)** | **674** | **799** | **19.3** | **22.8** | **65.9% (444/674)** | **67.1% (342/510)** |

Key demographic & severity findings:
- **Marked excess risk in working-age adults (15–64):** Adults aged 15–64 comprise 50.7% of the district population but account for **73.7% of C+S cases with known age (`532 / 722`)**, with an attack rate **2.6–2.8× higher** than children and older adults. Within this band, young adults **15–24** (`179 C+S`) and **25–34** (`150 C+S`) carry the highest absolute case counts (45.6% of all age-known cases). This pattern is corroborated by the contact serosurvey, where antibody positivity was highest in ages 15–64 (**9.9%**, 34/344) compared with ages 5–14 (**5.0%**, 7/141) and 65+ (**3.3%**, 1/30).
- **High severity across every demographic group:** Overall hospitalization among confirmed cases is **65.9%** (`444 / 674`; 61.6% among C+S). Confirmed known-outcome CFR is **67.1%** (`342 / 510`), with a steep gap between hospitalized (**77.2%**, 278/360) and non-hospitalized confirmed cases (**42.7%**, 64/150) — reflecting both extreme virulence and preferential admission of critically ill patients. Fatality is devastating across all age bands (62.9%–75.0% across 0–64 years; 53.8% in 65+ based on only 13 resolved outcomes).

Detailed age-sex tables: [`tables/table5_person_census_age.csv`](tables/table5_person_census_age.csv), [`tables/table5b_person_age_sex_pyramid.csv`](tables/table5b_person_age_sex_pyramid.csv).

---

## 5. Surveillance Performance, Contact Tracing & Hospital Capacity

![Surveillance performance and hospital bed occupancy](figures/fig4_surveillance_and_hospitals.svg)

### Surveillance Cascade & Under-Ascertainment
- **Alert investigation & validation (`Alerts` sheet):** Of **7,226** alerts raised between June 27, 2026 and January 8, 2027, **5,967 (82.6%)** were investigated and **1,965** were validated (32.9% of investigated). Investigation coverage varies widely: **Tesasa investigated 100.0%** (`1,699 / 1,699`), followed by **Lova (84.8%)**, **Bartebar (79.2%)**, **Surte (73.5%)**, and **Selteli (70.6%)**. Because Surte and Selteli have both the highest attack rates and the lowest alert-investigation rates, true incidence in those two sub-counties is disproportionately under-counted.
- **Contact tracing (`Contacts` sheet):** **3,561 contacts** were named by **720 cases**. Following the December 2 intervention, the proportion of contacts with a recorded tracing/quarantine date (`date_traced`) rose from **28.4%** (`203 / 715` for contacts with last exposure before Dec 2) to **53.9%** (`1,468 / 2,724` post-Dec 2). Still, nearly half of post-Dec 2 contacts remain unreached (`773 lost_to_followup`, `135 unknown`), with tracing coverage lowest in **Selteli (42.1%)** and **Surte (45.4%)**. Overall, **427 contacts (12.0%)** became notified cases (`was_case = True`).
- **Contact serosurvey (`Serosurvey` sheet):** Among **600** sampled contacts bled 2–4 weeks post-exposure, **49 (8.2%)** tested antibody-positive, corresponding to a **Rogan–Gladen adjusted true seroprevalence of 7.3%** (accounting for test sensitivity 92.7% and specificity 98.5%). Only **30 of the 49 seropositive contacts (61.2%)** appeared as Confirmed or Suspected cases in the line list, indicating that roughly **39%** of infected contacts were not ascertained as line-list cases (mild/asymptomatic illness, uninvestigated alerts, or missing name linkage).

### Hospital Referrals & Bed Capacity Strain

| Hospital | Type | Set-Aside Beds | C+S Admitted (Missing Adm. Date) | Referrals from Other Sub-Counties | Peak Occupancy (Conservative)* | Peak Occupancy (Incl. Pending)* | Days >100% Capacity (Conservative–Incl.) |
|---|---|---:|---:|---:|---:|---:|---:|
| **Selteli Hospital** | Local | 7 | 35 (2) | 0 | **13 (185.7%)** on Jan 4 | **15 (214.3%)** on Jan 4 | 9 – 13 |
| **Lova Hospital** | Local | 10 | 65 (3) | 0 | **13 (130.0%)** on Dec 20 | **18 (180.0%)** on Jan 5 | 18 – 27 |
| **Bartebar Hospital** | Local | 8 | 39 (4) | 0 | **10 (125.0%)** on Dec 21 | **12 (150.0%)** on Dec 21 | 6 – 22 |
| **Surte Hospital** | Local | 23 | 211 (24) | 0 | **26 (113.0%)** on Dec 31 | **38 (165.2%)** on Dec 31 | 4 – 34 |
| **Tesasa Hospital** | **Referral** | 22 | 142 (15) | **74** (45 Surte, 14 Lova, 9 Selteli, 6 Bartebar) | **23 (104.5%)** on Dec 31 | **34 (154.5%)** on Jan 1 | 2 – 21 |

*\*Conservative occupancy excludes 48 hospitalized C+S cases lacking `date_admission` and excludes resolved cases missing `date_outcome`; true bed occupancy is therefore higher than the conservative floor.*

Every hospital in Ante District breached its set-aside outbreak bed capacity during late December 2026 and early January 2027. **Tesasa Referral Hospital** is carrying a heavy cross-district burden (**52.1% of its C+S admissions are referrals** from outside Tesasa), while **Selteli Hospital** is operating at nearly double its 7-bed allocation as of early January.

Full hospital table: [`tables/table6b_hospital_capacity.csv`](tables/table6b_hospital_capacity.csv).

---

## 6. Operational Priorities & Limitations

1. **Do not interpret the late-December/January onset dip as a peak:** Rising alerts and reporting-date cases through January 8 indicate active transmission across all five sub-counties.
2. **Surge laboratory testing and alert investigation in Surte and Selteli:** Clearing Surte's 99-case suspected backlog (70.3% positivity) and closing alert-investigation gaps in Selteli (70.6%) and Surte (73.5%) are the highest-leverage surveillance priorities.
3. **Expand inpatient bed capacity district-wide:** All five facilities have exceeded set-aside capacity, with acute overload at Selteli, Lova, Surte, and Tesasa Referral Hospital.
4. **Target risk communication and contact tracing toward working-age adults (15–64) and unreached contacts:** Adults 15–64 experience 2.5× higher attack rates, and 46% of post-Dec 2 contacts remain untraced.
5. **Close data-entry gaps:** Eliminating the 84 duplicate line-list entries (especially missing-`id` duplicates), reconciling the 12.6% gap between validated alerts and line-list records, and completing missing `outcome` (58 C+S with outcome dates but blank outcomes) and `date_admission` (48 C+S) fields will improve real-time severity and capacity monitoring.
