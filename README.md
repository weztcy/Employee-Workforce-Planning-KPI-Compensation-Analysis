# Employee Workforce Planning, KPI & Compensation Analysis

![Project Banner](screenshots/banner.webp)

![Project Type](https://img.shields.io/badge/Project_Type-Hybrid_Analytics-blue)
![Primary Language](https://img.shields.io/badge/Primary_Language-Python_%7C_Excel_Formulas-blue)
![Analytics Tools](https://img.shields.io/badge/Analytics_Tools-Microsoft_Excel_%7C_SciPy-orange)
![Data Processing](https://img.shields.io/badge/Data_Processing-Pandas_%7C_NumPy-informational)
![Visualization Tools](https://img.shields.io/badge/Visualization_Tools-Excel_Pivot_Charts_%7C_Canva-purple)
![Dashboard Platform](https://img.shields.io/badge/Dashboard_Platform-Microsoft_Excel_Dashboard-green)
![Dataset Format](https://img.shields.io/badge/Dataset_Format-XLSX_%2F_CSV_%2F_JSON-green)
![Project Status](https://img.shields.io/badge/Project_Status-Completed-success)
![Project Year](https://img.shields.io/badge/Project_Year-2026-blue)
![License](https://img.shields.io/badge/License-MIT-yellow)

## Project Overview

This project delivers an end-to-end Human Resources (HR) workforce planning, Key Performance Indicator (KPI) evaluation, and compensation analysis across an active organization of 123 employees spanning 11 divisions, 7 job levels, and 6 operational base locations. Built as a hybrid analytics solution, it pairs an interactive Microsoft Excel analytical workbook and dashboard with a reproducible Python validation, feature engineering, and non-parametric statistical testing pipeline, culminating in a 15-slide executive presentation.

## Business Understanding

Leadership and People Operations require unified visibility into workforce capacity, retirement succession exposure, employee performance distribution, and compensation efficiency against a December 31, 2025 reference snapshot. Prior reporting relied on manual spreadsheet lookups without formal statistical validation of performance disparities or multi-year retirement forecasting.

Key business problems and analytical objectives addressed in this study include:

- **Workforce Capacity & Geographic Footprint:** Quantify permanent (`Karyawan Tetap`) versus contract (`Kontrak`) headcount across operational locations, specifically verifying permanent staffing in `JAKARTA` (`BQ-1`), gender composition (`BQ-6`), and historical hiring waves (`BQ-7`).
- **Retirement & Succession Exposure:** Identify employees reaching the 50-year retirement threshold by `2025-12-31` (`BQ-2`) and project upcoming retirement waves from 2026 through 2030 to prevent leadership and operational knowledge gaps.
- **KPI Performance Gaps:** Measure overall performance health, isolate employees falling into the `Poor (<70%)` KPI tier (`BQ-3`), and test whether KPI scores differ significantly by employment status, gender, division, role level, or tenure (`BQ-8`).
- **Payroll Concentration & Bonus Alignment:** Evaluate monthly base salary contributions across all 7 job titles (`BQ-4`) and audit bonus payout distribution under the `Master Bonus` rule (`KPI > 90%`, `BQ-5`).
- **Data Integrity & Dashboard Preservation:** Clean structural spreadsheet artifacts (trailing blank rows and header typos) into reproducible derivative datasets while preserving the existing Excel `Dashboard` intact (`BQ-9`).

## Dataset & Data Sources

The primary data source is a structured multi-sheet Excel workbook (`Employee Management & Compensation Dataset.xlsx`) containing one employee-level fact table (`Data Karyawan`), four master lookup tables (`Master Position`, `Master Gender`, `Master Salary`, `Master Bonus`), a business questions sheet (`Question`), an aggregation layer (`Pivot` with 11 PivotTables), and an interactive presentation sheet (`Dashboard`). Reproducible Python processing produces cleaned and feature-engineered CSV derivatives alongside a consolidated statistical summary JSON.

| Dataset | Source | Period | Rows | Columns | Format |
|---|---|---|---:|---:|---|
| [Employee Management & Compensation Dataset.xlsx](dataset/Employee%20Management%20%26%20Compensation%20Dataset.xlsx) | Internal HR Workbook (8 Worksheets) | Snapshot `2025-12-31` (Hires `2000-03-13` – `2024-03-01`) | 123 valid (+12 trailing blanks) | 17 (`Data Karyawan`) | XLSX |
| [data_karyawan_cleaned.csv](dataset/data_karyawan_cleaned.csv) | Python XML Extraction & Cleaning Pipeline | Snapshot `2025-12-31` | 123 | 17 | CSV |
| [data_karyawan_transformed.csv](dataset/data_karyawan_transformed.csv) | Python Feature Engineering Pipeline | Snapshot `2025-12-31` (Forecasts to `2030`) | 123 | 35 | CSV |
| [analysis_summary.json](dataset/analysis_summary.json) | Python Statistical & Reconciliation Output | Snapshot `2025-12-31` | 1 summary tree | — | JSON |

## Tech Stack

| Category | Technology | Purpose |
|---|---|---|
| Spreadsheet Analytics & BI | Microsoft Excel | Star-like lookup schema (`INDEX/MATCH`, `VLOOKUP`), 11 PivotTables (`GETPIVOTDATA`), 6 Slicers, 1 Timeline, and interactive `Dashboard` |
| Programming Language | Python | Automated read-only XML workbook parsing, cleaning, feature engineering, reconciliation, and statistical inference |
| Data Processing | Pandas, NumPy | Tabular transformations, cross-table referential validation, group aggregations, and derivative CSV/JSON exports |
| Statistical Analysis | SciPy | Non-parametric hypothesis testing (Spearman rank correlation, Mann-Whitney U, Kruskal-Wallis H, Chi-Square) |
| Executive Presentation | Canva | 15-slide dark-mode executive presentation design and export to `.pptx` and `.pdf` |

## Analytical Workflow

The project follows the standardized 10-stage Data Analytics workflow, with each stage documented in detail inside `reports/` and cross-verified against `scripts/analyze_workforce_data.py` and the Excel `Pivot` layer.

| No. | Workflow | Status | Documentation |
|---:|---|---|---|
| 1 | Business Understanding | Mandatory (Completed) | [01. Business Understanding.md](reports/01.%20Business%20Understanding.md) |
| 2 | Data Understanding & Inspection | Mandatory (Completed) | [02. Data Understanding.md](reports/02.%20Data%20Understanding.md) |
| 3 | Data Profiling & Quality Assessment | Mandatory (Completed) | [03. Data Profiling & Quality Assessment.md](reports/03.%20Data%20Profiling%20%26%20Quality%20Assessment.md) |
| 4 | Data Cleaning | Conditional (Completed) | [04. Data Cleaning.md](reports/04.%20Data%20Cleaning.md) |
| 5 | Data Transformation & Preparation | Conditional (Completed) | [05. Data Transformation.md](reports/05.%20Data%20Transformation.md) |
| 6 | Exploratory Data Analysis (EDA) | Mandatory (Completed) | [06. Exploratory Data Analysis.md](reports/06.%20Exploratory%20Data%20Analysis.md) |
| 7 | Statistical Analysis | Conditional (Completed) | [07. Data Analysis.md](reports/07.%20Data%20Analysis.md) |
| 8 | Data Visualization | Mandatory (Completed) | [08. Data Visualization.md](reports/08.%20Data%20Visualization.md) |
| 9 | Insight Generation & Interpretation | Mandatory (Completed) | [09. Business Insights & Recommendations.md](reports/09.%20Business%20Insights%20%26%20Recommendations.md) |
| 10 | Reporting & Business Recommendation | Mandatory (Completed) | [10. Data Analysis Presentation.md](reports/10.%20Data%20Analysis%20Presentation.md) |

## Data Cleaning

Data cleaning isolates structural workbook noise and standardizes data types into [data_karyawan_cleaned.csv](dataset/data_karyawan_cleaned.csv) while keeping the raw Excel workbook and `Dashboard` sheet completely untouched. Across 135 rows below the header in `Data Karyawan`, 123 active employee records achieved 100.00% completeness, 100.00% `No ID` uniqueness, and zero mismatches against all four master reference tables.

| Issue ID | Issue Description | Affected Scope | Action Taken |
|---|---|---|---|
| `CLN-01` | 12 fully blank trailing rows inflating the Excel Table range (`A2:Q137`) | `Data Karyawan` rows 126–137 | Excluded blank rows during extraction, retaining 123 active employee records |
| `CLN-02` | 14 formatted blank trailing rows in lookup table | `Master Position` rows 125–138 | Filtered empty rows during master-table validation |
| `CLN-03` | Header typo (`Pengali Haji Bonus` instead of `Pengali Gaji Bonus`) | Column `P2` | Standardized to `Pengali Gaji Bonus` in cleaned and transformed CSV outputs |
| `CLN-04` | Dates stored as Excel 1900 serial integers | `Mulai Bekerja`, `Tanggal Lahir` | Converted serial numbers to ISO `YYYY-MM-DD` format using base `1899-12-30` |
| `CLN-05` | Duplicate employee names (`Retno Purnomo`, `Rika Sari`) across distinct IDs | `Nama Karyawan` (121 unique / 123 rows) | Preserved both records and enforced `No ID` as the sole primary key |

1. Parse all 8 worksheets from the raw `.xlsx` XML archive in read-only mode via `scripts/analyze_workforce_data.py`.
2. Exclude the reference date metadata row (`O1 = 2025-12-31`), header row, and 12 trailing empty rows (`126–137`).
3. Apply `.str.strip()` across all 10 categorical string columns (confirming zero whitespace anomalies) and cast numeric fields (`float` for KPI, `int` for IDR currency and age).
4. Cross-validate `Divisi`, `Jabatan`, `Gaji`, and `Pengali Gaji Bonus` against `Master Position`, `Master Salary`, `Master Bonus`, and `Master Gender` (0 mismatches).
5. Export the validated 123 × 17 dataset to `dataset/data_karyawan_cleaned.csv` and reconcile totals 100% against the Excel `Pivot` sheet.

## Data Transformation & Preparation

Feature engineering enriches the 123 cleaned employee records with 18 additional derived analytical columns (producing a 123 × 35 table in [data_karyawan_transformed.csv](dataset/data_karyawan_transformed.csv)), calibrated against the `2025-12-31` reference date in `Data Karyawan!O1`.

| Derived Feature Group | Columns Created | Business & Analytical Purpose |
|---|---|---|
| Tenure & Exact Age | `Tahun_Masuk`, `Tahun_Lahir`, `Masa_Kerja_Tahun`, `Usia_Exact_2025`, `Usia_Floor_2025` | Eliminate `ROUND(YEARFRAC(...),0)` rounding ambiguity for legal age-50 retirement checks |
| Retirement Forecasting | `Status_Pensiun_2025_ExcelRound`, `Status_Pensiun_2025_ExactFloor`, `Tahun_Capai_Usia_50` | Reconcile Excel retirement counts (`7`) and forecast 2026–2030 departures (`11` staff) |
| KPI Segmentation | `KPI_Persen`, `KPI_Category`, `Eligible_Bonus` | Classify staff into `Poor (<70%)`, `Fair (70%-80%)`, `Good (>80%-90%)`, and `Excellent (>90%)` |
| Compensation & Hierarchy | `Total_Kompensasi_Dengan_Bonus`, `Total_Gaji_Tahunan_Base`, `Total_Kompensasi_Tahunan_Est`, `Jabatan_Level`, `Kelompok_Level` | Support annual payroll modeling and ordinal rank correlation against role seniority (`1`–`7`) |
| Demographic Binning & Labels | `Kelompok_Usia`, `Kategori_Masa_Kerja`, `Base_Title`, `Tempat_Title` | Group workforce cohorts and standardize uppercase location names for reporting |

1. Compute exact fractional age and floor age at `2025-12-31` alongside tenure in years (`days / 365.25`).
2. Verify both rounded Excel age and exact floor age yield the identical 7 retirement-eligible employees for 2025, and project `Tahun_Lahir + 50` through 2030.
3. Map continuous `KPI Performance` scores to four business tiers and evaluate strict bonus eligibility (`KPI > 0.90`).
4. Calculate monthly total compensation, annualized base salary (`12 × Gaji`), and ordinal role seniority (`Staff = 1` through `CEO = 7`).

## Statistical Analysis

Because base salary (`skewness = +1.9314`) and bonus payouts (`skewness = +5.2125`) are heavily right-skewed and sub-group sample sizes vary (`n = 1` to `35`), non-parametric hypothesis tests (`alpha = 0.05`) were executed in `scripts/analyze_workforce_data.py` using `scipy.stats`.

| Statistical Test | Variables / Groups | Statistic | $p$-value | Decision ($\alpha = 0.05$) | Analytical Interpretation |
|---|---|---:|---:|---|---|
| Mann-Whitney $U$ | `KPI`: Permanent vs Contract | $U = 2,007.5$ | `0.0318` | Reject $H_0$ (Significant) | Permanent employees (`median 81.0%`) significantly outperform Contract staff (`median 74.5%`) |
| Spearman Rank ($\rho$) | `Usia_Exact_2025` vs `Gaji` | $\rho = +0.1915$ | `0.0338` | Reject $H_0$ (Significant) | Weak positive association between age and salary tier |
| Spearman Rank ($\rho$) | `KPI Performance` vs `Gaji` | $\rho = +0.0821$ | `0.3666` | Fail to Reject $H_0$ | Higher base pay does not correlate with higher KPI performance |
| Spearman Rank ($\rho$) | `KPI Performance` vs `Masa Kerja` | $\rho = -0.0094$ | `0.9176` | Fail to Reject $H_0$ | Longer employee tenure shows no monotonic relationship with KPI |
| Mann-Whitney $U$ | `KPI`: Male vs Female | $U = 1,792.0$ | `0.6714` | Fail to Reject $H_0$ | KPI performance is statistically equivalent across genders |
| Mann-Whitney $U$ | `Gaji`: Male vs Female | $U = 1,924.0$ | `0.8041` | Fail to Reject $H_0$ | Rank salary distribution shows no statistically significant gender gap |
| Kruskal-Wallis $H$ | `KPI` across `11 Divisions` | $H = 9.7331$ | `0.4642` | Fail to Reject $H_0$ | Cross-division KPI variance is not statistically significant given small cells (`n = 2–24`) |
| Chi-Square ($\chi^2$) | `Gender` vs `Tipe Karyawan` | $\chi^2 = 0.0061$ | `0.9378` | Fail to Reject $H_0$ | Permanent vs contract assignment is independent of gender |

```python
# Non-parametric inference excerpt from scripts/analyze_workforce_data.py
r_kpi_gaji, p_kpi_gaji = stats.spearmanr(df_tx["KPI Performance"], df_tx["Gaji"])
u_status_kpi, p_status_kpi = stats.mannwhitneyu(
    g_tetap["KPI Performance"], g_kontrak["KPI Performance"], alternative="two-sided"
)
kw_div_kpi, p_div_kpi = stats.kruskal(*[grp["KPI Performance"].values for _, grp in df_tx.groupby("Divisi")])
```

## Data Dictionary

Core schema fields from `Data Karyawan` (`17` variables) and key analytical features added in `data_karyawan_transformed.csv`:

| Field | Data Type | Description |
|---|---|---|
| `No ID` | `string` | Unique employee primary key (`E` / `N` prefix; 123 unique IDs) |
| `Nama Karyawan` | `string` | Employee full name (121 unique names; 2 pairs share identical names on distinct IDs) |
| `Base` | `string` | Operational work location (`JAKARTA`, `BANDUNG`, `MEDAN`, `SURABAYA`, `MALANG`, `DENPASAR`) |
| `Tipe Karyawan` | `string` | Employment contract status (`Karyawan Tetap` [85] or `Kontrak` [38]) |
| `Mulai Bekerja` | `date` | Hire start date (`2000-03-13` to `2024-03-01`) |
| `Agama` | `string` | Recorded religion (`Islam`, `Kristen`, `Katolik`) |
| `Jenis Kelamin` / `(Detail)` | `string` | Gender code (`M`/`F`) mapped via `Master Gender` (`Laki-Laki` / `Perempuan`) |
| `Tempat` | `string` | City of birth across 45 unique locations |
| `Tanggal Lahir` | `date` | Date of birth (`1970-05-29` to `2000-06-16`) |
| `KPI Performance` | `float` | Continuous performance score (`0.60` to `1.00`) |
| `Divisi` | `string` | Assigned organizational division across 11 units mapped via `Master Position` |
| `Jabatan` | `string` | Role level across 7 tiers (`Staff` to `CEO`) mapped via `Master Position` |
| `Gaji` | `integer` | Standard monthly base salary in IDR (`4,000,000` to `40,000,000`) from `Master Salary` |
| `Usia` | `integer` | Rounded age at `2025-12-31` (`ROUND(YEARFRAC(I3,$O$1),0)`) |
| `Pengali Gaji Bonus` | `integer` | Bonus multiplier (`0`, `1`, or `2`) when `KPI > 90%` (`Master Bonus`) |
| `Bonus Gaji` | `integer` | Calculated bonus payout in IDR (`Pengali Gaji Bonus × Gaji`) |
| `KPI_Category` | `string` | Derived tier: `Poor (<70%)`, `Fair (70%-80%)`, `Good (>80%-90%)`, `Excellent (>90%)` |
| `Tahun_Capai_Usia_50` | `integer` | Projected calendar year each employee reaches age 50 (`Tahun_Lahir + 50`) |

## Data Visualizations

Analytical findings and strategic narratives are presented sequentially across 15 structured executive slides exported from Canva (`screenshots/Slide 01.webp` through `screenshots/Slide 15.webp`), translating raw metrics, statistical tests, and retirement projections into decision-ready insights.

### Slide 01 — Cover & Executive Framing

![Slide 01 — Cover & Executive Framing](screenshots/Slide%2001.webp)

The opening cover slide establishes the formal identity of the analysis, **Employee Workforce Planning, KPI & Compensation Analysis** for the `2026` reporting cycle, prepared by Yohanes Dimas Pratama. Set against an executive dark-mode data backdrop, it anchors the scope around integrating headcount capacity, performance evaluation, and payroll governance into a single analytical review.

### Slide 02 — Executive Summary Scorecard

![Slide 02 — Executive Summary Scorecard](screenshots/Slide%2002.webp)

This executive summary distills the organization's snapshot into four core pillars: `123` active employees (`85` permanent with `75` in Jakarta, `38` contract), a `78.30%` average KPI (`32` poor performers vs. `19` bonus qualifiers), `IDR 1.066B` in monthly base payroll (`IDR 12.792B` annualized) plus `IDR 201M` in bonuses, and `7` employees reaching age 50 by end of 2025. Presenting all four pillars side by side allows leadership to immediately weigh performance return and succession risk against total compensation outlay.

### Slide 03 — Four Interlocking Workforce Challenges

![Slide 03 — Four Interlocking Workforce Challenges](screenshots/Slide%2003.webp)

A horizontal process flow maps four interconnected business problems uncovered during initial discovery: unmapped workforce capacity across locations, uneven KPI performance across employment statuses, extreme concentration of bonus incentives, and imminent retirement waves threatening role continuity. The diagram underscores why headcount, rewards, and succession planning cannot be managed in isolation without a unified analytical baseline.

### Slide 04 — From Data to Four Strategic Decisions

![Slide 04 — From Data to Four Strategic Decisions](screenshots/Slide%2004.webp)

This framing slide translates the workbook's business questions into four actionable management pillars: **PLAN** (active capacity and retirement exposure), **PERFORM** (KPI variance by contract status), **PAY** (salary and bonus concentration), and **PROTECT** (critical roles requiring succession and knowledge transfer). Structuring the analysis around these four pillars bridges raw HR records directly to executive decision-making.

### Slide 05 — Single Workbook, Two Data Layers

![Slide 05 — Single Workbook, Two Data Layers](screenshots/Slide%2005.webp)

An architectural overview illustrates how the 8-worksheet source workbook separates operational employee records (`123` IDs across `11` divisions) from four normalized reference tables: `Master Position`, `Master Gender`, `Master Salary` (`IDR 4M–40M/month`), and `Master Bonus` (`KPI > 90%` threshold). Documenting this two-layer schema establishes clear auditability and referential integrity before downstream statistical modeling.

### Slide 06 — Data Quality & Preparation Pipeline

![Slide 06 — Data Quality & Preparation Pipeline](screenshots/Slide%2006.webp)

This four-step preparation summary highlights how administrative noise was isolated prior to interpretation: auditing data types and `No ID` uniqueness, stripping `12` blank trailing rows (`rows 126–137`), engineering `16+` analytical features (exact age, tenure, KPI tiers, retirement year), and achieving `100%` numerical reconciliation against the Excel `Pivot` sheet. Separating these steps guarantees that downstream insights reflect genuine workforce dynamics rather than spreadsheet artifacts.

### Slide 07 — Multi-Layered Analytical Methodology

![Slide 07 — Multi-Layered Analytical Methodology](screenshots/Slide%2007.webp)

The methodology flow details a four-part triangulation strategy combining descriptive distribution profiling, cross-sheet Pivot reconciliation, Pareto cost concentration analysis, and non-parametric statistical testing. Relying on rank-based inference (`Mann-Whitney U`, `Kruskal-Wallis H`, `Spearman rho`, and `Chi-Square`) ensures valid conclusions despite right-skewed salary tiers and small divisional sample sizes.

### Slide 08 — 2026 Organizational Baseline

![Slide 08 — 2026 Organizational Baseline](screenshots/Slide%2008.webp)

A baseline KPI dashboard establishes the organization's starting metrics: `123` active employees (`85` permanent, `75` Jakarta permanent, `38` contract), an overall `78.30%` average KPI (`79.0%` median) with `32` Poor and `19` Excellent performers, a balanced `67` Male / `56` Female workforce (`p = 0.6714` on KPI), and `IDR 1.066B` monthly base salary (`IDR 12.993B` estimated annual payroll plus bonuses). This baseline anchors every subsequent divisional and role-level comparison.

### Slide 09 — Retirement Horizon & Recruitment Priorities

![Slide 09 — Retirement Horizon & Recruitment Priorities](screenshots/Slide%2009.webp)

A 2025–2030 retirement timeline tracks employees reaching age 50 alongside historical hiring peaks (`17` active hires in `2018` and `14` in `2022`, tapering to `4/year` in `2023–2024`). Following `7` immediate 2025 retirements (`IDR 61M/month`, including the `General Manager` of Production), departures dip to `1` per year in `2026–2027` before accelerating to `2` in `2028` (`IDR 32M/month`), `5` in `2029` (`IDR 27M/month`), and `2` high-cost roles in `2030` (`IDR 47M/month`), signaling an urgent need for proactive succession pipelines.

### Slide 10 — Employment Status & KPI Disparity

![Slide 10 — Employment Status & KPI Disparity](screenshots/Slide%2010.webp)

A head-to-head comparison reveals that `Karyawan Tetap` (`n = 85`) achieve an average KPI of `79.75%` (`median 81%`, `23.53%` Poor, `16` bonus qualifiers receiving `IDR 184M`), significantly outperforming `Kontrak` employees (`n = 38`, `75.05%` average, `median 74.5%`, `31.58%` Poor, `3` bonus qualifiers; Mann-Whitney `p = 0.0318`). Concentrated `Poor (<70%)` pockets among `Staff` (`12`) and `Finance` (`6`) or `Data` (`4/6`) highlight where targeted coaching and onboarding reviews are needed without assuming contract status alone causes underperformance.

### Slide 11 — Salary Burden vs. Bonus Signals

![Slide 11 — Salary Burden vs. Bonus Signals](screenshots/Slide%2011.webp)

This dual-panel compensation visual contrasts base salary concentration against performance bonus payouts across the 7 job levels. While `General Managers` absorb `25.80%` of monthly base payroll (`IDR 275M`) and the `28` managerial/executive staff absorb `53.19%` (`IDR 567M`), zero `GM`, `Junior Manager`, or `CEO` employees cleared the `>90%` KPI threshold—causing `53.73%` (`IDR 108M`) of the `IDR 201M` bonus pool to flow to just `3` `Senior Managers` (`rho = 0.0821`, `p = 0.3666` between salary and KPI).

### Slide 12 — Three Implications for Management Agenda

![Slide 12 — Three Implications for Management Agenda](screenshots/Slide%2012.webp)

Three executive callout cards translate statistical findings into financial and talent implications: `IDR 222M/month` (`IDR 2.66B/year`) in base salary currently funds `32` employees in the `Poor (<70%)` KPI tier, `36` `Good (>80%–90%)` performers receive `IDR 0` under the rigid all-or-nothing `>90%` bonus cutoff, and `15` of `19` bonus winners (`78.95%`) sit in `Senior Staff` (`8`) and `Supervisor` (`7`) roles—forming a strong internal promotion bench.

### Slide 13 — Five Priority Action Roadmap

![Slide 13 — Five Priority Action Roadmap](screenshots/Slide%2013.webp)

An execution roadmap prioritizes five concrete initiatives across `P1` (immediate) and `P2` (medium-term) horizons: `01` structured 2025–2026 retirement succession for `GM Production` and `3` supervisors, `02` 90-day Performance Improvement Plans for `32` Poor KPI staff, `03` calibration of `GM/JM` KPI targets and tiered bonus bands, `04` permanent conversion review for `3` high-performing contractors alongside evaluation of `12` Poor contractors, and `05` data hygiene SOPs enforcing `No ID` keys and exact lookups.

### Slide 14 — Managing the 2026 Workforce as a Portfolio

![Slide 14 — Managing the 2026 Workforce as a Portfolio](screenshots/Slide%2014.webp)

This closing framework consolidates workforce governance into four quarterly monitoring pillars: **Headcount & Mobility**, **KPI Distribution**, **Payroll & Bonus**, and **Retirement Risk**. Reviewing all four pillars on a consistent quarterly cadence with exception-based triggers and a single reconciled source of truth shifts HR planning from reactive reporting to continuous portfolio management.

### Slide 15 — Appendix: Evidence, Tests & Limitations

![Slide 15 — Appendix: Evidence, Tests & Limitations](screenshots/Slide%2015.webp)

The appendix documents full analytical transparency across four reference blocks: verified answers to `Question 1–7`, exact non-parametric test results (`alpha = 0.05`), `100%` reconciliation against the Excel `Pivot` totals (`123` headcount, `IDR 1.066B` salary, `IDR 201M` bonus, `32` Poor, `7` retirements), and scope caveats noting the cross-sectional design without historical attrition records, small divisional cell sizes (`n = 1–6`), and non-causal association limits.

## Dashboard

The interactive Excel dashboard (`Employee Analytics Dashboard`) equips HR managers and executive stakeholders with self-service filtering across employee demographics, hiring cohorts, and role-level compensation. Built directly inside Microsoft Excel over 11 `Pivot` tables (`GETPIVOTDATA` formulas), the single-canvas interface was exported intact in read-only mode to preserve its exact layout and interactive wiring.

![Employee Analytics Dashboard](dashboard/exports/dashboard_excel_full-page.png)

The full-page canvas (`A1:J41`) is organized into a vertical filter rail on the left (`A1:B41`), top executive KPI cards and individual employee/salary drill-down panels (`C1:J10`), a 7-column employee name selector (`C12:J13`), and a lower analytics grid pairing demographic pie charts (`Gender Distribution`, `Employee Status`), location bars (`Total Employee per Base`), a historical hiring line chart with an interactive timeline (`Recruitment Timeline`), and a vertical salary comparison bar chart (`Total Salary per Position`).

**Key Performance Indicators (KPIs):**
- **Total Employee:** `123` active employees tracked via `COUNT(No ID)` against `Pivot!J15`.
- **Average KPI:** `78.3%` (`0.783008` exact mean) benchmarked against the `>90%` bonus eligibility rule and `<70%` poor-performance threshold.
- **Paid Salary:** `IDR 1,066,000,000` aggregate monthly base payroll (`IDR 12,792,000,000` annualized base).
- **Individual Drill-Down Metrics (`Employee Data` & `Salary`):** Dynamic lookup of selected employee `Name`, `Base`, `Tipe Karyawan`, `Salary`, conditional green-bar `KPI`, and `Bonus` payout (defaulting to `Dodi Nugraha`: `Jakarta`, `Karyawan Tetap`, `IDR 7,000,000` salary, `91%` KPI, `IDR 7,000,000` bonus).

**Interactive Features & Slicers:**
- **5 Vertical Category Slicers:** `Gender` (`Laki-Laki`, `Perempuan`), `Employee Status` (`Karyawan Tetap`, `Kontrak`), `Division` (11 units), `Position` (7 role tiers), and `Base` (6 cities).
- **Horizontal Employee Selector Slicer:** 7-column `Nama Karyawan` slicer (`C12:J13`) enabling rapid individual compensation inspection *(note: `No ID` is recommended as a primary filter key in future versions due to 2 duplicate employee names)*.
- **Interactive Hiring Timeline:** `Mulai Bekerja` (`YEARS` scale, `2000–2024`) filtering `Recruitment Timeline` and connected Pivot visuals dynamically.
- **Cross-Pivot Filtering:** Selections propagate instantaneously across KPI cards, detail tables, and all 5 Pivot Charts.

**Deliverable & Access Links:**
- **Excel Dashboard Workbook:** [Employee Management & Compensation Dataset.xlsx](dashboard/excel/Employee%20Management%20%26%20Compensation%20Dataset.xlsx)
- **Full-Page Export Image:** [dashboard_excel_full-page.png](dashboard/exports/dashboard_excel_full-page.png)

## Key Findings & Insights

- **Jakarta-Centric Permanent Core (`BQ-1`, `BQ-6`):** `75` employees (`60.98%` of total workforce) are permanent staff based in `JAKARTA`, where `88.62%` (`109/123`) of all employees operate. Gender representation is balanced at `54.47%` Male (`67`) and `45.53%` Female (`56`), with no statistically significant difference in KPI (`p = 0.6714`) or rank salary (`p = 0.8041`).
- **Performance Gap Concentrated in Poor Tier & Contract Staff (`BQ-3`, `BQ-8`):** `32` employees (`26.02%`) score in the `Poor (<70%)` KPI tier—representing `IDR 222M/month` in base salary—while only `19` (`15.45%`) exceed `90%`. Permanent staff (`median 81.0%`) significantly outperform contract staff (`median 74.5%`, `p = 0.0318`), with `31.58%` (`12/38`) of contractors scoring below `70%`.
- **Payroll Concentration vs. Zero Executive Bonus Qualification (`BQ-4`, `BQ-5`):** Managerial and executive roles (`28` staff, `22.76%` headcount) account for `53.19%` (`IDR 567M/month`) of base payroll, led by `General Manager` at `25.80%` (`IDR 275M/month`). However, `0` `General Managers`, `0` `Junior Managers`, and `0` `CEO` met the `>90%` KPI requirement, leaving `53.73%` (`IDR 108M`) of the `IDR 201M` bonus pool concentrated in just `3` `Senior Managers` (`2x` multiplier) and `78.95%` (`15/19`) of bonus winners in `Senior Staff` and `Supervisor` roles.
- **Immediate & Medium-Term Retirement Risk (`BQ-2`):** `7` employees (`5.69%`, `IDR 61M/month` payroll) reach age `>=50` by `2025-12-31`—including `GM Production` (`Erwin Gutawa`, `89%` KPI) and `Supervisor Marketing` (`Rina Dewi`, `91%` KPI)—followed by `11` additional retirements between `2026` and `2030` (peaking at `5` staff in `2029` and `IDR 47M/month` in `2030`).
- **Historical Hiring Waves (`BQ-7`):** Active employee tenure peaks in `2018` (`17` hires) and `2022` (`14` hires), with `2016–2019` accounting for `44.72%` (`55/123`) of the active workforce before slowing to `4` hires/year in `2023–2024`.

| Finding | Evidence / Metric | Interpretation |
|---|---|---|
| Permanent Jakarta Workforce (`BQ-1`) | `75` staff (`60.98%` total; `88.24%` of permanent) | High geographic concentration creates operational dependency on Jakarta HQ |
| Immediate Retirement Exposure (`BQ-2`) | `7` staff `>=50` yrs (`IDR 61M/mo`), `+11` in `2026–2030` | Critical leadership transition needed in Production, Marketing, Finance, IT, and AM |
| Poor KPI Exposure (`BQ-3`) | `32` staff `<70%` (`26.02%`; `IDR 222M/mo` salary) | Over a quarter of payroll supports below-threshold performance, led by `Finance` (`6`) and `Staff` (`12`) |
| Contract vs. Permanent KPI (`BQ-8`) | Permanent `median 81%` vs. Contract `median 74.5%` (`p = 0.0318`) | Indicates potential onboarding, role-fit, or engagement gaps among contract hires |
| Salary vs. Bonus Misalignment (`BQ-4`, `BQ-5`) | `GM` = `25.80%` payroll / `IDR 0` bonus; `3` `Sr. Mgr` = `53.73%` bonus | Rigid `>90%` cliff leaves `36` `Good` staff (`29.27%`) unrewarded and senior leaders unaligned |
| Gender Equity (`BQ-6`, `BQ-8`) | `54.47%` M / `45.53%` F; KPI `p = 0.6714`, Salary `p = 0.8041` | Numerical mean salary gap reflects role mix rather than statistically significant rank disparity |

## Reporting & Business Recommendations

Integrating the statistical evidence and financial exposure highlights five prioritized actions to stabilize operational continuity, lift sub-threshold performance, and modernize compensation and spreadsheet governance:

1. **Execute Structured Succession & Knowledge Transfer for 2025–2026 Retirements (`HIGH`):** Immediately pair `GM Production` (`E0828`) and `Supervisor Marketing` (`E0806`) with high-performing internal candidates from the `Senior Staff` (`8` bonus winners) and `Supervisor` (`7` bonus winners) talent pool for a 2-month handover, while initiating succession mapping for the `11` employees retiring across `2026–2030`.
2. **Launch Targeted 90-Day Performance Improvement Plans (PIPs) (`HIGH`):** Enroll the `32` employees scoring `<70%` KPI into structured coaching—prioritizing `Finance` (`6`), `Production` (`5`), `Data` (`4/6`), and `Customer Service` (`2/2`)—alongside workload and onboarding reviews for the `12` underperforming contract employees.
3. **Recalibrate Managerial KPIs & Introduce Tiered Bonus Bands (`MEDIUM`):** Audit why `0` of `17` `General Managers` and `Junior Managers` exceeded `90%` KPI, and evaluate a tiered incentive curve (e.g., partial multiplier for `Good >85%–90%`) so the `36` `Good` performers (`29.27%`) remain motivated rather than receiving `IDR 0`.
4. **Implement Selective Contract-to-Permanent Conversion (`MEDIUM`):** Fast-track permanent conversion offers for the `3` contract employees exceeding `90%` KPI to prevent talent attrition, while establishing clear renewal gates for the `12` contractors remaining below `70%` post-PIP.
5. **Enforce HR Spreadsheet & Data Hygiene Controls (`MEDIUM`):** Institutionalize an update SOP that removes trailing blank rows, corrects `Pengali Haji Bonus` to `Pengali Gaji Bonus`, replaces `VLOOKUP(..., TRUE)` on unsorted `Master Bonus` keys with exact-match lookups (`FALSE` / `INDEX-MATCH`), and switches individual dashboard slicers to `No ID` to eliminate duplicate-name collisions.

## Analysis Presentation

Executive findings, statistical test summaries, and the five-action roadmap are packaged in a 15-slide presentation created in Canva and exported in both editable PowerPoint and portable PDF formats.

- **Deck Coverage:** Cover (`Slide 01`), Executive Summary (`Slide 02`), Business Problems & Decisions (`Slides 03–04`), Workbook Architecture & Data Preparation (`Slides 05–06`), Methodology & 2026 Baseline (`Slides 07–08`), Deep-Dive Findings on Retirement, KPI Gaps & Compensation (`Slides 09–12`), Action Plan & Governance (`Slides 13–14`), and Statistical Appendix & Limitations (`Slide 15`).
- **Editable PowerPoint Deck:** [Employee Workforce Planning, KPI & Compensation Analysis.pptx](presentation/Employee%20Workforce%20Planning,%20KPI%20%26%20Compensation%20Analysis.pptx)
- **PDF Presentation Deliverable:** [Employee Workforce Planning, KPI & Compensation Analysis.pdf](presentation/Employee%20Workforce%20Planning,%20KPI%20%26%20Compensation%20Analysis.pdf)

## Reproducibility & Execution

Follow these steps to reproduce the automated Python data cleaning, feature engineering, Pivot reconciliation, and statistical inference pipeline, or to explore the interactive Excel dashboard:

1. **Clone the repository and navigate to the project root:**
   ```bash
   git clone https://github.com/weztcy/Employee-Workforce-Planning-KPI-Compensation-Analysis.git
   cd "Employee Workforce Planning, KPI & Compensation Analysis"
   ```
2. **Create a Python virtual environment and install analytical dependencies:**
   ```bash
   python -m venv .venv
   # Windows PowerShell:
   .venv\Scripts\Activate.ps1
   pip install pandas numpy scipy
   ```
3. **Run the reproducible analysis script (reads raw `.xlsx` in read-only mode and regenerates CSV/JSON outputs):**
   ```bash
   python scripts/analyze_workforce_data.py
   ```
4. **Explore the interactive Excel Dashboard:**
   - Open `dashboard/excel/Employee Management & Compensation Dataset.xlsx` in Microsoft Excel.
   - Enable editing/content if prompted and use the left-hand slicers (`Gender`, `Employee Status`, `Division`, `Position`, `Base`), the `Nama Karyawan` grid, or the `Mulai Bekerja` Timeline to filter KPIs and Pivot Charts dynamically without altering the underlying `Pivot` formulas.

## Contributing

Contributions, analytical reviews, and reproducibility enhancements are welcome. Please follow this standard workflow when submitting changes:

1. Fork the repository.
2. Create a feature branch for your change (`git checkout -b feature/your-feature`).
3. Make your changes while keeping the raw dataset and Excel `Dashboard` intact.
4. Validate your changes by re-running `python scripts/analyze_workforce_data.py` and verifying `Pivot` reconciliation checks pass with zero mismatches.
5. Commit and push the branch to your fork.
6. Open a pull request with a clear explanation of the analytical or documentation update.

## License

This project is licensed under the MIT License.
See the [LICENSE](LICENSE) file for details.

## Author & Contact

**Yohanes Dimas Pratama**

- GitHub: [github.com/weztcy](https://github.com/weztcy)
- Portfolio: [yohanesdimas.com](https://yohanesdimas.com)
- LinkedIn: [linkedin.com/in/yohanes-dimas](https://www.linkedin.com/in/yohanes-dimas)
