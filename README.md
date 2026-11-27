# Employee Workforce Planning, KPI & Compensation Analysis

![Project Banner](screenshots/banner.webp)

![Project Type](https://img.shields.io/badge/Project_Type-Hybrid_Analytics-blue)
![Primary Language](https://img.shields.io/badge/Primary_Language-Python_%2F_Excel_Formulas-blue)
![Analytics Tools](https://img.shields.io/badge/Analytics_Tools-Microsoft_Excel_%7C_SciPy-orange)
![Data Processing](https://img.shields.io/badge/Data_Processing-Pandas_%7C_NumPy_%7C_PivotTables-informational)
![Visualization Tools](https://img.shields.io/badge/Visualization_Tools-Excel_Pivot_Charts_%7C_Canva-purple)
![Dashboard Platform](https://img.shields.io/badge/Dashboard_Platform-Excel_Dashboard-red)
![Dataset Format](https://img.shields.io/badge/Dataset_Format-XLSX_%2F_CSV_%2F_JSON-green)
![Project Status](https://img.shields.io/badge/Project_Status-Completed-success)
![Project Year](https://img.shields.io/badge/Project_Year-2026-blue)
![License](https://img.shields.io/badge/License-MIT-yellow)

## Project Overview

This project delivers an end-to-end workforce planning, Key Performance Indicator (KPI), and compensation analysis across 123 active employees spanning 11 divisions, 7 hierarchical job levels, and 6 operational locations in Indonesia. Built as a hybrid analytics workflow combining the existing interactive Microsoft Excel PivotTable dashboard with a reproducible Python data audit and non-parametric statistical testing pipeline, it transforms raw human resources records into executive-ready succession, performance management, and payroll optimization decisions.

## Business Understanding

Leadership requires consolidated visibility into headcount distribution, near-term retirement exposure, KPI disparities, and compensation efficiency to align workforce budgets with measurable operational output as of the reference date `2025-12-31`. While an interactive Excel dashboard already surfaces headline metrics, strategic decisions require deeper statistical validation, cross-table integrity checks, and targeted action plans addressing performance gaps and upcoming leadership transitions.

- **Headcount & Retirement Risk (`BQ-1`, `BQ-2`):** Determine permanent staffing concentration in Jakarta (`Base JAKARTA`) and quantify retirement exposure at age 50 by `2025-12-31` alongside a 2026–2030 succession forecast.
- **Performance Gap Identification (`BQ-3`):** Measure the volume and organizational distribution of employees in the `Poor (< 70%)` KPI tier to prioritize structured coaching and Performance Improvement Plans (PIPs).
- **Compensation & Bonus Alignment (`BQ-4`, `BQ-5`):** Audit base salary contribution across job grades and evaluate bonus payouts under the strict `KPI > 90%` threshold defined in `Master Bonus`.
- **Demographic & Historical Context (`BQ-6`, `BQ-7`, `BQ-8`):** Examine gender balance, historical hiring cohorts (`2000–2024`), and statistically test whether KPI or salary differs significantly across employment status, gender, division, age, or tenure.
- **Data Hygiene & Workbook Integrity (`BQ-9`):** Identify trailing blank rows, formula risks, and identifier ambiguities without modifying the original Excel dashboard structure.

## Dataset & Data Sources

The primary data source is a structured multi-sheet Excel workbook (`Employee Management & Compensation Dataset.xlsx`) containing one employee fact table (`Data Karyawan`), four master lookup tables (`Master Position`, `Master Gender`, `Master Salary`, `Master Bonus`), one analytical prompt sheet (`Question`), one PivotTable aggregation layer (`Pivot`), and the existing interactive `Dashboard`. Reproducible Python processing outputs cleaned and feature-engineered CSV derivatives alongside a machine-readable JSON audit summary.

| Dataset | Source | Period | Rows | Columns | Format |
|---|---|---|---|---|---|
| `Employee Management & Compensation Dataset.xlsx` | Internal HR Workbook (`8` sheets) | Snapshot `2025-12-31` (hires `2000–2024`) | 123 active (`137` XML rows incl. `12` blank) | 17 | XLSX |
| `Master Position` / `Salary` / `Bonus` / `Gender` | Reference lookup tabs in source workbook | Static master tables | 123 / 7 / 7 / 2 | 2–3 | XLSX |
| `data_karyawan_cleaned.csv` | Python cleaning pipeline (`analyze_workforce_data.py`) | Snapshot `2025-12-31` | 123 | 17 | CSV |
| `data_karyawan_transformed.csv` | Python feature engineering pipeline | Snapshot `2025-12-31` | 123 | 35 | CSV |
| `analysis_summary.json` | Aggregated KPIs, breakdowns & statistical tests | Snapshot `2025-12-31` | — | — | JSON |

## Tech Stack

| Category | Technology | Purpose |
|---|---|---|
| Spreadsheet & BI | Microsoft Excel | Source workbook, lookup formulas (`VLOOKUP`, `INDEX/MATCH`), `11` PivotTables, `6` Slicers, `1` Timeline, and interactive `Dashboard` |
| Programming Language | Python | Automated XML workbook extraction, data cleaning, feature engineering, Pivot reconciliation, and statistical analysis |
| Data Manipulation | Pandas & NumPy | Tabular data cleaning, cross-table integrity validation, cohort aggregations, and derived KPI feature computation |
| Statistical Analysis | SciPy | Non-parametric hypothesis tests (Mann-Whitney $U$, Kruskal-Wallis $H$, Spearman rank correlation $\rho$, Chi-Square $\chi^2$) |
| Export & Rendering | PySide6 & Pillow | High-resolution read-only rendering of exported Excel dashboard PDF to `dashboard_excel_full-page.png` and presentation verification |
| Presentation Design | Canva | Executive 15-slide visual storytelling deck exported to editable `.pptx` and `.pdf` deliverables |

## Analytical Workflow

All ten standard analytical workflow stages were executed end-to-end, documented across dedicated Markdown reports in `reports/`, and reconciled 100% against the workbook's `Pivot` sheet.

| No. | Workflow | Status | Documentation |
|---:|---|---|---|
| 1 | Business Understanding | Mandatory (Completed) | [01. Business Understanding.md](reports/01.%20Business%20Understanding.md) |
| 2 | Data Understanding & Inspection | Mandatory (Completed) | [02. Data Understanding.md](reports/02.%20Data%20Understanding.md) |
| 3 | Data Profiling & Quality Assessment | Mandatory (Completed) | [03. Data Profiling & Quality Assessment.md](reports/03.%20Data%20Profiling%20%26%20Quality%20Assessment.md) |
| 4 | Data Cleaning | Conditional (Performed) | [04. Data Cleaning.md](reports/04.%20Data%20Cleaning.md) |
| 5 | Data Transformation & Preparation | Conditional (Performed) | [05. Data Transformation.md](reports/05.%20Data%20Transformation.md) |
| 6 | Exploratory Data Analysis (EDA) | Mandatory (Completed) | [06. Exploratory Data Analysis.md](reports/06.%20Exploratory%20Data%20Analysis.md) |
| 7 | Statistical Analysis | Conditional (Performed) | [07. Data Analysis.md](reports/07.%20Data%20Analysis.md) |
| 8 | Data Visualization | Mandatory (Completed) | [08. Data Visualization.md](reports/08.%20Data%20Visualization.md) |
| 9 | Insight Generation & Interpretation | Mandatory (Completed) | [09. Business Insights & Recommendations.md](reports/09.%20Business%20Insights%20%26%20Recommendations.md) |
| 10 | Reporting & Business Recommendation | Mandatory (Completed) | [10. Data Analysis Presentation.md](reports/10.%20Data%20Analysis%20Presentation.md) |

## Data Cleaning

Data profiling across all `137` XML rows in `Data Karyawan` revealed `123` valid employee records (`100%` cell completeness) alongside `12` trailing blank rows (`rows 126–137`) and `14` formatted blank rows in `Master Position` (`rows 125–138`). Because the raw Excel workbook and dashboard had to remain untouched, all cleaning rules were codified deterministically into `scripts/analyze_workforce_data.py` to generate `dataset/data_karyawan_cleaned.csv`.

| Issue ID | Issue Description | Affected Scope | Volume | Resolution |
|---|---|---|---:|---|
| `CLN-01` | Trailing completely blank rows inflating table range | `Data Karyawan` rows `126–137` | 12 rows | Removed during extraction; `123` active records retained |
| `CLN-02` | Trailing formatted blank rows in lookup sheet | `Master Position` rows `125–138` | 14 rows | Filtered out when loading master position lookup table |
| `CLN-03` | Header spelling typo in bonus multiplier column | Column `P2` (`Pengali Haji Bonus`) | 1 column | Renamed to `Pengali Gaji Bonus` in cleaned/transformed CSVs |
| `CLN-04` | Excel serial date encoding | `Mulai Bekerja`, `Tanggal Lahir` | 123 rows | Converted via 1900 date epoch (`1899-12-30`) to ISO `YYYY-MM-DD` |
| `CLN-05` | Potential leading/trailing whitespace & duplicate names | String columns & `Nama Karyawan` | 2 shared names | Applied `.str.strip()` (`0` whitespace issues); retained both records using `No ID` as primary key |

1. Read `dataset/Employee Management & Compensation Dataset.xlsx` in read-only XML mode, preserving original workbook integrity.
2. Exclude header row 2, reference date cell `O1` (`2025-12-31`), and the `12` completely empty trailing rows (`126–137`).
3. Trim leading and trailing spaces across all 10 categorical/text fields and enforce explicit numeric types (`float` for KPI, `int` for monetary and age fields).
4. Cross-validate every record against `Master Position`, `Master Salary`, `Master Bonus`, and `Master Gender`, confirming `0` referential mismatches.
5. Export the verified `123 × 17` dataset to `dataset/data_karyawan_cleaned.csv` and reconcile totals (`IDR 1,066,000,000` salary, `IDR 201,000,000` bonus, `78.30%` average KPI) against the `Pivot` sheet.

## Data Transformation & Preparation

To support multi-dimensional segmentation, exact retirement verification, and non-parametric testing, `16` engineered columns (plus `2` title-cased helper labels) were appended to produce `dataset/data_karyawan_transformed.csv` (`123` rows × `35` columns).

| Feature Group | Derived Columns | Transformation Logic | Analytical Purpose |
|---|---|---|---|
| Temporal & Tenure | `Tahun_Masuk`, `Tahun_Lahir`, `Masa_Kerja_Tahun` | Extracted year & elapsed years from `Mulai Bekerja` to `2025-12-31` (`/ 365.25`) | Historical hiring cohorts and tenure correlation |
| Retirement Audit | `Usia_Exact_2025`, `Usia_Floor_2025`, `Status_Pensiun_2025_ExcelRound`, `Status_Pensiun_2025_ExactFloor`, `Tahun_Capai_Usia_50` | Exact fractional and floor age on `2025-12-31` plus `Tahun_Lahir + 50` | Reconcile Excel `ROUND(YEARFRAC)` (`7` retirees) and forecast `2026–2030` |
| KPI & Bonus | `KPI_Persen`, `KPI_Category`, `Eligible_Bonus` | Tiered KPI bins (`Poor <70%`, `Fair 70%–80%`, `Good >80%–90%`, `Excellent >90%`) | Identify coaching targets and bonus eligibility (`KPI > 90%`) |
| Compensation | `Total_Kompensasi_Dengan_Bonus`, `Total_Gaji_Tahunan_Base`, `Total_Kompensasi_Tahunan_Est` | `Gaji + Bonus Gaji`, `Gaji × 12`, and `(Gaji × 12) + Bonus Gaji` | Measure monthly vs. annualized base and incentive burden |
| Hierarchy & Bins | `Jabatan_Level`, `Kelompok_Level`, `Kelompok_Usia`, `Kategori_Masa_Kerja`, `Base_Title`, `Tempat_Title` | Ordinal rank `1` (`Staff`) to `7` (`CEO`), demographic bands, Title Case | Ordinal correlation and executive vs. operational comparisons |

1. Parse `Mulai Bekerja` and `Tanggal Lahir` into datetime objects anchored to `O1 = 2025-12-31`.
2. Verify whether Excel's rounded age formula (`ROUND(YEARFRAC(...),0)`) alters retirement headcount relative to exact completed years (`Usia_Floor_2025`); both yield exactly `7` employees aged `>= 50`.
3. Map `KPI Performance` into four discrete performance tiers aligned with the `Question` sheet (`< 70%`) and `Master Bonus` (`> 90%`).
4. Encode `Jabatan` into an ordinal hierarchy (`1–7`) and group `Jabatan_Level >= 4` as `Managerial & Executive`.
5. Export the enriched `123 × 35` table to `dataset/data_karyawan_transformed.csv` and pre-compute group aggregates into `dataset/analysis_summary.json`.

## Statistical Analysis

Because base salary (`skewness = +1.9314`), bonus (`skewness = +5.2125`), and tenure (`skewness = +1.1251`) deviate substantially from normality and job levels are ordinal, formal hypothesis testing ($\alpha = 0.05$, $n = 123$) relies on distribution-free non-parametric methods implemented via `scipy.stats`.

| Hypothesis / Test | Test Method | Statistic | $p$-value | Outcome ($\alpha = 0.05$) |
|---|---|---:|---:|---|
| `KPI`: `Karyawan Tetap` vs. `Kontrak` | Mann-Whitney $U$ | $U = 2007.5$ | `0.0318` | **Significant** (`Tetap` median `81.0%` > `Kontrak` `74.5%`) |
| `Gaji`: `Karyawan Tetap` vs. `Kontrak` | Mann-Whitney $U$ | $U = 1748.0$ | `0.4559` | Not significant |
| `KPI`: `Laki-Laki` vs. `Perempuan` | Mann-Whitney $U$ | $U = 1792.0$ | `0.6714` | Not significant (gender performance parity) |
| `Gaji`: `Laki-Laki` vs. `Perempuan` | Mann-Whitney $U$ | $U = 1924.0$ | `0.8041` | Not significant (rank salary parity across genders) |
| `KPI` across `11 Divisions` | Kruskal-Wallis $H$ | $H = 9.7331$ | `0.4642` | Not significant (small sub-samples $n = 2–24$) |
| `Gaji` across `11 Divisions` | Kruskal-Wallis $H$ | $H = 7.5141$ | `0.6762` | Not significant |
| `KPI` across `7 Positions` | Kruskal-Wallis $H$ | $H = 4.3486$ | `0.5004` | Not significant |
| `Gender` vs. `Employment Status` | Chi-Square ($\chi^2$) | $\chi^2 = 0.0061$ | `0.9378` | Independent |
| `Usia_Exact_2025` vs. `Gaji` | Spearman Rank ($\rho$) | $\rho = +0.1915$ | `0.0338` | **Weak positive correlation** |
| `KPI Performance` vs. `Gaji` | Spearman Rank ($\rho$) | $\rho = +0.0821$ | `0.3666` | No significant correlation |
| `KPI Performance` vs. `Masa_Kerja_Tahun` | Spearman Rank ($\rho$) | $\rho = -0.0094$ | `0.9176` | No correlation |

```python
# Non-parametric group comparisons and rank correlations from scripts/analyze_workforce_data.py
r_kpi_gaji, p_kpi_gaji = stats.spearmanr(df_tx["KPI Performance"], df_tx["Gaji"])
r_usia_gaji, p_usia_gaji = stats.spearmanr(df_tx["Usia_Exact_2025"], df_tx["Gaji"])

g_tetap = df_tx[df_tx["Tipe Karyawan"] == "Karyawan Tetap"]
g_kontrak = df_tx[df_tx["Tipe Karyawan"] == "Kontrak"]
u_status_kpi, p_status_kpi = stats.mannwhitneyu(
    g_tetap["KPI Performance"], g_kontrak["KPI Performance"], alternative="two-sided"
)

div_groups_kpi = [grp["KPI Performance"].values for _, grp in df_tx.groupby("Divisi")]
kw_div_kpi, p_div_kpi = stats.kruskal(*div_groups_kpi)
```

## Data Dictionary

| Column | Type | Source / Formula | Description | Domain / Range |
|---|---|---|---|---|
| `No ID` | String | Input (Primary Key) | Unique employee identifier (`E` / `N` prefix) | `123` unique IDs |
| `Nama Karyawan` | String | Input | Full name of employee | `121` unique names (`2` shared) |
| `Base` | String | Input | Operational office city | `JAKARTA`, `BANDUNG`, `MEDAN`, `SURABAYA`, `MALANG`, `DENPASAR` |
| `Tipe Karyawan` | String | Input | Employment contract classification | `Karyawan Tetap` (`85`), `Kontrak` (`38`) |
| `Mulai Bekerja` | Date | Input (ISO `YYYY-MM-DD`) | Employee hire date | `2000-03-13` to `2024-03-01` |
| `Agama` | String | Input | Recorded religion | `Islam`, `Kristen`, `Katolik` |
| `Jenis Kelamin` | String | Input | Gender code | `M`, `F` |
| `Tempat` | String | Input | Place of birth | `45` unique Indonesian cities |
| `Tanggal Lahir` | Date | Input (ISO `YYYY-MM-DD`) | Date of birth | `1970-05-29` to `2000-06-16` |
| `KPI Performance` | Float | Input | Performance evaluation score | `0.60` to `1.00` (`60%–100%`) |
| `Divisi` | String | `Master Position` lookup | Organizational division | `11` divisions |
| `Jabatan` | String | `Master Position` lookup | Hierarchical job title | `Staff` to `CEO` (`7` levels) |
| `Gaji` | Integer | `Master Salary` lookup | Monthly base salary (`IDR`) | `4,000,000` to `40,000,000` |
| `Jenis Kelamin (Detail)` | String | `Master Gender` lookup | Full gender label | `Laki-Laki`, `Perempuan` |
| `Usia` | Integer | `ROUND(YEARFRAC(I,O1),0)` | Rounded age on `2025-12-31` | `26` to `56` years |
| `Pengali Gaji Bonus` | Integer | `Master Bonus` if `KPI > 0.90` | Bonus multiplier (`2` Managerial+, `1` Staff–Spv, `0` otherwise) | `0`, `1`, `2` |
| `Bonus Gaji` | Integer | `Pengali Gaji Bonus × Gaji` | Performance bonus payout (`IDR`) | `0` to `36,000,000` |
| `KPI_Category` | String | Engineered | Discrete KPI tier | `Poor (<70%)`, `Fair`, `Good`, `Excellent (>90%)` |
| `Usia_Floor_2025` | Integer | Engineered | Exact completed age as of `2025-12-31` | `25` to `55` years |
| `Masa_Kerja_Tahun` | Float | Engineered | Exact tenure in years as of `2025-12-31` | `1.83` to `25.80` years |

## Data Pipeline & ETL

The analytical pipeline separates the preserved Excel presentation layer from a deterministic Python ETL workflow that parses the raw OOXML workbook directly, enforces schema cleaning, engineers analytical features, and exports verified JSON and CSV outputs.

```mermaid
flowchart LR
    A["Source Workbook (.xlsx)"] --> B["XML Sheet Parser (Read-Only)"]
    B --> C["Data Cleaning (Drop 12 Blank Rows & Trim)"]
    C --> D["Cross-Table Validation (4 Master Sheets)"]
    D --> E["data_karyawan_cleaned.csv (123 x 17)"]
    E --> F["Feature Engineering (16 Derived Columns)"]
    F --> G["data_karyawan_transformed.csv (123 x 35)"]
    G --> H["Non-Parametric Tests & Pivot Reconciliation"]
    H --> I["analysis_summary.json"]
    A --> J["Excel Pivot & Dashboard Layer (Preserved)"]
```

## Dashboard

The interactive Excel `Employee Analytics Dashboard` provides HR leadership and finance stakeholders with unified visibility into headcount composition, hiring trends, salary distribution by position, and individual employee compensation profiles. Built natively inside `Employee Management & Compensation Dataset.xlsx`, the single-canvas dashboard (`A1:J41`) is preserved intact and exported in read-only mode at 300 DPI.

![Employee Analytics Dashboard](dashboard/exports/dashboard_excel_full-page.png)

The full-page dashboard arranges five vertical filter slicers along the left navigation rail (`Gender`, `Employee Status`, `Division`, `Position`, `Base`), three executive KPI summary cards and two individual lookup panels (`Employee Data` and `Salary`) across the top banner, a horizontal 7-column `Nama Karyawan` selector in the upper-middle band, and a balanced two-column visual grid below displaying demographic compositions, regional headcount, historical recruitment trends, and salary spend by position.

**Key Performance Indicators (KPIs):**
- **Total Employee (`123`):** Active headcount across all 11 divisions and 6 operational bases (`Pivot!J15`).
- **Average KPI (`78.3%`):** Workforce-wide mean KPI score (`0.783008` in `Pivot!I15`), benchmarked against the `< 70%` Poor threshold and `> 90%` bonus cutoff.
- **Paid Salary (`IDR 1,066,000,000`):** Aggregate monthly base payroll expenditure across all 123 active employees (`Pivot!H15`).
- **Individual Compensation Cards:** Dynamic lookup displaying selected employee `Name`, `Base`, `Tipe Karyawan`, `Salary`, `KPI` (with conditional green data bar), and `Bonus` (`Pivot!H3:M4`).

**Interactive Features & Slicers:**
- **Vertical Multi-Dimensional Slicers (`5`):** Interactive filtering by `Jenis Kelamin (Detail)`, `Tipe Karyawan`, `Divisi`, `Jabatan`, and `Base`.
- **Horizontal Employee Selector (`1`):** Seven-column `Nama Karyawan` slicer for inspecting individual salary, KPI, and bonus eligibility (note: `No ID` is recommended for unique disambiguation of two shared names).
- **Recruitment Timeline (`1`):** Year-level timeline control (`Mulai Bekerja`, `2000–2024`) dynamically filtering the `Recruitment Timeline` line chart and linked Pivot visuals.
- **Cross-Visual Filtering:** PivotCache synchronization automatically updates KPI cards, detail tables, and all five Pivot Charts upon any slicer selection.

**Deliverable & Live Access:**
- **Dashboard Source Workbook:** [Employee Management & Compensation Dataset.xlsx](dashboard/excel/Employee%20Management%20&%20Compensation%20Dataset.xlsx)
- **Full-Page Dashboard Export (300 DPI PNG):** [dashboard_excel_full-page.png](dashboard/exports/dashboard_excel_full-page.png)

## Data Visualizations

Beyond the operational Excel dashboard, the analytical storytelling and statistical findings are synthesized across 15 structured executive slides (`Slide 01.webp` through `Slide 15.webp`), guiding stakeholders from business framing and methodology to quantitative compensation diagnostics and prioritized action plans:

### Slide 01 — Cover Slide: Employee Workforce Planning, KPI & Compensation Analysis

![Slide 01 — Cover Slide: Employee Workforce Planning, KPI & Compensation Analysis](screenshots/Slide%2001.webp)

The opening cover slide establishes the project title, analysis year (`2026`), and authorship (`Yohanes Dimas Pratama`, Data Analyst) against a dark-mode corporate analytics backdrop. It frames the engagement as an integrated diagnostic uniting workforce capacity planning, performance distribution, and compensation governance for executive decision-makers.

### Slide 02 — Executive Summary: Four Headline Workforce Signals

![Slide 02 — Executive Summary: Four Headline Workforce Signals](screenshots/Slide%2002.webp)

This summary slide distills the entire investigation into four high-impact KPI pillars: `123` active employees (`85` permanent, `75` in Jakarta, `38` contract), `78.30%` average KPI (`32` Poor vs. `19` bonus-eligible), `IDR 1.066B` monthly base salary plus `IDR 201M` bonus (`53.73%` concentrated in `3` Senior Managers), and `7` employees reaching age `>= 50` in 2025 alongside `11` projected retirees for `2026–2030`. It gives leadership an immediate quantitative snapshot before diving into granular evidence.

### Slide 03 — Four Interlocking Workforce Challenges

![Slide 03 — Four Interlocking Workforce Challenges](screenshots/Slide%2003.webp)

This conceptual flow diagram illustrates why workforce capacity, KPI disparities across employment status, concentrated incentive payouts, and retirement succession risks cannot be managed in isolation. It highlights that without a single reconciled analytical baseline, headcount budgeting, performance coaching, and leadership succession risk operating at cross-purposes.

### Slide 04 — Strategic Decision Framework: Plan, Perform, Pay & Protect

![Slide 04 — Strategic Decision Framework: Plan, Perform, Pay & Protect](screenshots/Slide%2004.webp)

This visual translates project objectives into four actionable decision pillars: `PLAN` (active capacity and retirement risk mapping), `PERFORM` (KPI distribution across contract types), `PAY` (salary and bonus concentration), and `PROTECT` (critical role succession and knowledge transfer). Each pillar maps directly to the business questions (`BQ-1` through `BQ-8`) defined during scoping.

### Slide 05 — Workbook Architecture & Two-Layer Data Scope

![Slide 05 — Workbook Architecture & Two-Layer Data Scope](screenshots/Slide%2005.webp)

This architecture diagram documents the relational structure of the 8-worksheet source workbook, connecting the primary `Data Karyawan` transaction layer to four master reference tables (`Master Position`, `Master Gender`, `Master Salary`, and `Master Bonus`). By explicitly mapping `123` employee IDs across `11` divisions and `7` standardized pay grades (`IDR 4M–40M`), the visual establishes full audit traceability.

### Slide 06 — Four-Step Data Quality & Preparation Pipeline

![Slide 06 — Four-Step Data Quality & Preparation Pipeline](screenshots/Slide%2006.webp)

This process flow summarizes the quality gates applied prior to analysis: schema and duplicate auditing, removal of `12` trailing blank rows (`rows 126–137`), engineering of `16` analytical features (exact ages, tenure, KPI tiers, and annual compensation estimates), and 100% numeric reconciliation against Excel's `Pivot` sheet. Separating these checks prevents administrative noise from distorting headcount or KPI baselines.

### Slide 07 — Multi-Layered Analytical Methodology & Triangulation

![Slide 07 — Multi-Layered Analytical Methodology & Triangulation](screenshots/Slide%2007.webp)

This methodology slide outlines the four complementary analytical techniques applied to validate findings from multiple angles: descriptive profiling, PivotTable reconciliation (preserving the original dashboard), Pareto cost concentration analysis, and non-parametric hypothesis testing (`Mann-Whitney U`, `Kruskal-Wallis H`, `Spearman rho`, and `Chi-Square`). Triangulating across methods ensures recommendations rest on verified statistical evidence rather than raw averages.

### Slide 08 — 2026 Organizational Baseline Across Capacity, KPI & Payroll

![Slide 08 — 2026 Organizational Baseline Across Capacity, KPI & Payroll](screenshots/Slide%2008.webp)

This baseline scorecard consolidates core organizational dimensions: `123` active employees (`85` permanent, `75` Jakarta permanent, `38` contract), `78.30%` mean KPI (`79.0%` median, `32` Poor, `19` Excellent), balanced gender representation (`67` male / `56` female, $p = 0.6714$), and `IDR 1.066B` monthly salary (`IDR 12.792B` annual base, `IDR 12.993B` estimated total compensation with bonuses). It serves as the reference benchmark for quarterly HR governance.

### Slide 09 — Historical Recruitment Waves & 2025–2030 Retirement Horizon

![Slide 09 — Historical Recruitment Waves & 2025–2030 Retirement Horizon](screenshots/Slide%2009.webp)

This timeline visual tracks upcoming retirement exposure from `2025` through `2030` alongside historical hiring peaks (`17` hires in `2018` and `14` in `2022`, tapering to `4` per year in `2023–2024`). It reveals an immediate `2025` cohort of `7` employees aged `>= 50` (`IDR 61M/month`, including the `General Manager Production`), followed by `11` additional retirements over `2026–2030` peaking at `5` employees in `2029` and `IDR 47M/month` payroll impact in `2030`.

### Slide 10 — KPI Disparity Between Permanent & Contract Employees

![Slide 10 — KPI Disparity Between Permanent & Contract Employees](screenshots/Slide%2010.webp)

This side-by-side comparison contrasts `Karyawan Tetap` (`85` employees, mean KPI `79.75%`, median `81.0%`, `23.53%` Poor, `16` bonus qualifiers) against `Kontrak` (`38` employees, mean KPI `75.05%`, median `74.5%`, `31.58%` Poor, `3` bonus qualifiers). While the Mann-Whitney $U$ test confirms a statistically significant performance gap ($p = 0.0318$), the slide notes that employment status is associative rather than causal and highlights `Poor` clusters in `Staff` (`12`), `Finance` (`6`), and `Data` (`4/6`).

### Slide 11 — Base Salary Burden vs. Bonus Concentration Signal

![Slide 11 — Base Salary Burden vs. Bonus Concentration Signal](screenshots/Slide%2011.webp)

This comparative visual exposes a structural misalignment between fixed payroll and performance incentives: `28` managerial and executive employees (`22.76%` of headcount) absorb `53.19%` (`IDR 567M/month`) of base salaries—led by `General Manager` at `25.80%` (`IDR 275M`)—yet `0` General Managers, `0` Junior Managers, and `0` CEOs achieved the `> 90%` bonus cutoff. Meanwhile, `53.73%` (`IDR 108M`) of the `IDR 201M` bonus pool flowed to just `3` `Senior Managers`, and Spearman correlation confirms no significant link between salary and KPI ($\rho = 0.0821, p = 0.3666$).

### Slide 12 — Three Management Implications for Compensation & Talent

![Slide 12 — Three Management Implications for Compensation & Talent](screenshots/Slide%2012.webp)

This implication breakdown translates empirical patterns into financial and talent priorities: `IDR 222M/month` (`IDR 2.66B/year`) in fixed payroll currently funds `32` employees in the `Poor (< 70%)` tier, `36` solid performers in the `Good (> 80%–90%)` tier receive `IDR 0` under the binary `> 90%` cutoff, and `15` of `19` bonus recipients (`78.95%`) sit in `Senior Staff` (`8`) and `Supervisor` (`7`) roles—forming a strong internal succession pipeline.

### Slide 13 — Five-Point Priority Action Plan & Ownership Roadmap

![Slide 13 — Five-Point Priority Action Plan & Ownership Roadmap](screenshots/Slide%2013.webp)

This roadmap organizes five concrete recommendations by priority tier, owner, and timeline: `P1` actions cover immediate `2025–2026` succession handover for `GM Production` and `3` supervisors plus a 90-day PIP for the `32` `Poor` performers; `P2` actions cover calibrating `GM`/`JM` KPI targets with tiered incentives, converting `3` high-performing contract staff (`> 90%` KPI), and enforcing `No ID` exact-lookup spreadsheet hygiene.

### Slide 14 — 2026 Portfolio Workforce Governance Rhythm

![Slide 14 — 2026 Portfolio Workforce Governance Rhythm](screenshots/Slide%2014.webp)

This governance visual shifts HR and leadership from one-off reporting to a recurring quarterly review cycle across four integrated pillars: `Headcount & Mobility`, `KPI Distribution`, `Payroll & Bonus`, and `Retirement Risk`. By anchoring reviews to exception-based triggers and a single reconciled dataset, management can monitor PIP recovery and succession readiness continuously throughout `2026`.

### Slide 15 — Appendix: Question Summary, Statistical Tests & Scope Caveats

![Slide 15 — Appendix: Question Summary, Statistical Tests & Scope Caveats](screenshots/Slide%2015.webp)

The closing appendix consolidates exact answers to `Question 1–7`, non-parametric test statistics ($\alpha = 0.05$), 100% Pivot reconciliation checks (`123` headcount, `IDR 1.066B` salary, `IDR 201M` bonus, `32` Poor, `7` retirees), and methodological caveats including the cross-sectional snapshot without attrition history, small divisional sub-samples ($n = 1–6$), and non-causal interpretation.

## Key Findings & Insights

- **Jakarta & Permanent Workforce Concentration:** `88.62%` (`109/123`) of employees operate in `JAKARTA`, and `69.11%` (`85/123`) hold `Karyawan Tetap` status, with `75` permanent employees (`60.98%` of total workforce) stationed in Jakarta (`BQ-1`).
- **Immediate & Mid-Term Retirement Exposure:** Exactly `7` employees (`5.69%`, `IDR 61M/month` payroll) reach or exceed age `50` by `2025-12-31`—including `GM Production` (`E0828`) and `Supervisor Marketing` (`E0806`)—followed by `11` more between `2026` and `2030`, peaking at `5` retirements in `2029` (`BQ-2`).
- **Significant KPI Gap Between Permanent and Contract Staff:** `32` employees (`26.02%`) fall into `Poor (< 70%)` KPI (`BQ-3`), concentrated in `Staff` (`12`) and `Finance` (`6`), while `Karyawan Tetap` (median `81.0%`) significantly outperforms `Kontrak` (median `74.5%`, Mann-Whitney $U = 2007.5, p = 0.0318$).
- **Payroll Concentration vs. Zero Executive Bonus Qualification:** `General Manager` (`25.80%` / `IDR 275M/month`) and managerial+ roles (`53.19%` / `IDR 567M/month`) dominate base payroll (`BQ-4`), yet `0` `CEO`, `General Manager`, or `Junior Manager` staff exceeded `90%` KPI; `53.73%` (`IDR 108M`) of the `IDR 201M` bonus pool went to `3` `Senior Managers` (`BQ-5`).
- **Demographic Equity & Recruitment Waves:** Gender representation is balanced (`54.47%` male / `45.53%` female, `BQ-6`) with no statistically significant difference in KPI ($p = 0.6714$) or rank salary ($p = 0.8041$), while active hiring cohorts peaked in `2018` (`17` hires) and `2022` (`14` hires) (`BQ-7`).

| Finding | Evidence / Metric | Interpretation |
|---|---|---|
| Permanent Jakarta Base (`BQ-1`) | `75` employees (`60.98%` total; `88.24%` of permanent staff) | Heavy operational reliance on permanent Jakarta headquarters talent |
| 2025 Retirement Cohort (`BQ-2`) | `7` employees `>= 50` yrs (`IDR 61M/month`); `11` more in `2026–2030` | Immediate succession risk in `GM Production` and `3` supervisory roles |
| Poor KPI Concentration (`BQ-3`) | `32` employees (`26.02%`), representing `IDR 222M/month` payroll | Over a quarter of workforce requires targeted coaching/PIP intervention |
| Contract vs. Permanent KPI (`BQ-8`) | Tetap median `81.0%` vs. Kontrak `74.5%` ($p = 0.0318$) | Contract onboarding, role clarity, or engagement requires diagnostic review |
| Salary vs. KPI Decoupling (`BQ-4`, `BQ-8`) | Spearman $\rho = +0.0821$ ($p = 0.3666$); `0/17` GM/JM earn bonus | High fixed compensation in senior tiers does not translate into `> 90%` KPI |
| Bonus Skew & Middle-Tier Pool (`BQ-5`) | `3` Senior Managers = `53.73%` (`IDR 108M`); `15/19` qualifiers in Spv/Sr. Staff | Binary `> 90%` rule excludes `36` `Good` performers; strong internal promotion pool |
| Gender Parity (`BQ-6`, `BQ-8`) | `67` Male (`54.47%`) / `56` Female (`45.53%`); KPI $p = 0.6714$, Salary $p = 0.8041$ | Performance and rank-based pay show statistical parity across genders |

## Reporting & Business Recommendations

Overall, the workforce exhibits solid core capability in middle management (`Senior Manager` mean KPI `83.90%`) and supervisory/senior operational tiers (`15` of `19` bonus earners), alongside statistical gender parity. However, immediate governance action is required to prevent leadership gaps from 2025 retirements, elevate the `26.02%` `Poor KPI` cohort, and realign executive target calibration and incentive design while respecting the cross-sectional nature of the snapshot dataset (no historical attrition records).

1. **Execute Structured 2025–2026 Succession & Knowledge Transfer (High Priority):** Pair `GM Production` (`E0828`) and `Supervisor Marketing` (`E0806`) with ready-now successors drawn from the `15` high-performing (`> 90%` KPI) `Senior Staff` and `Supervisor` talent pool, and map succession pipelines for the `5` projected `2029` retirees.
2. **Launch a 90-Day Performance Improvement Plan & Divisional Audit (High Priority):** Roll out structured coaching for the `32` `Poor (< 70%)` employees—prioritizing `Finance` (`6`), `Production` (`5`), `Data` (`4/6`), and `Customer Service` (`2/2`)—and investigate workload or onboarding gaps among the `12` `Poor`-rated contract staff.
3. **Recalibrate Managerial KPI Targets & Introduce Tiered Incentives (Medium Priority):** Review goal-setting realism for `General Manager` (`0/11` > 90%) and `Junior Manager` (`0/6` > 90%), and evaluate a partial bonus tier (e.g., `85%–90%`) to reward the `36` `Good` performers currently receiving `IDR 0`.
4. **Implement Selective Contract-to-Permanent Conversion (Medium Priority):** Offer permanent conversion pathways to the `3` contract employees achieving `KPI > 90%` to retain top contributors, while reviewing renewal criteria for the `12` contract employees remaining below `70%` post-coaching.
5. **Standardize HR Spreadsheet Governance & Primary Key Hygiene (Medium Priority):** Remove trailing blank rows during periodic refreshes, fix the `Pengali Gaji Bonus` header typo, replace `VLOOKUP(..., TRUE)` with exact matching (`FALSE` / `XLOOKUP`), and transition individual dashboard slicers from `Nama Karyawan` to `No ID` to eliminate collision on duplicate names (`Retno Purnomo`, `Rika Sari`).

## Analysis Presentation

An executive 15-slide presentation deck summarizes the business problem, data audit, methodology, quantitative findings, statistical validation, and prioritized action roadmap for HR, Finance, and Executive Leadership.

- **Deck Coverage:** Executive Summary (`Slide 02`), Business Context & Decision Pillars (`Slides 03–04`), Data Architecture & Cleaning (`Slides 05–06`), Multi-Layered Methodology & Baseline (`Slides 07–08`), Retirement Horizon, KPI Status Gap & Compensation Concentration (`Slides 09–11`), Management Implications, 5-Point Action Plan & Governance Rhythm (`Slides 12–14`), and Statistical Appendix (`Slide 15`).
- **PowerPoint Presentation (`.pptx`):** [Employee Workforce Planning, KPI & Compensation Analysis.pptx](presentation/Employee%20Workforce%20Planning,%20KPI%20%26%20Compensation%20Analysis.pptx)
- **PDF Presentation (`.pdf`):** [Employee Workforce Planning, KPI & Compensation Analysis.pdf](presentation/Employee%20Workforce%20Planning,%20KPI%20%26%20Compensation%20Analysis.pdf)

## Reproducibility & Execution

Because this is a hybrid Excel and Python analytics project, you can explore the interactive dashboard directly in Microsoft Excel and re-run the Python pipeline to regenerate all cleaned CSVs, engineered features, Pivot reconciliation checks, and statistical test outputs.

1. **Clone the repository and open the project directory:**
   ```bash
   git clone https://github.com/weztcy/Employee-Workforce-Planning-KPI-Compensation-Analysis.git
   cd "Employee-Workforce-Planning-KPI-Compensation-Analysis"
   ```
2. **Explore the interactive Excel Dashboard:**
   Open [dashboard/excel/Employee Management & Compensation Dataset.xlsx](dashboard/excel/Employee%20Management%20&%20Compensation%20Dataset.xlsx) in Microsoft Excel, navigate to the `Dashboard` sheet, and use the 5 vertical slicers, the horizontal `Nama Karyawan` slicer, or the `Mulai Bekerja` timeline control to filter KPIs and charts dynamically (use **Data -> Refresh All** if inspecting PivotTables after updates).
3. **Create a Python virtual environment and install dependencies:**
   ```bash
   python -m venv .venv
   .venv\Scripts\activate
   pip install pandas numpy scipy
   ```
4. **Run the reproducible audit, transformation, and statistical testing script:**
   ```bash
   python scripts/analyze_workforce_data.py
   ```
5. **Verify regenerated outputs:**
   Confirm updated outputs in `dataset/data_karyawan_cleaned.csv`, `dataset/data_karyawan_transformed.csv`, and `dataset/analysis_summary.json`, along with console confirmation of zero cross-table mismatches and 100% Pivot reconciliation.

## Contributing

Contributions to improve documentation, analytical scripts, or downstream visualizations are welcome following a standard pull-request workflow:

1. Fork the repository.
2. Create a branch for the change.
3. Make the changes.
4. Validate or test the changes when applicable.
5. Commit and push the branch.
6. Open a pull request with a clear explanation.

## License

This project is licensed under the MIT License.
See the [LICENSE](LICENSE) file for details.

## Author & Contact

**Yohanes Dimas Pratama**

- GitHub: [github.com/weztcy](https://github.com/weztcy)
- Portfolio: [yohanesdimas.com](https://yohanesdimas.com)
- LinkedIn: [linkedin.com/in/yohanes-dimas](https://www.linkedin.com/in/yohanes-dimas)
