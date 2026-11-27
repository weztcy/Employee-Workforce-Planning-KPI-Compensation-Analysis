# Portfolio Project Data — Employee Workforce Planning, KPI & Compensation Analysis

- **Category:** `data-analysis` (`Data Analytics`)
- **Accent Color:** `emerald`
- **Target Assets Folder:** `public/images/projects/employee_workforce_planning_kpi/`
- **Required Local Images:** `banner.webp`, `slide01.webp` .. `slide15.webp`

## TypeScript Data (`ProjectCaseStudy`)

```typescript
{
  "id": "employee-workforce-planning-kpi-compensation-analysis",
  "code": "PRO-61 // DA-01",
  "title": "Employee Workforce Planning, KPI & Compensation Analysis",
  "category": "data-analysis",
  "categoryLabel": "Data Analytics",
  "year": "2026",
  "status": "Completed",
  "accentColor": "emerald",
  "repoUrl": "https://github.com/weztcy/Employee-Workforce-Planning-KPI-Compensation-Analysis",
  "license": "MIT License",
  "banner": "/images/projects/employee_workforce_planning_kpi/banner.webp",
  "summary": "End-to-end HR workforce, KPI, and payroll analytics across 123 employees combining Excel dashboards, Python validation, and statistical testing.",
  "projectDescription": "Hybrid workforce analytics project auditing 123 employee records across 11 divisions and 7 roles. Integrates an interactive Excel dashboard with reproducible Python profiling, Pivot reconciliation, and non-parametric statistical testing to guide succession, KPI coaching, and bonus alignment.",
  "architectureSummary": "8-Sheet Excel Star Schema & Interactive Dashboard -> Python XML Profiling, Cleaning & Feature Pipeline -> Non-Parametric Statistical Testing & Canva Executive Deck",
  "techStack": [
    "Microsoft Excel",
    "Python",
    "Pandas",
    "NumPy",
    "SciPy",
    "Canva"
  ],
  "telemetryMatrix": {
    "projectType": "Hybrid HR & Compensation Analytics",
    "targetPlatform": "Excel Dashboard & Python Pipeline",
    "primaryDomain": "People Analytics & Compensation",
    "architecturePipeline": "XLSX Star Schema to Python Stats & BI",
    "testingAndAudit": "Verified",
    "projectStatus": "Completed",
    "projectYear": "2026"
  },
  "dataAnalyticsProjectInfo": {
    "projectType": "Hybrid HR Workforce & Compensation Study",
    "developmentStatus": "Completed",
    "analysisYear": "2026",
    "dataDomain": "Human Resources & People Analytics",
    "projectCategory": "Data Analytics"
  },
  "dataAnalyticsBusinessContext": "Management requires unified visibility into headcount distribution, retirement exposure at age 50, KPI performance gaps, and payroll efficiency across 11 divisions. Without integrated metrics and clean source tables, succession planning, coaching interventions, and incentive governance risk misalignment.",
  "dataAnalyticsAnalyticalObjectives": [
    {
      "title": "Workforce Capacity & Location Footprint",
      "description": "Quantify permanent versus contract headcount distribution, verify Jakarta permanent staffing (BQ-1), evaluate gender equity (BQ-6), and trace historical recruitment waves (BQ-7).",
      "targetMetric": "123 Active Headcount (75 Permanent Jakarta)"
    },
    {
      "title": "Retirement & Succession Risk Projection",
      "description": "Identify employees reaching the 50-year retirement threshold by 2025-12-31 (BQ-2) and forecast 2026-2030 retirement exposure by division and salary burden.",
      "targetMetric": "7 Immediate Retirements & 2026-2030 Pipeline"
    },
    {
      "title": "KPI Performance & Statistical Disparity Testing",
      "description": "Isolate employees in the Poor (<70%) KPI tier (BQ-3) and test whether KPI performance differs significantly across employment status, gender, division, or tenure (BQ-8).",
      "targetMetric": "Poor KPI Rate (26.02%) & Non-Parametric p-Values"
    },
    {
      "title": "Payroll Concentration & Bonus Governance",
      "description": "Measure base salary share across all 7 role tiers (BQ-4), audit bonus distribution under the >90% KPI threshold (BQ-5), and verify 100% Excel Pivot reconciliation (BQ-9).",
      "targetMetric": "IDR 1.066B/mo Salary & IDR 201M Bonus Pool"
    }
  ],
  "dataAnalyticsDatasetOverview": {
    "dataSource": "Internal HR Workbook (Employee Management & Compensation Dataset.xlsx)",
    "dataPeriod": "Snapshot 2025-12-31 (Hiring Cohorts 2000-03-13 to 2024-03-01)",
    "recordsCount": "123 Records",
    "variablesCount": "17 Raw / 35 Transformed Variables",
    "description": "Employee-level cross-sectional HR dataset spanning 8 Excel worksheets: 1 main fact table (Data Karyawan with 123 active staff across 11 divisions, 7 roles, and 6 bases), 4 master reference tables (Position, Gender, Salary, Bonus), 1 Question sheet, 11 PivotTables, and an interactive Dashboard."
  },
  "dataAnalyticsDataPreparation": [
    {
      "step": "01",
      "title": "Read-Only XML Extraction & Trailing Blank Isolation",
      "description": "Parsed the raw Excel workbook directly from XML in read-only mode and removed 12 fully blank trailing rows (rows 126-137) from Data Karyawan and 14 blank rows from Master Position, achieving 100% completeness across 123 valid records.",
      "badge": "Cleaning"
    },
    {
      "step": "02",
      "title": "Schema Normalization & Serial Date Conversion",
      "description": "Standardized the header typo 'Pengali Haji Bonus' to 'Pengali Gaji Bonus', trimmed all 10 categorical text columns, enforced No ID as primary key due to 2 duplicate employee names, and converted Excel serial dates to ISO YYYY-MM-DD.",
      "badge": "Standardization"
    },
    {
      "step": "03",
      "title": "Cross-Table Referential Integrity Audit",
      "description": "Validated all 123 records against Master Position, Master Gender, Master Salary, and Master Bonus tables, confirming zero mismatches in division, role, monthly salary, and bonus multipliers.",
      "badge": "Validation"
    },
    {
      "step": "04",
      "title": "Analytical Feature Engineering & Pivot Reconciliation",
      "description": "Engineered 18 derived fields including exact fractional and floor ages at 2025-12-31, retirement year forecast (Tahun_Lahir + 50), tenure in years, KPI tiers, annualized payroll estimates, and role seniority rankings, reconciling 100% with Excel Pivot totals.",
      "badge": "Feature Engineering"
    }
  ],
  "analyticalMethodology": {
    "summary": "A multi-layered quantitative framework combining descriptive profiling, 100% Excel PivotTable reconciliation, Pareto cost concentration analysis, and non-parametric inference (Spearman rank correlation, Mann-Whitney U, Kruskal-Wallis H, and Chi-Square) calibrated to the 2025-12-31 snapshot.",
    "methods": [
      {
        "name": "Descriptive Profiling & IQR Outlier Audit",
        "description": "Evaluated distribution skewness, quartiles, and IQR bounds across KPI, salary, bonus, age, and tenure, confirming statistical salary and tenure outliers reflect genuine executive tiers and founding cohorts.",
        "badge": "Profiling"
      },
      {
        "name": "Pareto Payroll & Bonus Concentration",
        "description": "Quantified headcount, monthly base salary, and bonus payout shares across 7 role tiers and 11 divisions to pinpoint compensation concentration versus performance return.",
        "badge": "Pareto Analysis"
      },
      {
        "name": "Mann-Whitney U & Kruskal-Wallis H Inference",
        "description": "Tested rank-based KPI and salary differences between permanent versus contract staff, male versus female employees, and across 11 divisions and 7 job titles without normality assumptions.",
        "badge": "Non-Parametric"
      },
      {
        "name": "Spearman Rank Correlation & Chi-Square",
        "description": "Measured monotonic associations among exact age, tenure, role level, KPI, and salary, and verified independence between gender and employment contract status.",
        "badge": "Correlation"
      }
    ]
  },
  "analysisWorkflow": {
    "summary": "End-to-end 10-stage analytical workflow linking raw multi-sheet Excel records to reproducible Python validation, an intact interactive Excel dashboard, and a 15-slide executive presentation.",
    "steps": [
      {
        "stepNumber": "01",
        "phase": "Discovery",
        "title": "Business Understanding",
        "description": "Defined workforce planning, KPI gap, compensation, and retirement questions (BQ-1 to BQ-9) against the 2025-12-31 reference date."
      },
      {
        "stepNumber": "02",
        "phase": "Inspection",
        "title": "Data Understanding",
        "description": "Cataloged all 8 worksheets, 17 Data Karyawan variables, Excel lookup formulas, and star-like master table relationships."
      },
      {
        "stepNumber": "03",
        "phase": "Quality Audit",
        "title": "Data Profiling & Quality Assessment",
        "description": "Identified 12 trailing blank rows, 2 duplicate names, 1 header typo, VLOOKUP approximate-match risk, and skewness across numeric fields."
      },
      {
        "stepNumber": "04",
        "phase": "Preparation",
        "title": "Data Cleaning",
        "description": "Isolated trailing blanks, standardized column headers and ISO dates, and exported data_karyawan_cleaned.csv with zero missing values."
      },
      {
        "stepNumber": "05",
        "phase": "Engineering",
        "title": "Data Transformation",
        "description": "Engineered 18 derived metrics for exact/floor age, tenure, KPI categories, retirement forecasts, and annualized compensation."
      },
      {
        "stepNumber": "06",
        "phase": "Exploration",
        "title": "Exploratory Data Analysis",
        "description": "Uncovered Jakarta concentration (88.62%), 2018 and 2022 hiring peaks, divisional KPI disparities, and bonus clustering."
      },
      {
        "stepNumber": "07",
        "phase": "Inference",
        "title": "Statistical Analysis",
        "description": "Executed Spearman, Mann-Whitney U, Kruskal-Wallis, and Chi-Square tests in Python and reconciled 100% of metrics with Excel Pivot."
      },
      {
        "stepNumber": "08",
        "phase": "BI Reporting",
        "title": "Data Visualization",
        "description": "Audited and exported the intact interactive Excel Dashboard (5 Pivot Charts, 6 Slicers, 1 Timeline) to full-page high-DPI PNG."
      },
      {
        "stepNumber": "09",
        "phase": "Synthesis",
        "title": "Business Insights & Recommendations",
        "description": "Translated statistical findings into 5 prioritized HR, compensation, succession, and data governance recommendations."
      },
      {
        "stepNumber": "10",
        "phase": "Delivery",
        "title": "Analysis Presentation",
        "description": "Designed and exported a 15-slide dark-mode executive presentation in Canva to editable PPTX and PDF formats."
      }
    ]
  },
  "dataAnalyticsPresentationSlides": [
    {
      "slideNumber": 1,
      "title": "Cover & Executive Framing",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide01.webp"
    },
    {
      "slideNumber": 2,
      "title": "Executive Summary Scorecard",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide02.webp"
    },
    {
      "slideNumber": 3,
      "title": "Four Interlocking Workforce Challenges",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide03.webp"
    },
    {
      "slideNumber": 4,
      "title": "From Data to Four Strategic Decisions",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide04.webp"
    },
    {
      "slideNumber": 5,
      "title": "Single Workbook, Two Data Layers",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide05.webp"
    },
    {
      "slideNumber": 6,
      "title": "Data Quality & Preparation Pipeline",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide06.webp"
    },
    {
      "slideNumber": 7,
      "title": "Multi-Layered Analytical Methodology",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide07.webp"
    },
    {
      "slideNumber": 8,
      "title": "2026 Organizational Baseline",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide08.webp"
    },
    {
      "slideNumber": 9,
      "title": "Retirement Horizon & Recruitment Priorities",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide09.webp"
    },
    {
      "slideNumber": 10,
      "title": "Employment Status & KPI Disparity",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide10.webp"
    },
    {
      "slideNumber": 11,
      "title": "Salary Burden vs. Bonus Signals",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide11.webp"
    },
    {
      "slideNumber": 12,
      "title": "Three Implications for Management Agenda",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide12.webp"
    },
    {
      "slideNumber": 13,
      "title": "Five Priority Action Roadmap",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide13.webp"
    },
    {
      "slideNumber": 14,
      "title": "Managing the 2026 Workforce as a Portfolio",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide14.webp"
    },
    {
      "slideNumber": 15,
      "title": "Appendix: Evidence, Tests & Limitations",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide15.webp"
    }
  ],
  "dataAnalyticsKeyFindings": [
    {
      "metricValue": "26.02%",
      "metricLabel": "Poor KPI Tier (<70%)",
      "title": "Over One-Quarter of Workforce Below Minimum KPI Standard",
      "description": "32 of 123 employees score below 70% KPI, representing IDR 222M/month (IDR 2.66B/year) in base salary outlay, concentrated in Staff (12) and Finance (6), Production (5), and Data (4 of 6) divisions.",
      "impactTag": "Performance Risk"
    },
    {
      "metricValue": "p = 0.0318",
      "metricLabel": "Tetap vs Kontrak KPI",
      "title": "Permanent Staff Significantly Outperform Contract Staff",
      "description": "Karyawan Tetap achieve a 79.75% mean KPI (81.0% median) versus 75.05% mean (74.5% median) for Kontrak staff (Mann-Whitney U = 2,007.5), with 31.58% of contractors in the Poor tier.",
      "impactTag": "Workforce Segment"
    },
    {
      "metricValue": "53.19%",
      "metricLabel": "Managerial+ Payroll Share",
      "title": "High Managerial Base Cost With Zero Bonus Qualification at Top Tiers",
      "description": "28 managerial and executive staff (22.76% headcount) absorb IDR 567M/month of the IDR 1.066B payroll, led by General Managers (25.80%), yet 0 of 11 GMs, 0 of 6 Junior Managers, and the CEO cleared the >90% bonus threshold.",
      "impactTag": "Payroll Efficiency"
    },
    {
      "metricValue": "53.73%",
      "metricLabel": "Bonus Share in 3 Sr. Mgrs",
      "title": "Bonus Pool Heavily Concentrated While Good Tier Receives Zero",
      "description": "Of the IDR 201M total bonus paid to 19 employees (15.45%), 3 Senior Managers received IDR 108M (2x multiplier), while 36 Good performers (>80%-90% KPI) received IDR 0 under the rigid >90% cutoff.",
      "impactTag": "Incentive Design"
    },
    {
      "metricValue": "7 Staff",
      "metricLabel": "2025 Retirement Exposure",
      "title": "Immediate Leadership Retirement & 2026-2030 Succession Wave",
      "description": "7 employees (IDR 61M/month payroll) reach age >=50 by 2025-12-31, including GM Production (89% KPI) and Supervisor Marketing (91% KPI), followed by 11 additional retirements across 2026-2030 peaking at 5 staff in 2029.",
      "impactTag": "Succession Risk"
    },
    {
      "metricValue": "75 Staff",
      "metricLabel": "Permanent Jakarta Core",
      "title": "High Geographic Concentration With Balanced Gender Equity",
      "description": "75 permanent employees operate in Jakarta (88.62% total headcount in Jakarta). Gender split is 54.47% Male (67) and 45.53% Female (56) with statistically equal KPI (p = 0.6714) and rank salary (p = 0.8041).",
      "impactTag": "Workforce Structure"
    }
  ],
  "recommendationsAndConclusion": {
    "recommendations": [
      {
        "title": "Execute Structured Succession for 2025-2026 Retirements",
        "action": "Pair GM Production (E0828) and Supervisor Marketing (E0806) with high-performing successors from the Senior Staff (8 bonus winners) and Supervisor (7 bonus winners) bench for a 2-month handover, and map pipelines for 11 2026-2030 retirees.",
        "priority": "HIGH"
      },
      {
        "title": "Launch 90-Day PIP Coaching for Poor KPI & Contract Cohorts",
        "action": "Enroll all 32 Poor (<70%) employees into structured 90-day performance coaching—prioritizing Finance (6), Production (5), Data (4/6), and Customer Service (2/2)—while auditing onboarding and role fit for 12 Poor contractors.",
        "priority": "HIGH"
      },
      {
        "title": "Recalibrate Managerial KPIs & Tiered Bonus Structure",
        "action": "Review target-setting for General Manager and Junior Manager roles (0/17 qualifying for bonus) and evaluate a tiered incentive model (e.g., partial payout for 85%-90% Good performers) to motivate the 36 Good-tier employees.",
        "priority": "MEDIUM"
      },
      {
        "title": "Convert Top-Performing Contractors & Enforce Data Hygiene SOPs",
        "action": "Offer permanent conversion to the 3 contract employees exceeding 90% KPI, replace VLOOKUP approximate matching and duplicate-name slicers with exact No ID lookups, and automate removal of trailing blank rows.",
        "priority": "STRATEGIC"
      }
    ],
    "conclusion": "This investigation confirms strong data integrity across 123 active employees while exposing a 26.02% poor-KPI rate, statistically lower contract KPIs, zero managerial bonus qualifiers, and 7 immediate retirements. Quarterly KPI governance, tiered incentives, and structured succession will align payroll with performance."
  },
  "dataAnalyticsSupportingFiles": [
    {
      "name": "Employee Management & Compensation Dataset.xlsx",
      "format": "XLSX"
    },
    {
      "name": "data_karyawan_cleaned.csv",
      "format": "CSV"
    },
    {
      "name": "data_karyawan_transformed.csv",
      "format": "CSV"
    },
    {
      "name": "analysis_summary.json",
      "format": "JSON"
    },
    {
      "name": "analyze_workforce_data.py",
      "format": "PY"
    },
    {
      "name": "dashboard_excel_full-page.png",
      "format": "PNG"
    },
    {
      "name": "Employee Workforce Planning, KPI & Compensation Analysis.pptx",
      "format": "PPTX"
    },
    {
      "name": "Employee Workforce Planning, KPI & Compensation Analysis.pdf",
      "format": "PDF"
    },
    {
      "name": "01-10 Analytical Workflow Reports (reports/*.md)",
      "format": "MD"
    }
  ]
}
```
