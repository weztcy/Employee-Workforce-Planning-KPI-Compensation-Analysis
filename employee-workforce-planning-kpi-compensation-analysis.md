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
  "summary": "Hybrid Excel and Python workforce analytics auditing 123 employees across KPI disparities, 2025-2030 retirement risk, and compensation efficiency.",
  "projectDescription": "An end-to-end HR analytics study combining an interactive Excel PivotTable dashboard with Python OOXML auditing and non-parametric testing across 123 active employees. It quantifies Jakarta staffing concentration, 2025-2030 retirement exposure, contract KPI gaps, and payroll-bonus alignment.",
  "architectureSummary": "Raw Excel Workbook -> Python OOXML Cleaning & Validation -> Engineered HR Feature CSVs -> Non-Parametric Hypothesis Tests -> Reconciled Excel Dashboard & Executive Deck",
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
    "targetPlatform": "Microsoft Excel & Python CLI",
    "primaryDomain": "Workforce Planning & Payroll",
    "architecturePipeline": "OOXML ETL -> Feature CSV -> Non-Parametric",
    "testingAndAudit": "Verified",
    "projectStatus": "Completed",
    "projectYear": "2026"
  },
  "dataAnalyticsProjectInfo": {
    "projectType": "Hybrid BI Dashboard & Statistical Audit",
    "developmentStatus": "Completed",
    "analysisYear": "2026",
    "dataDomain": "Human Resources & Compensation",
    "projectCategory": "Data Analytics"
  },
  "dataAnalyticsBusinessContext": "HR and Finance leadership lacked an integrated diagnostic linking staffing distribution, upcoming age-50 retirements, KPI gaps, and payroll efficiency across 11 divisions. Without statistical validation, bonus rules and contract workforce interventions risked misallocating budget and overlooking critical succession gaps.",
  "dataAnalyticsAnalyticalObjectives": [
    {
      "title": "Permanent Jakarta Capacity & Retirement Exposure",
      "description": "Quantify permanent headcount anchored in Jakarta and identify employees reaching retirement age 50 by 2025-12-31 alongside a 2026-2030 succession forecast.",
      "targetMetric": "Headcount & Retirement Risk"
    },
    {
      "title": "Poor KPI Segmentation & Status Disparity",
      "description": "Measure the volume and divisional concentration of employees scoring below 70% KPI and test performance differences between permanent and contract workers.",
      "targetMetric": "Poor KPI Rate (<70%)"
    },
    {
      "title": "Base Payroll & Bonus Alignment",
      "description": "Audit monthly salary contribution across all seven job levels and evaluate bonus payouts under the strict KPI > 90% Master Bonus rule.",
      "targetMetric": "Payroll & Bonus Share"
    },
    {
      "title": "Demographic Equity & Hiring Cohorts",
      "description": "Evaluate gender balance in pay and KPI outcomes while mapping historical recruitment waves from 2000 to 2024.",
      "targetMetric": "Gender Parity & Tenure"
    }
  ],
  "dataAnalyticsDatasetOverview": {
    "dataSource": "Employee Management & Compensation Dataset.xlsx (8-sheet HR workbook with 4 master reference tables)",
    "dataPeriod": "Snapshot 2025-12-31 (Hiring cohorts 2000-03-13 to 2024-03-01)",
    "recordsCount": "123 Records",
    "variablesCount": "17 Raw / 35 Transformed",
    "description": "Employee-level cross-sectional HR snapshot covering 123 active staff across 11 divisions, 7 job grades, and 6 operational bases, enriched with 16 engineered tenure, exact-age, KPI tier, and annualized compensation variables."
  },
  "dataAnalyticsDataPreparation": [
    {
      "step": "01",
      "title": "Trailing Blank Row Isolation",
      "description": "Parsed OOXML sheets in read-only mode to isolate 123 active records and remove 12 trailing blank rows (126-137) in Data Karyawan and 14 blank rows in Master Position.",
      "badge": "Cleaning"
    },
    {
      "step": "02",
      "title": "Schema & Date Standardization",
      "description": "Converted Excel 1900 serial dates to ISO YYYY-MM-DD, fixed the column header typo from Pengali Haji Bonus to Pengali Gaji Bonus, and verified zero whitespace anomalies.",
      "badge": "Standardization"
    },
    {
      "step": "03",
      "title": "Referential Integrity Audit",
      "description": "Cross-joined all 123 employees against Master Position, Master Salary, Master Bonus, and Master Gender tables, confirming zero mismatches and flagging two shared names.",
      "badge": "Validation"
    },
    {
      "step": "04",
      "title": "Analytical Feature Engineering",
      "description": "Derived 16 columns including exact fractional and floor age on 2025-12-31, tenure years, KPI category tiers, bonus eligibility flags, and ordinal job hierarchy ranks.",
      "badge": "Transformation"
    }
  ],
  "analyticalMethodology": {
    "summary": "A triangulated non-parametric methodology was applied due to right-skewed salary (1.93) and bonus (5.21) distributions, combining PivotTable reconciliation, Pareto cost concentration, Mann-Whitney U, Kruskal-Wallis H, Chi-Square, and Spearman rank correlation tests.",
    "methods": [
      {
        "name": "PivotTable & Formula Reconciliation",
        "description": "Cross-checked Python aggregations against 11 Excel PivotTables to verify 100% numeric agreement on headcount, payroll, bonus payouts, and average KPI without altering the workbook.",
        "badge": "Reconciliation"
      },
      {
        "name": "Pareto Cost & Bonus Concentration",
        "description": "Evaluated cumulative salary and bonus shares across 7 job grades and 11 divisions to pinpoint fixed-payroll concentration versus incentive distribution.",
        "badge": "Pareto Analysis"
      },
      {
        "name": "Non-Parametric Group Hypothesis Tests",
        "description": "Applied Mann-Whitney U for two-group KPI/salary comparisons (Permanent vs. Contract, Male vs. Female), Kruskal-Wallis H across divisions/positions, and Chi-Square for independence.",
        "badge": "Hypothesis Testing"
      },
      {
        "name": "Spearman Rank Correlation",
        "description": "Measured monotonic associations among KPI performance, monthly salary, exact age, tenure years, and ordinal job rank at alpha = 0.05.",
        "badge": "Correlation"
      }
    ]
  },
  "analysisWorkflow": {
    "summary": "End-to-end 10-stage analytical pipeline from business scoping and OOXML schema auditing to Excel dashboard export, statistical verification, and executive reporting.",
    "steps": [
      {
        "stepNumber": "01",
        "phase": "Business Understanding",
        "title": "Scope Questions & KPI Definitions",
        "description": "Defined nine analytical questions (BQ-1 to BQ-9), retirement assumptions (age 50 on 2025-12-31), and read-only workbook preservation rules."
      },
      {
        "stepNumber": "02",
        "phase": "Data Understanding",
        "title": "Workbook & Master Table Mapping",
        "description": "Cataloged all 8 worksheets, 17 columns, Excel lookup formulas, and star-like master relationships across 123 employees."
      },
      {
        "stepNumber": "03",
        "phase": "Data Profiling",
        "title": "Quality, Outliers & Typo Audit",
        "description": "Identified 12 trailing blank rows, 2 duplicate employee names, VLOOKUP approximate-match risk, and valid compensation skewness."
      },
      {
        "stepNumber": "04",
        "phase": "Data Cleaning",
        "title": "Read-Only CSV Extraction",
        "description": "Generated data_karyawan_cleaned.csv with ISO dates, corrected bonus multiplier header, and 100% completeness."
      },
      {
        "stepNumber": "05",
        "phase": "Data Transformation",
        "title": "Feature Engineering & Exact Age Audit",
        "description": "Engineered 16 analytical features in data_karyawan_transformed.csv and verified both rounded and floor age yield 7 retirees."
      },
      {
        "stepNumber": "06",
        "phase": "Exploratory Analysis",
        "title": "Cohort, Segment & Trend Discovery",
        "description": "Uncovered Jakarta concentration (88.62%), 2018 hiring peak (17), and 32 Poor KPI staff clustered in Staff and Finance."
      },
      {
        "stepNumber": "07",
        "phase": "Statistical Analysis",
        "title": "Non-Parametric Testing & Reconciliation",
        "description": "Confirmed significant KPI gap between permanent and contract staff (p = 0.0318) and zero salary-KPI correlation (p = 0.3666)."
      },
      {
        "stepNumber": "08",
        "phase": "Data Visualization",
        "title": "Full-Page Excel Dashboard Export",
        "description": "Audited 5 Pivot Charts, 6 Slicers, and 1 Timeline and exported dashboard_excel_full-page.png at 300 DPI."
      },
      {
        "stepNumber": "09",
        "phase": "Insights & Strategy",
        "title": "Action Plan & Impact Sizing",
        "description": "Translated findings into 5 prioritized HR, compensation, and data governance recommendations with quarterly KPI targets."
      },
      {
        "stepNumber": "10",
        "phase": "Presentation",
        "title": "Executive Deck & Deliverable Packaging",
        "description": "Produced a 15-slide executive presentation in PPTX and PDF formats plus 15 WebP slide previews."
      }
    ]
  },
  "dataAnalyticsPresentationSlides": [
    {
      "slideNumber": 1,
      "title": "Cover Slide: Employee Workforce Planning, KPI & Compensation Analysis",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide01.webp"
    },
    {
      "slideNumber": 2,
      "title": "Executive Summary: Four Headline Workforce Signals",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide02.webp"
    },
    {
      "slideNumber": 3,
      "title": "Four Interlocking Workforce Challenges",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide03.webp"
    },
    {
      "slideNumber": 4,
      "title": "Strategic Decision Framework: Plan, Perform, Pay & Protect",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide04.webp"
    },
    {
      "slideNumber": 5,
      "title": "Workbook Architecture & Two-Layer Data Scope",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide05.webp"
    },
    {
      "slideNumber": 6,
      "title": "Four-Step Data Quality & Preparation Pipeline",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide06.webp"
    },
    {
      "slideNumber": 7,
      "title": "Multi-Layered Analytical Methodology & Triangulation",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide07.webp"
    },
    {
      "slideNumber": 8,
      "title": "2026 Organizational Baseline Across Capacity, KPI & Payroll",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide08.webp"
    },
    {
      "slideNumber": 9,
      "title": "Historical Recruitment Waves & 2025-2030 Retirement Horizon",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide09.webp"
    },
    {
      "slideNumber": 10,
      "title": "KPI Disparity Between Permanent & Contract Employees",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide10.webp"
    },
    {
      "slideNumber": 11,
      "title": "Base Salary Burden vs. Bonus Concentration Signal",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide11.webp"
    },
    {
      "slideNumber": 12,
      "title": "Three Management Implications for Compensation & Talent",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide12.webp"
    },
    {
      "slideNumber": 13,
      "title": "Five-Point Priority Action Plan & Ownership Roadmap",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide13.webp"
    },
    {
      "slideNumber": 14,
      "title": "2026 Portfolio Workforce Governance Rhythm",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide14.webp"
    },
    {
      "slideNumber": 15,
      "title": "Appendix: Question Summary, Statistical Tests & Scope Caveats",
      "imageUrl": "/images/projects/employee_workforce_planning_kpi/slide15.webp"
    }
  ],
  "dataAnalyticsKeyFindings": [
    {
      "metricValue": "26.02%",
      "metricLabel": "Poor KPI Share",
      "title": "Over One-Quarter of Workforce Below 70% KPI",
      "description": "32 of 123 employees scored under 70% KPI (representing IDR 222M/month payroll), with contract staff recording a significantly lower median KPI (74.5%) than permanent staff (81.0%, p = 0.0318).",
      "impactTag": "Performance Risk"
    },
    {
      "metricValue": "53.73%",
      "metricLabel": "Senior Manager Bonus",
      "title": "Bonus Pool Concentrated in Three Senior Managers",
      "description": "Three Senior Managers captured IDR 108M of the IDR 201M bonus pool via 2x multipliers, while 0 of 11 General Managers, 0 of 6 Junior Managers, and the CEO cleared the >90% threshold.",
      "impactTag": "Incentive Alignment"
    },
    {
      "metricValue": "IDR 275M",
      "metricLabel": "GM Monthly Payroll",
      "title": "Managerial Fixed Cost Decoupled From KPI Output",
      "description": "General Managers absorb 25.80% of monthly payroll and 28 managerial+ staff consume 53.19% (IDR 567M/month), yet Spearman testing confirms no significant salary-KPI correlation (rho = 0.0821, p = 0.3666).",
      "impactTag": "Payroll Efficiency"
    },
    {
      "metricValue": "7",
      "metricLabel": "2025 Retirees (>=50)",
      "title": "Critical Leadership Succession Exposure in 2025-2030",
      "description": "Seven employees reach age >=50 by 2025-12-31 (IDR 61M/month, including GM Production and Supervisor Marketing), followed by 11 more retirements in 2026-2030 peaking at 5 in 2029.",
      "impactTag": "Succession Planning"
    },
    {
      "metricValue": "75",
      "metricLabel": "Jakarta Permanent Staff",
      "title": "Heavy Headquarters Concentration & Statistical Gender Parity",
      "description": "88.62% of employees work in Jakarta (75 permanent) with a 54.47% male / 45.53% female split showing statistical parity in both KPI (p = 0.6714) and salary rank (p = 0.8041).",
      "impactTag": "Workforce Structure"
    }
  ],
  "recommendationsAndConclusion": {
    "recommendations": [
      {
        "title": "Execute 2025-2026 Succession Handover From Internal Talent Pool",
        "action": "Pair retiring GM Production and 3 supervisors with ready-now successors selected from the 15 bonus-eligible (>90% KPI) Senior Staff and Supervisor employees, and initiate pipeline mapping for 2029.",
        "priority": "HIGH"
      },
      {
        "title": "Deploy 90-Day PIP & Contract Onboarding Audit",
        "action": "Implement structured 90-day coaching for all 32 Poor (<70%) performers—prioritizing Finance (6), Production (5), Data (4/6), and CS (2/2)—while diagnosing contract onboarding gaps among 12 Poor contract staff.",
        "priority": "HIGH"
      },
      {
        "title": "Recalibrate Executive KPI Targets & Tiered Bonus Structure",
        "action": "Audit target realism for General Managers and Junior Managers (0% bonus qualification) and evaluate a partial incentive tier (85%-90%) to motivate the 36 Good performers currently earning IDR 0 bonus.",
        "priority": "MEDIUM"
      },
      {
        "title": "Convert Top Contract Performers & Enforce Spreadsheet Governance",
        "action": "Offer permanent conversion to the 3 contract staff scoring >90% KPI, replace VLOOKUP approximate matching with exact lookup, and switch employee slicers from duplicate-prone names to No ID.",
        "priority": "STRATEGIC"
      }
    ],
    "conclusion": "The organization relies on a strong middle-tier operational core—with 15 of 19 bonus earners in Supervisor and Senior Staff roles—while exhibiting statistical gender parity. Addressing immediate 2025 retirements, coaching the 26.02% Poor KPI segment, and calibrating executive incentives will align payroll spend with sustained performance."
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
    }
  ]
}
```
