# Portfolio Project Data — Credit Card Customer Segmentation & Behavior Analysis

- **Category:** `data-analysis` (`Data Analytics`)
- **Accent Color:** `emerald`
- **Target Assets Folder:** `public/images/projects/credit_card_customer_segmentation/`
- **Required Local Images:** `banner.webp`, `slide01.webp` .. `slide15.webp`

## TypeScript Data (`ProjectCaseStudy`)

```typescript
{
  "id": "credit-card-customer-segmentation-behavior-analysis",
  "code": "PRO-65 // DA-04",
  "title": "Credit Card Customer Segmentation & Behavior Analysis",
  "category": "data-analysis",
  "categoryLabel": "Data Analytics",
  "year": "2026",
  "status": "Completed",
  "accentColor": "emerald",
  "repoUrl": "https://github.com/weztcy/Credit-Card-Customer-Segmentation-Behavior-Analysis",
  "license": "MIT License",
  "banner": "/images/projects/credit_card_customer_segmentation/banner.webp",
  "summary": "Segmented 8,950 credit cardholders into five behavioral clusters via K-Means and Excel BI to isolate spend drivers and cash advance risk.",
  "projectDescription": "This study segments 8,950 active credit cardholders across 17 behavioral features using contextual imputation, log1p scaling, K-Means clustering, and Kruskal-Wallis validation, paired with a native Excel dark-mode Slicer dashboard to guide targeted retention and credit risk actions.",
  "architectureSummary": "Raw CSV Profiling -> Contextual Cleaning -> 21-Feature Engineering & K-Means (k=5) -> Native Excel Pivot Dashboard & Executive Deck",
  "techStack": [
    "Python",
    "Pandas",
    "NumPy",
    "SciPy",
    "Scikit-learn",
    "Microsoft Excel",
    "PyWin32",
    "PyMuPDF",
    "Pillow",
    "Canva",
    "Markdown"
  ],
  "telemetryMatrix": {
    "projectType": "Hybrid Python and Excel Analytics",
    "targetPlatform": "Microsoft Excel and Executive Deck",
    "primaryDomain": "Retail Banking and Credit Card Risk",
    "architecturePipeline": "CSV Profiling, K-Means, Pivot Dashboard",
    "testingAndAudit": "Verified",
    "projectStatus": "Completed",
    "projectYear": "2026"
  },
  "dataAnalyticsProjectInfo": {
    "projectType": "Customer Segmentation & Behavioral BI Study",
    "developmentStatus": "Completed",
    "analysisYear": "2026",
    "dataDomain": "Retail Banking & Credit Cards",
    "projectCategory": "Data Analytics"
  },
  "dataAnalyticsBusinessContext": "Credit card portfolios generate revenue from retail interchange fees and revolving finance charges, yet uniform marketing and credit limit rules waste budget on dormant accounts while masking high-utilization cash advance risk across 8,950 cardholders.",
  "dataAnalyticsAnalyticalObjectives": [
    {
      "title": "Behavioral Portfolio Segmentation",
      "description": "Identify statistically distinct cardholder clusters across purchase activity, cash advance usage, balance levels, credit limits, and repayment behavior.",
      "targetMetric": "5 Validated Segments"
    },
    {
      "title": "Spend vs. Liquidity Risk Mapping",
      "description": "Quantify each segment's share of total purchases, revolving balances, cash advances, payments, and credit limits to separate growth drivers from risk pockets.",
      "targetMetric": "100% Portfolio Share"
    },
    {
      "title": "Purchase Channel Economics",
      "description": "Compare one-off, installment, mixed-channel, and non-purchasing accounts to evaluate spend intensity and full-payment consistency.",
      "targetMetric": "Channel Spend Share"
    },
    {
      "title": "Credit Utilization & Repayment Assessment",
      "description": "Evaluate utilization tiers and full-payment rates across segments, isolating accounts operating above the 75% critical utilization threshold.",
      "targetMetric": "Critical Tier Share"
    },
    {
      "title": "Tenure & Capacity Associations",
      "description": "Examine cross-sectional variations in spending, cash advance reliance, and credit limits across the 6 to 12-month tenure horizon.",
      "targetMetric": "6–12 Month Profiles"
    }
  ],
  "dataAnalyticsDatasetOverview": {
    "dataSource": "CC GENERAL.csv Credit Cardholder Behavior Dataset",
    "dataPeriod": "6–12 Months Observation Tenure",
    "recordsCount": "8,950 Records",
    "variablesCount": "18 Raw / 45 Transformed Variables",
    "description": "Account-level cross-sectional dataset capturing 8,950 unique anonymous cardholders (CUST_ID C10001–C19190) across balances, one-off and installment purchases, cash advances, transaction frequencies, credit limits, payments, full-payment ratios, and tenure in unlabeled nominal monetary units."
  },
  "dataAnalyticsDataPreparation": [
    {
      "step": "01",
      "title": "Schema & Integrity Profiling",
      "description": "Verified 100% CUST_ID uniqueness (0 duplicates, 0 negative values) across 8,950 records while isolating 314 missing cells, 8 frequency values > 1.0, and 25 arithmetic mismatches.",
      "badge": "Quality Audit"
    },
    {
      "step": "02",
      "title": "Contextual Missing Value Imputation",
      "description": "Imputed 1 missing CREDIT_LIMIT with the TENURE=6 median (1,500.00) and 313 missing MINIMUM_PAYMENTS by balance status (0.00 for zero balance; BALANCE * 0.460062 for positive balance).",
      "badge": "Zero Data Loss"
    },
    {
      "step": "03",
      "title": "Frequency Capping & Audit Flagging",
      "description": "Preserved raw CASH_ADVANCE_FREQUENCY values (>1.0 on 8 records) in an audit column before clipping to 1.0, and added binary audit flags for purchase sum and transaction mismatches.",
      "badge": "Audit Traceability"
    },
    {
      "step": "04",
      "title": "Behavioral Feature Engineering",
      "description": "Constructed 21 derived columns including UTILIZATION_RATIO, monthly tenure-normalized averages, average ticket sizes, cash advance share, and categorical Slicer tiers.",
      "badge": "21 New Features"
    },
    {
      "step": "05",
      "title": "Skewness Compression & Standardization",
      "description": "Applied log1p transformation to 10 right-skewed monetary/count features (skew up to 13.62) and StandardScaler across all 17 clustering inputs while preserving legitimate high-volume outliers.",
      "badge": "Model Scaling"
    }
  ],
  "analyticalMethodology": {
    "summary": "The quantitative workflow preserves all 8,950 accounts via contextual imputation, applies log1p and Z-score scaling across 17 features, evaluates K-Means from k=2 to 8 to select five clusters, projects 2D PCA coordinates, and validates differences via Kruskal-Wallis.",
    "methods": [
      {
        "name": "K-Means Clustering (k = 5)",
        "description": "Evaluated k=2..8 (n_init=20, random_state=42) using Inertia, Silhouette, Calinski-Harabasz, and Davies-Bouldin indices; selected k=5 (Silhouette 0.2239, CH 2,164.02, DB 1.5793) for distinct business personas.",
        "badge": "Unsupervised ML"
      },
      {
        "name": "Kruskal-Wallis H-Test",
        "description": "Executed non-parametric variance tests (df=4) across all five segments on 8 core metrics due to non-normality, confirming p < 0.0001 separation on every tested variable.",
        "badge": "Non-Parametric Test"
      },
      {
        "name": "Spearman Rank Correlation",
        "description": "Measured monotonic associations across skewed variables, establishing strong balance-utilization coupling (+0.8185), purchase-cash advance divergence (-0.3848), and utilization-repayment drag (-0.5151).",
        "badge": "Rank Correlation"
      },
      {
        "name": "2D Principal Component Analysis",
        "description": "Projected the 17 standardized behavioral dimensions into PCA_1 (33.79% variance) and PCA_2 (22.63% variance), capturing 56.42% total variance for cluster geometry verification.",
        "badge": "Dimensionality Reduction"
      }
    ]
  },
  "analysisWorkflow": {
    "summary": "End-to-end 10-stage workflow moving from business framing and raw CSV profiling through Python clustering, native Excel dashboard automation, and executive presentation.",
    "steps": [
      {
        "stepNumber": "01",
        "phase": "Business Understanding",
        "title": "Define Portfolio KPIs & Analytical Questions",
        "description": "Established five business questions (Q1–Q5), portfolio baseline KPIs, stakeholders, and cross-sectional scope limits."
      },
      {
        "stepNumber": "02",
        "phase": "Data Inspection",
        "title": "Audit Raw Schema & Granularity",
        "description": "Inspected 8,950 rows and 18 columns in CC GENERAL.csv at customer-level granularity across 6–12 month tenures."
      },
      {
        "stepNumber": "03",
        "phase": "Quality Assessment",
        "title": "Profile Missingness, Skewness & Anomalies",
        "description": "Quantified 99.80% completeness, zero duplicates, Tukey outlier rates, and 8 frequency scale anomalies exceeding 1.0."
      },
      {
        "stepNumber": "04",
        "phase": "Data Cleaning",
        "title": "Apply Contextual Imputation & Audit Flags",
        "description": "Imputed 314 missing cells without row deletion, capped frequency outliers, and exported cc_general_cleaned.csv."
      },
      {
        "stepNumber": "05",
        "phase": "Feature Preparation",
        "title": "Engineer Ratios, Tiers & Scaled Matrix",
        "description": "Created 21 behavioral ratios, utilization tiers, channel tags, log1p transforms, and Z-score normalized clustering inputs."
      },
      {
        "stepNumber": "06",
        "phase": "Exploratory Analysis",
        "title": "Evaluate Distributions, Channels & Correlations",
        "description": "Analyzed univariate right-skewness, utilization tier breakdowns, purchase channel shares, and Spearman rank correlations."
      },
      {
        "stepNumber": "07",
        "phase": "Segmentation & Testing",
        "title": "Validate K-Means (k=5) & Kruskal-Wallis Tests",
        "description": "Selected five behavioral clusters and confirmed statistically significant segment separation (p < 0.0001) across all core KPIs."
      },
      {
        "stepNumber": "08",
        "phase": "BI Dashboarding",
        "title": "Build Native Excel Dark-Mode Slicer Dashboard",
        "description": "Automated a 3-sheet Excel workbook with 4 shared-cache PivotTables, 4 Slicers, 6 KPI cards, 5 charts, and 300 DPI PNG export."
      },
      {
        "stepNumber": "09",
        "phase": "Insights & Strategy",
        "title": "Synthesize Segment Economics & 90-Day Plan",
        "description": "Mapped segment findings into Grow, Deepen, Build, Protect, and Test strategies with prioritized monitoring KPIs."
      },
      {
        "stepNumber": "10",
        "phase": "Executive Reporting",
        "title": "Deliver 15-Slide Presentation & Validation Audit",
        "description": "Produced synchronized PPTX/PDF executive slides and verified zero Excel formula errors or KPI discrepancies via COM automation."
      }
    ]
  },
  "dataAnalyticsPresentationSlides": [
    {
      "slideNumber": 1,
      "title": "Cover Slide: Credit Card Customer Segmentation & Behavior Analysis",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide01.webp"
    },
    {
      "slideNumber": 2,
      "title": "Executive Summary: Scale, Value Signal & Risk Signal",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide02.webp"
    },
    {
      "slideNumber": 3,
      "title": "Business Context: Uniform Strategy vs. Behavioral Lens",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide03.webp"
    },
    {
      "slideNumber": 4,
      "title": "Five Analytical Questions Guiding the Study",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide04.webp"
    },
    {
      "slideNumber": 5,
      "title": "Dataset Overview, Feature Groups & Analytical Scope",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide05.webp"
    },
    {
      "slideNumber": 6,
      "title": "Data Quality & Contextual Imputation Without Row Deletion",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide06.webp"
    },
    {
      "slideNumber": 7,
      "title": "Six-Stage Analytical Methodology & Modeling Pipeline",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide07.webp"
    },
    {
      "slideNumber": 8,
      "title": "Overall Portfolio Performance Baseline (Per-Customer Means)",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide08.webp"
    },
    {
      "slideNumber": 9,
      "title": "Five Behavioral Segments & Relative Spend vs. Balance Indices",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide09.webp"
    },
    {
      "slideNumber": 10,
      "title": "Purchase Channel Distribution & Key Indicator Correlations",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide10.webp"
    },
    {
      "slideNumber": 11,
      "title": "Utilization Tier Risk & Cross-Sectional Tenure Dynamics",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide11.webp"
    },
    {
      "slideNumber": 12,
      "title": "Business Insights & Segment Treatment Matrix",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide12.webp"
    },
    {
      "slideNumber": 13,
      "title": "Prioritized 90-Day Action Plan (P0–P2)",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide13.webp"
    },
    {
      "slideNumber": 14,
      "title": "Operationalization Roadmap: From Segmentation to Decision Engine",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide14.webp"
    },
    {
      "slideNumber": 15,
      "title": "Appendix: Cluster Validation & Reproducibility Metrics",
      "imageUrl": "/images/projects/credit_card_customer_segmentation/slide15.webp"
    }
  ],
  "dataAnalyticsKeyFindings": [
    {
      "metricValue": "59.68%",
      "metricLabel": "Segment 1 Purchase Share",
      "title": "High-Value Shoppers Anchor Retail Volume",
      "description": "Segment 1 (22.32% of cardholders, n=1,998) generates 59.68% of total purchases (mean 2,681.91) with healthy 29.21% utilization and just 1.02% of cash advance volume.",
      "impactTag": "Revenue Engine"
    },
    {
      "metricValue": "96.42%",
      "metricLabel": "Seg 2+3 Cash Advance Share",
      "title": "Cash Advance Exposure Concentrated in Two Clusters",
      "description": "Segments 2 and 3 (43.32% of customers, n=3,877) account for 96.42% of total cash advances and 72.02% of revolving balances, with 60–61% mean utilization and <4% full-payment rates.",
      "impactTag": "Liquidity Risk"
    },
    {
      "metricValue": "70.06%",
      "metricLabel": "Mixed-Channel Spend Share",
      "title": "Multi-Channel Buyers Drive Disproportionate Spend",
      "description": "Cardholders using both one-off and installment purchases (30.99% of portfolio, n=2,774) generate 70.06% of total purchase value at a mean spend of 2,267.81.",
      "impactTag": "Channel Dynamics"
    },
    {
      "metricValue": "23.07%",
      "metricLabel": "Critical Utilization Accounts",
      "title": "Full-Payment Compliance Collapses Above 75% Utilization",
      "description": "Across 2,065 critical-utilization accounts (>75%), average full-payment rate drops to 0.56% compared to 36.09% among low-utilization (<10%) cardholders.",
      "impactTag": "Credit Saturation"
    },
    {
      "metricValue": "30.23%",
      "metricLabel": "Segment 4 Full-Pay Rate",
      "title": "Installment Payers Exhibit Strong Repayment Discipline",
      "description": "Segment 4 (20.86% of customers, n=1,867) records the highest purchase frequency (0.798), 94.2% installment spend concentration, and the highest full-payment rate across all clusters.",
      "impactTag": "Stable Growth"
    },
    {
      "metricValue": "10.73%",
      "metricLabel": "Segment 5 Credit Limit Share",
      "title": "Dormant Cardholders Hold Idle Credit Capacity",
      "description": "Segment 5 (13.50% of customers, n=1,208) holds 10.73% of total portfolio credit limits (mean 3,572.55) while generating only 0.73% of balances and 4.58% mean utilization.",
      "impactTag": "Capital Efficiency"
    }
  ],
  "recommendationsAndConclusion": {
    "recommendations": [
      {
        "title": "Early-Warning Controls & Installment Conversion",
        "action": "Freeze automated limit increases for Segments 2 and 3 accounts exceeding 75% utilization with active cash advances, and offer structured fixed-rate balance-to-installment conversion plans.",
        "priority": "HIGH"
      },
      {
        "title": "Benefit-Led Retention & Selective Limit Upsells",
        "action": "Protect Segment 1 High-Value Active Shoppers (n=1,998) via tiered retail rewards, merchant cashback, and selective credit limit reviews for accounts with zero cash advances and utilization below 40%.",
        "priority": "HIGH"
      },
      {
        "title": "Mixed-Channel & 0% Installment Cross-Sell",
        "action": "Target Segment 4 Frequent Installment Payers (n=1,867) and One-Off-only shoppers (n=1,874) with merchant 0% installment offers to encourage mixed-channel adoption and higher ticket sizes.",
        "priority": "MEDIUM"
      },
      {
        "title": "60-Day Dormant Reactivation & Limit Reallocation",
        "action": "Run a low-cost first-transaction cashback campaign for Segment 5 Dormant Holders (n=1,208); reallocate idle credit capacity if accounts remain inactive after 90 days.",
        "priority": "STRATEGIC"
      },
      {
        "title": "Delinquency & Margin Telemetry Integration",
        "action": "Link cluster assignments with internal days-past-due (DPD), net interest margin, and interchange ledgers to calibrate expected credit loss and run controlled A/B treatment pilots.",
        "priority": "STRATEGIC"
      }
    ],
    "conclusion": "K-Means segmentation reveals five statistically distinct cardholder economies (p < 0.0001). Separating retention and limit upsells for High-Value Shoppers from installment conversion and early-warning controls for cash advance revolvers aligns growth with credit discipline."
  },
  "dataAnalyticsSupportingFiles": [
    {
      "name": "CC GENERAL.csv",
      "format": "CSV"
    },
    {
      "name": "cc_general_cleaned.csv",
      "format": "CSV"
    },
    {
      "name": "cc_general_transformed.csv",
      "format": "CSV"
    },
    {
      "name": "Credit_Card_Customer_Segmentation_Behavior.xlsx",
      "format": "XLSX"
    },
    {
      "name": "dashboard_excel_full-page.png",
      "format": "PNG"
    },
    {
      "name": "Credit Card Customer Segmentation & Behavior Analysis.pptx",
      "format": "PPTX"
    },
    {
      "name": "Credit Card Customer Segmentation & Behavior Analysis.pdf",
      "format": "PDF"
    },
    {
      "name": "01_profile_data.py",
      "format": "PY"
    },
    {
      "name": "02_clean_transform_analyze.py",
      "format": "PY"
    },
    {
      "name": "03_validate_outputs.py",
      "format": "PY"
    },
    {
      "name": "build_excel_dashboard.py",
      "format": "PY"
    },
    {
      "name": "analysis_summary.json",
      "format": "JSON"
    },
    {
      "name": "01. Business Understanding.md",
      "format": "Markdown"
    },
    {
      "name": "02. Data Understanding.md",
      "format": "Markdown"
    },
    {
      "name": "03. Data Profiling & Quality Assessment.md",
      "format": "Markdown"
    },
    {
      "name": "04. Data Cleaning.md",
      "format": "Markdown"
    },
    {
      "name": "05. Data Transformation.md",
      "format": "Markdown"
    },
    {
      "name": "06. Exploratory Data Analysis.md",
      "format": "Markdown"
    },
    {
      "name": "07. Data Analysis.md",
      "format": "Markdown"
    },
    {
      "name": "08. Data Visualization.md",
      "format": "Markdown"
    },
    {
      "name": "09. Business Insights & Recommendations.md",
      "format": "Markdown"
    },
    {
      "name": "10. Data Analysis Presentation.md",
      "format": "Markdown"
    }
  ]
}
```
