# Credit Card Customer Segmentation & Behavior Analysis

![Project Banner](screenshots/banner.webp)

![Project Type](https://img.shields.io/badge/Project_Type-Hybrid_Analytics-blue)
![Primary Language](https://img.shields.io/badge/Primary_Language-Python-blue)
![Analytics Tools](https://img.shields.io/badge/Analytics_Tools-Microsoft_Excel_%7C_Scikit--learn-orange)
![Data Processing](https://img.shields.io/badge/Data_Processing-Pandas_%7C_NumPy_%7C_SciPy-informational)
![Visualization Tools](https://img.shields.io/badge/Visualization_Tools-Excel_Charts_%7C_Canva-purple)
![Dashboard Platform](https://img.shields.io/badge/Dashboard_Platform-Microsoft_Excel_Dashboard-red)
![Dataset Format](https://img.shields.io/badge/Dataset_Format-CSV_%2F_XLSX-green)
![Project Status](https://img.shields.io/badge/Project_Status-Completed-success)
![Project Year](https://img.shields.io/badge/Project_Year-2026-blue)
![License](https://img.shields.io/badge/License-MIT-yellow)

## Project Overview

This project analyzes the behavioral and financial activity of 8,950 active credit cardholders across a 6 to 12-month tenure window to uncover distinct customer segments, spending channel preferences, and credit utilization risk profiles. Combining a reproducible Python data preparation and K-Means clustering pipeline with an interactive native Microsoft Excel executive dashboard and a 15-slide presentation deck, the project translates raw account-level telemetry into targeted portfolio growth, retention, and credit risk mitigation strategies.

## Business Understanding

Credit card portfolios generate revenue from two behaviorally distinct mechanisms: merchant interchange fees driven by retail purchases (`PURCHASES`) and interest or transaction fees driven by revolving balances (`BALANCE`) and cash advances (`CASH_ADVANCE`). Applying uniform credit limit adjustments, marketing promotions, and collections policies across an unsegmented portfolio wastes promotional spend on dormant accounts while delaying risk controls for liquidity-stressed revolvers. This analysis maps the underlying behavioral heterogeneity of 8,950 cardholders to support evidence-based portfolio decisions.

- **Portfolio Segment Composition:** Identify statistically distinct behavioral clusters across spending, cash advance reliance, balance levels, credit limits, and repayment discipline.
- **Value vs. Risk Concentration:** Quantify which segments drive total retail purchase volume versus which segments concentrate revolving balances and cash advance exposure.
- **Purchase Channel Dynamics:** Compare one-off, installment, mixed, and non-purchasing behaviors to evaluate transaction frequency and full-payment consistency.
- **Credit Utilization & Repayment Discipline:** Assess utilization ratio distributions across risk tiers, focusing on accounts exceeding the 75% critical utilization threshold.
- **Tenure & Credit Limit Associations:** Examine cross-sectional differences in spending, cash advance usage, and credit capacity across 6 to 12-month card tenures.

## Dataset & Data Sources

The analysis is grounded in a single flat tabular account-level dataset (`CC GENERAL.csv`) capturing aggregated cardholder activity, alongside two pipeline-generated analytical outputs preserved separately in `dataset/` so the original source file remains unmodified. Monetary variables are expressed in unlabeled nominal dataset units with no calendar date stamps or demographic attributes.

| Dataset | Source | Period | Rows | Columns | Format |
| :--- | :--- | :--- | ---: | ---: | :--- |
| [CC GENERAL.csv](dataset/CC%20GENERAL.csv) | Credit Card General Cardholder Dataset (Raw Source) | 6–12 Months Tenure | 8,950 | 18 | CSV |
| [cc_general_cleaned.csv](dataset/cc_general_cleaned.csv) | Output of `02_clean_transform_analyze.py` (Imputed & Flagged) | 6–12 Months Tenure | 8,950 | 24 | CSV |
| [cc_general_transformed.csv](dataset/cc_general_transformed.csv) | Output of `02_clean_transform_analyze.py` (Features, K-Means & PCA) | 6–12 Months Tenure | 8,950 | 45 | CSV |

## Tech Stack

| Category | Technology | Purpose |
| :--- | :--- | :--- |
| Programming Language | Python | Automated data profiling, cleaning, feature engineering, clustering, statistical testing, and workbook automation |
| Data Processing | Pandas, NumPy | Tabular data manipulation, ratio calculations, conditional tier assignment, and log1p transformations |
| Statistical & ML Analysis | SciPy, Scikit-learn | Non-parametric Kruskal-Wallis H-tests, Spearman/Pearson correlations, StandardScaler, K-Means clustering, and PCA |
| BI & Dashboarding | Microsoft Excel | Native dark-mode interactive dashboard (`Dashboard`, `Pivot_Analysis`, `Data_Model`) with PivotTables, Slicers, and GETPIVOTDATA KPIs |
| Workbook Automation & Export | PyWin32, PyMuPDF, Pillow | COM automation to build native Excel charts/Slicers, export A3 Landscape PDF, and render 300 DPI full-page PNG |
| Presentation & Reporting | Canva, Markdown | 15-slide executive presentation deck (`.pptx` and `.pdf`) and 10-stage analytical workflow documentation |

## Analytical Workflow

The project follows the standardized 10-stage Data Analytics workflow, with each stage documented in `reports/` and reconciled against the verified metrics in [analysis_summary.json](script/analysis_summary.json).

| No. | Workflow | Status | Documentation |
| :-: | :--- | :--- | :--- |
| 1 | Business Understanding | Mandatory (Completed) | [01. Business Understanding.md](reports/01.%20Business%20Understanding.md) — Business problem, KPIs, scope, and analytical questions (`Q1`–`Q5`) |
| 2 | Data Understanding & Inspection | Mandatory (Completed) | [02. Data Understanding.md](reports/02.%20Data%20Understanding.md) — Schema inspection, 18 variables, granularity, and coverage |
| 3 | Data Profiling & Quality Assessment | Mandatory (Completed) | [03. Data Profiling & Quality Assessment.md](reports/03.%20Data%20Profiling%20%26%20Quality%20Assessment.md) — Completeness (`99.80%`), skewness, zero-inflation, and anomaly audit |
| 4 | Data Cleaning | Conditional (Completed) | [04. Data Cleaning.md](reports/04.%20Data%20Cleaning.md) — Contextual imputation (`314` missing cells), frequency capping, and audit flags |
| 5 | Data Transformation & Preparation | Conditional (Completed) | [05. Data Transformation.md](reports/05.%20Data%20Transformation.md) — `21` derived behavioral ratios, tiers, `log1p + StandardScaler`, and PCA 2D |
| 6 | Exploratory Data Analysis (EDA) | Mandatory (Completed) | [06. Exploratory Data Analysis.md](reports/06.%20Exploratory%20Data%20Analysis.md) — Univariate distributions, utilization/channel breakdowns, and correlations |
| 7 | Statistical Analysis | Conditional (Completed) | [07. Data Analysis.md](reports/07.%20Data%20Analysis.md) — K-Means (`k=2..8` validation, `k=5` selection) and Kruskal-Wallis H-tests (`p < 0.0001`) |
| 8 | Data Visualization | Mandatory (Completed) | [08. Data Visualization.md](reports/08.%20Data%20Visualization.md) — Native Excel dark-mode dashboard architecture, KPIs, Slicers, and 300 DPI export |
| 9 | Insight Generation & Interpretation | Mandatory (Completed) | [09. Business Insights & Recommendations.md](reports/09.%20Business%20Insights%20%26%20Recommendations.md) — Segment economics, risk concentration, and prioritized action plan |
| 10 | Reporting & Business Recommendation | Mandatory (Completed) | [10. Data Analysis Presentation.md](reports/10.%20Data%20Analysis%20Presentation.md) — 15-slide executive deck structure and PPTX/PDF export verification |

## Data Cleaning

Data profiling confirmed zero duplicate rows, zero duplicate `CUST_ID` values, and zero negative figures across all 8,950 records, while identifying 314 missing cells, 8 frequency values above `1.0`, and 25 minor arithmetic inconsistencies. Cleaning was performed without deleting any customer observations or overwriting nominal spend amounts, preserving full portfolio reconciliation (`Total Purchases = 8,978,683.26`, `Total Balance = 14,002,049.71`).

| Issue | Affected Records | Cleaning Action | Audit Flag Created |
| :--- | ---: | :--- | :--- |
| Missing `CREDIT_LIMIT` | 1 (`C15349`, `TENURE = 6`) | Imputed with `TENURE = 6` group median (`1,500.00`) | `IS_CREDIT_LIMIT_IMPUTED` |
| Missing `MINIMUM_PAYMENTS` (`BALANCE = 0`) | 74 | Imputed with `0.00` (no minimum due on zero balance) | `IS_MIN_PAYMENTS_IMPUTED` |
| Missing `MINIMUM_PAYMENTS` (`BALANCE > 0`) | 239 | Imputed proportionally via `BALANCE * 0.460062` (median valid ratio) | `IS_MIN_PAYMENTS_IMPUTED` |
| `CASH_ADVANCE_FREQUENCY > 1.0` | 8 (`1.0909`–`1.5000`) | Preserved raw values in `CASH_ADVANCE_FREQUENCY_RAW` and clipped to `1.0` | `IS_CA_FREQ_CAPPED` |
| `PURCHASES != ONEOFF + INSTALLMENTS` | 19 | Preserved raw nominal figures without altering totals | `IS_PURCHASE_SUM_MISMATCH` |
| `PURCHASES` vs. `PURCHASES_TRX` mismatch | 6 | Preserved raw nominal figures and flagged for audit traceability | `IS_PURCHASE_TRX_MISMATCH` |

1. Load raw `dataset/CC GENERAL.csv` as read-only input (`8,950` rows × `18` columns).
2. Impute the single missing `CREDIT_LIMIT` record using the contextual `TENURE = 6` median (`1,500.00`).
3. Impute `313` missing `MINIMUM_PAYMENTS` records conditionally by balance status (`0.00` for zero-balance accounts; `BALANCE * 0.460062` for positive-balance accounts).
4. Retain raw `CASH_ADVANCE_FREQUENCY` values in an audit column and clip values exceeding `1.0` to enforce `[0, 1]` scale parity.
5. Attach binary audit flags for arithmetic mismatches and export the `24`-column cleaned dataset (`remaining_nulls = 0`).

## Data Transformation & Preparation

To support both multi-dimensional dashboard slicing in Excel and distance-based clustering in Python, `cc_general_cleaned.csv` was enriched with 21 derived variables, resulting in the 45-column `cc_general_transformed.csv` dataset. Monetary and transaction count features exhibited heavy right-skewness (`skew` up to `13.62`), requiring logarithmic compression prior to feature scaling rather than removing legitimate high-volume spenders.

| Transformation Category | Engineered Columns / Technique | Purpose |
| :--- | :--- | :--- |
| Financial & Utilization Ratios | `UTILIZATION_RATIO`, `PAYMENT_TO_MIN_RATIO`, `PAYMENT_TO_BALANCE_RATIO` | Measure credit line intensity and repayment coverage safely with zero-denominator guards |
| Normalized Activity & Ticket Size | `MONTHLY_AVG_PURCHASES`, `MONTHLY_AVG_CASH_ADVANCE`, `MONTHLY_AVG_PAYMENTS`, `TOTAL_VOLUME`, `AVG_PURCHASE_TICKET`, `AVG_CASH_ADVANCE_TICKET` | Normalize activity across 6–12 month tenures and measure average spend per transaction |
| Channel & Dependency Shares | `CASH_ADVANCE_SHARE`, `INSTALLMENT_SHARE` | Quantify reliance on cash advances and installment financing within total card usage |
| Categorical Business Tiers | `UTILIZATION_TIER`, `PURCHASE_CHANNEL_TYPE`, `REPAYMENT_PROFILE`, `CASH_ADVANCE_USER_FLAG`, `TENURE_GROUP` | Enable interactive Excel Slicer filtering across risk tiers, channels, and repayment habits |
| Model Scaling & Projection | `log1p` on 10 skewed variables + `StandardScaler` on 17 features + `PCA_1`, `PCA_2` | Stabilize variance for K-Means clustering and project 17D behavioral space onto 2D (`56.42%` variance) |

1. Compute 11 continuous behavioral and financial ratios with explicit zero-division guards returning `0.0`.
2. Classify each cardholder into categorical business tiers (`UTILIZATION_TIER`, `PURCHASE_CHANNEL_TYPE`, `REPAYMENT_PROFILE`, `CASH_ADVANCE_USER_FLAG`, `TENURE_GROUP`).
3. Apply `np.log1p` to 10 right-skewed monetary and count features and standardize all 17 clustering inputs via `StandardScaler` (`mean = 0`, `std = 1`).
4. Assign deterministic `CLUSTER_ID`, `SEGMENT_NAME`, and `SEGMENT_NAME_EN` labels from `K-Means (k=5)` alongside `PCA_1` and `PCA_2` coordinates.

## Statistical Analysis

Segmentation model selection evaluated `k = 2` through `8` using Inertia, Silhouette Score, Calinski-Harabasz Index, and Davies-Bouldin Index. Selecting `k = 5` improved both Silhouette (`0.2239` vs. `0.2221` at `k = 4`) and Davies-Bouldin (`1.5793` vs. `1.6709` at `k = 4`) while yielding five non-overlapping, actionable customer personas. Because all monetary variables violate normality assumptions, non-parametric Kruskal-Wallis H-tests (`df = 4`) and Spearman rank correlations ($\rho$) were executed to validate segment separation and behavioral relationships.

| Test / Variable | Statistic | Result / p-value | Analytical Interpretation |
| :--- | :--- | :--- | :--- |
| K-Means Model (`k = 5`, `n_init = 20`) | Inertia `77,323.79` / Silhouette `0.2239` | Calinski-Harabasz `2,164.02` / DB `1.5793` | Optimal balance between cluster compactness and business interpretability |
| Kruskal-Wallis: `CASH_ADVANCE` | `H = 6,525.64` | `p < 0.0001` | Strongest separation across segments by cash advance behavior |
| Kruskal-Wallis: `PURCHASES` | `H = 6,231.32` | `p < 0.0001` | Highly significant divergence in retail purchase volume |
| Kruskal-Wallis: `BALANCE` | `H = 4,553.10` | `p < 0.0001` | Distinct revolving balance exposure across the five clusters |
| Kruskal-Wallis: `UTILIZATION_RATIO` | `H = 3,750.97` | `p < 0.0001` | Clear separation between low-utilization shoppers and stressed revolvers |
| Kruskal-Wallis: `PAYMENTS` / `CREDIT_LIMIT` / `PRC_FULL_PAYMENT` / `TENURE` | `H = 2,163.71` / `1,203.49` / `1,166.45` / `192.33` | All `p < 0.0001` | Statistically significant behavioral and capacity differences across all tested metrics |
| Spearman Correlation: `BALANCE` vs. `UTILIZATION_RATIO` | $\rho = +0.8185$ | Strong positive | Revolving balances directly drive credit limit saturation |
| Spearman Correlation: `PURCHASES` vs. `CASH_ADVANCE` | $\rho = -0.3848$ | Moderate negative | Active retail shoppers and cash advance users form distinct behavioral poles |
| Spearman Correlation: `UTILIZATION_RATIO` vs. `PRC_FULL_PAYMENT` | $\rho = -0.5151$ | Moderate-strong negative | High credit utilization sharply reduces full-statement repayment rates |

```python
# Verified K-Means (k=5) and Kruskal-Wallis validation from script/02_clean_transform_analyze.py
X = df[features].copy()
for c in log_cols:
    X[c] = np.log1p(X[c])
Xs = StandardScaler().fit_transform(X)

km5 = KMeans(n_clusters=5, random_state=42, n_init=20)
raw_labels = km5.fit_predict(Xs)

groups = [grp for _, grp in trans_df.groupby("SEGMENT_NAME")]
for c in ["BALANCE", "PURCHASES", "CASH_ADVANCE", "CREDIT_LIMIT", "PAYMENTS", "UTILIZATION_RATIO", "PRC_FULL_PAYMENT", "TENURE"]:
    h_stat, p_val = stats.kruskal(*[g[c].values for g in groups])
```

## Data Dictionary

The table below documents the 18 core source variables in `CC GENERAL.csv` along with the primary segment and risk classifications added in `cc_general_transformed.csv`.

| Field | Data Type | Description |
| :--- | :--- | :--- |
| `CUST_ID` | String | Unique anonymous credit cardholder identifier (`C10001`–`C19190`) |
| `BALANCE` | Float | Remaining balance on the card account available for purchases and cash advances |
| `BALANCE_FREQUENCY` | Float | Frequency of balance updates (`0.0`–`1.0`; `1.0` = frequently updated) |
| `PURCHASES` | Float | Total retail purchase volume charged to the account |
| `ONEOFF_PURCHASES` | Float | Total value of single-payment (one-off) purchases |
| `INSTALLMENTS_PURCHASES` | Float | Total value of purchases made via installment plans |
| `CASH_ADVANCE` | Float | Total cash-in-advance amount withdrawn by the cardholder |
| `PURCHASES_FREQUENCY` | Float | Frequency of purchase activity (`0.0`–`1.0`) |
| `ONEOFF_PURCHASES_FREQUENCY` | Float | Frequency of one-off purchase transactions (`0.0`–`1.0`) |
| `PURCHASES_INSTALLMENTS_FREQUENCY` | Float | Frequency of installment purchase transactions (`0.0`–`1.0`) |
| `CASH_ADVANCE_FREQUENCY` | Float | Frequency of cash advance withdrawals (raw max `1.50`; capped at `1.0` in cleaned data) |
| `CASH_ADVANCE_TRX` | Integer | Total count of cash advance transactions |
| `PURCHASES_TRX` | Integer | Total count of retail purchase transactions |
| `CREDIT_LIMIT` | Float | Assigned credit limit on the cardholder account (`50.00`–`30,000.00`) |
| `PAYMENTS` | Float | Total payment amount remitted by the cardholder |
| `MINIMUM_PAYMENTS` | Float | Minimum required payment obligation (`313` missing values contextually imputed) |
| `PRC_FULL_PAYMENT` | Float | Proportion of billing cycles paid in full (`0.0`–`1.0`) |
| `TENURE` | Integer | Duration of credit card service tenure in months (`6`–`12`) |
| `UTILIZATION_RATIO` | Float | Derived credit utilization (`BALANCE / CREDIT_LIMIT`) |
| `SEGMENT_NAME` / `SEGMENT_NAME_EN` | String | Assigned K-Means behavioral segment label (5 clusters) |

## Data Pipeline & ETL

The analytical pipeline separates raw data ingestion, automated profiling, deterministic cleaning and clustering, native Excel workbook construction, and automated COM validation into modular scripts so every KPI across the CSVs, JSON summary, Excel dashboard, and presentation slides stays 100% synchronized.

```mermaid
flowchart LR
    A["dataset/CC GENERAL.csv (8,950 x 18)"] --> B["script/01_profile_data.py"]
    A --> C["script/02_clean_transform_analyze.py"]
    C --> D["dataset/cc_general_cleaned.csv (8,950 x 24)"]
    C --> E["dataset/cc_general_transformed.csv (8,950 x 45)"]
    C --> F["script/analysis_summary.json"]
    E --> G["dashboard/excel/build_excel_dashboard.py"]
    G --> H["dashboard/excel/Credit_Card_Customer_Segmentation_Behavior.xlsx"]
    G --> I["dashboard/exports/dashboard_excel_full-page.png (300 DPI)"]
    H --> J["script/03_validate_outputs.py"]
    F --> J
```

1. **Profile Raw Data:** `script/01_profile_data.py` audits missing values, duplicate IDs, frequency range violations, and arithmetic mismatches.
2. **Clean, Transform & Cluster:** `script/02_clean_transform_analyze.py` applies contextual imputation, builds 21 behavioral and categorical features, fits `K-Means (k=5)` and 2D PCA, executes Kruskal-Wallis tests, and writes `cc_general_cleaned.csv`, `cc_general_transformed.csv`, and `script/analysis_summary.json`.
3. **Build & Export Native Excel Dashboard:** `dashboard/excel/build_excel_dashboard.py` populates `Data_Model` (`tbl_CCData`), constructs 4 shared-cache PivotTables on `Pivot_Analysis`, designs the dark-mode `Dashboard` sheet with 4 Slicers, 6 KPI cards, 5 native charts, and conditional formatting, and renders a 300 DPI full-page PNG via A3 Landscape PDF.
4. **Automated Reconciliation:** `script/03_validate_outputs.py` opens the Excel workbook via COM, confirms zero formula errors, verifies KPI parity against `analysis_summary.json`, and tests live Slicer filtering (`Segmen 1` filter -> `N = 1,998`).

## Dashboard

The interactive executive dashboard provides portfolio managers, credit risk teams, and card product leads with a single-page dark-mode view of cardholder segmentation, spend concentration, channel mix, and credit utilization risk. Built natively in Microsoft Excel (`Dashboard`, `Pivot_Analysis`, `Data_Model`), it connects shared-cache PivotTables, `GETPIVOTDATA` KPI cards, conditional formatting, and multi-dimensional Slicers without relying on external BI servers.

![Credit Card Customer Segmentation & Behavior Analysis Dashboard](dashboard/exports/dashboard_excel_full-page.png)

The full-page dashboard layout places four interactive Slicers along the top control bar, followed by six dynamic KPI cards summarizing portfolio volume and repayment health, two upper comparison charts contrasting segment portfolio share against per-customer averages, three middle analytical charts covering utilization tier exposure, purchase channel mix, and tenure trends, and a bottom panel pairing a conditionally formatted five-segment summary table with executive strategic insights.

**Key Performance Indicators (KPIs):**
- **Total Cardholders (`8,950`):** Validated count of unique `CUST_ID` accounts (`100%` retained; average tenure `11.5` months).
- **Total Purchase Volume (`8,978,683`):** Aggregate retail spend across all accounts (portfolio mean `1,003` per customer).
- **Total Cash Advance (`8,760,896`):** Aggregate cash advance withdrawals (`48.3%` active cash advance user share).
- **Total Revolving Balance (`14,002,050`):** Aggregate statement balance (`34.8%` portfolio-weighted utilization).
- **Average Credit Limit (`4,494`):** Mean assigned credit limit (`23.1%` of accounts in critical `>75%` utilization).
- **Average Full Payment Rate (`15.4%`):** Mean `PRC_FULL_PAYMENT` across the portfolio (`66.0%` pure revolvers at `0%`).

**Interactive Features & Slicers:**
- **Behavioral Segment Slicer (`Segmen Perilaku`):** Filters all PivotTables, KPI cards, and charts across the five K-Means behavioral clusters.
- **Utilization Tier Slicer (`Tier Utilisasi`):** Isolates accounts by credit limit saturation (`Rendah <10%`, `Moderat 10-30%`, `Tinggi 30-75%`, `Kritis >75%`).
- **Purchase Channel Slicer (`Kanal Belanja`):** Segments portfolio metrics by `Campuran` (Mixed), `Cicilan Saja` (Installments Only), `One-Off Saja`, and `Non-Pembeli`.
- **Repayment Profile Slicer (`Profil Pelunasan`):** Cross-filters metrics by `Pembayar Penuh Konsisten (100%)`, `Pembayar Penuh Sebagian`, and `Revolver Murni (0%)`.

**Deliverable & Access Links:**
- **Excel Workbook Source:** [Credit_Card_Customer_Segmentation_Behavior.xlsx](dashboard/excel/Credit_Card_Customer_Segmentation_Behavior.xlsx)
- **Workbook Automation Builder:** [build_excel_dashboard.py](dashboard/excel/build_excel_dashboard.py)
- **Full-Page Export Image:** [dashboard_excel_full-page.png](dashboard/exports/dashboard_excel_full-page.png)

## Data Visualizations

The analytical narrative and segment evidence are presented through 15 sequential visual slides (`Slide 01` through `Slide 15`) exported from the executive deck in `screenshots/`, tracing the investigation from business framing and data preparation through statistical clustering, channel economics, and the 90-day action roadmap.

### Slide 01 — Cover Slide: Credit Card Customer Segmentation & Behavior Analysis

![Slide 01 — Cover Slide](screenshots/Slide%2001.webp)

The title slide establishes the executive identity of the study, framing the 2026 credit card portfolio segmentation analysis prepared for retail banking, credit risk, and card product stakeholders. Its dark-slate visual design introduces the central analytical theme of decoding cardholder spending and liquidity behaviors at scale.

### Slide 02 — Executive Summary: Portfolio Scale, Value Signal & Risk Signal

![Slide 02 — Executive Summary](screenshots/Slide%2002.webp)

This three-pillar summary distills the investigation into scale (`8,950` cardholders retained across 17 behavioral features), value concentration (high-value shoppers driving disproportionate retail spend), and risk concentration (balances and cash advances clustered among high-utilization revolvers). It establishes the core strategic imperative to separate growth retention programs from collections and risk-mitigation interventions.

### Slide 03 — Business Context & Problem Statement

![Slide 03 — Business Context & Problem Statement](screenshots/Slide%2003.webp)

The problem statement contrasts uniform, unsegmented portfolio management—which leads to untargeted promotions, imprecise credit limits, and delayed risk detection—against a `value x channel x risk` behavioral lens. By highlighting how portfolio-wide averages mask stark differences in financing needs and balance risk, the slide justifies multi-dimensional customer segmentation.

### Slide 04 — Business Objectives & Five Analytical Questions

![Slide 04 — Business Objectives & Analytical Questions](screenshots/Slide%2004.webp)

Five structured analytical questions (`1`–`5`) anchor the scope of the project, moving sequentially from identifying which segments generate the highest purchase value and which carry balance risk to evaluating dominant shopping channels, tenure-utilization dynamics, and prioritized segment treatments. This question framework links statistical modeling directly to operational banking decisions.

### Slide 05 — Dataset Overview & Analytical Scope

![Slide 05 — Dataset Overview & Scope](screenshots/Slide%2005.webp)

Four summary cards define the analytical grain as `8,950` unique customers measured across 17 numerical attributes and a `6–12` month tenure horizon, spanning balance and utilization, one-off versus installment purchases, cash advances and payments, and transaction frequencies and limits. The bottom scope callout explicitly notes the absence of demographic, merchant category, transaction date, delinquency, and profit margin fields.

### Slide 06 — Data Quality & Contextual Imputation Pipeline

![Slide 06 — Data Quality & Contextual Imputation](screenshots/Slide%2006.webp)

The data quality flow traces how all `8,950` raw records are preserved through targeted imputation of `313` missing `MINIMUM_PAYMENTS` values (contextually by balance status) and `1` missing `CREDIT_LIMIT` record (`TENURE = 6` median), followed by `log1p` transformation and scaling. Rather than discarding high-spending or high-advance statistical outliers, the pipeline retains legitimate extreme behavior while stabilizing feature variance for clustering.

### Slide 07 — Analytical Methodology & Six-Stage Modeling Approach

![Slide 07 — Analytical Methodology & Approach](screenshots/Slide%2007.webp)

This process diagram outlines the six-stage analytical pipeline: data audit and cleaning, behavioral feature engineering, logarithmic transformation (`log1p`), `StandardScaler` normalization, `K-Means (k=5)` clustering, and cluster profiling with validation. Selection of `k = 5` balances Silhouette, Calinski-Harabasz, and Davies-Bouldin scores with business interpretability, backed by Kruskal-Wallis testing across clusters.

### Slide 08 — Overall Performance Overview (Portfolio Baseline)

![Slide 08 — Overall Performance Overview](screenshots/Slide%2008.webp)

Five baseline KPI cards and a horizontal comparison bar chart summarize average per-cardholder metrics prior to segmentation: `1,564` balance, `1,003` purchases, `979` cash advance, `4,494` credit limit, and `1,733` payments. The visual immediately reveals that aggregate cash advance volume nearly matches retail purchase volume across the portfolio, underscoring the dual nature of card usage. *(Note: the Canva chart axis displays a default `$` prefix, whereas the dataset values represent unlabeled nominal units.)*

### Slide 09 — Key Findings I: Five Behavioral Segments & Relative Economics

![Slide 09 — Five Behavioral Segments](screenshots/Slide%2009.webp)

Grouped bars compare each cluster's Purchase Index and Balance Index relative to the portfolio mean (`= 100`), paired with segment share callouts on the right. `Segmen 1: Pembeli Aktif` (`22.3%` of customers) commands `59.7%` of purchases with `1.0%` cash advance share, whereas `Segmen 2` (`15.3%`) and `Segmen 3` (`28.0%`) together account for `72.0%` of balances and `96.4%` of cash advance volume.

### Slide 10 — Key Findings II: Purchase Channel Mix & Key Correlations

![Slide 10 — Purchase Channel Mix & Correlations](screenshots/Slide%2010.webp)

A donut chart breaks down cardholders by purchase channel (`31%` Mixed/Campuran, `25%` Installments, `21%` One-Off, `23%` Inactive/Non-purchasers), alongside four correlation metric cards illustrating the relationship between purchases and transaction counts, balances and cash advances, credit limits and payments, and tenure and purchases. The combined view demonstrates that multi-channel shoppers generate the vast majority of retail spend while non-purchasers carry heavy cash-advance-driven balances.

### Slide 11 — Key Findings III: Utilization Risk & Cross-Sectional Tenure Patterns

![Slide 11 — Utilization Risk & Tenure Patterns](screenshots/Slide%2011.webp)

Dual bar charts examine balance escalation across rising credit utilization bands alongside average purchases versus cash advances across tenure groups (`6–8`, `9–11`, and `12` months). A risk highlight at the bottom flags `2,065` customers (`23.1%`) in the critical `>75%` utilization zone whose average full-payment rate drops to just `0.56%`, prioritizing them for early monitoring.

### Slide 12 — Business Insights & Segment Treatment Matrix

![Slide 12 — Business Insights & Segment Treatment Matrix](screenshots/Slide%2012.webp)

Each of the five segments is mapped to a distinct strategic posture: `GROW` for High-Value Active Shoppers (benefits and selective limit reviews), `DEEPEN` for Frequent Installment Payers (merchant financing), `BUILD` for High-Utilization Hybrid Revolvers (converting cash advance debt into structured installments), `PROTECT` for Cash Advance Reliant Revolvers (early warning and affordability checks), and `TEST` for Dormant Holders (low-cost reactivation). A methodological caution notes that patterns are associative rather than causal and require experimental validation before full-scale rollout.

### Slide 13 — 90-Day Prioritized Action Plan

![Slide 13 — 90-Day Action Plan](screenshots/Slide%2013.webp)

The execution table ranks five concrete initiatives across priority tiers `P0` to `P2` with assigned functional owners and monitoring KPIs. Immediate `P0` action targets risk rules for heavy cash advance users (`Risk`: utilization and roll-rate), followed by `P1` retention for high-value shoppers (`CRM`) and targeted installment offers (`Product`), and `P2` mixed-channel cross-selling (`Growth`) and dormant reactivation testing (`CRM`).

### Slide 14 — Conclusion & Decision Engine Roadmap

![Slide 14 — Conclusion & Decision Engine Roadmap](screenshots/Slide%2014.webp)

A four-phase operationalization timeline (`0–30` Days Operationalize, `31–60` Days Test, `61–90` Days Scale, `>90` Days Learn) outlines how static segmentation transitions into a continuous decision engine through dashboard deployment, A/B treatment testing, risk recalibration, and future CLV layering. The closing takeaway reinforces that optimal portfolio performance relies on matching treatments to each customer's value, channel, and risk profile.

### Slide 15 — Appendix: Model Validation & Reproducibility Metrics

![Slide 15 — Appendix Supporting Information](screenshots/Slide%2015.webp)

Six technical validation cards summarize the statistical integrity of the `k = 5` segmentation model: Silhouette Score `0.2239`, Calinski-Harabasz Index `2,164.02`, Davies-Bouldin Index `1.5793`, Kruskal-Wallis `p < 0.0001` across core behavioral features, `314` contextually imputed missing cells with zero deleted rows, and `k = 5` business-interpretable clusters. The footer documents reproducibility controls including fixed random seeds, saved cluster centroids, and pre-campaign tier definitions.

## Key Findings & Insights

Analysis of the `8,950` cardholder profiles and `K-Means (k=5)` clusters reveals sharp structural polarization across spending generation, cash advance reliance, and repayment health.

- **Bipolar Portfolio Activity:** Total retail purchases (`8,978,683.26`) and total cash advances (`8,760,896.46`) are nearly equal in nominal volume, yet they are negatively correlated at the individual level ($\rho_{\text{Spearman}} = -0.3848$), driven by largely separate customer groups.
- **High-Value Spend Concentration:** **Segment 1 (High-Value Active Shoppers, `n = 1,998` / `22.32%`)** generates **`59.68%` of total purchases** (`mean 2,681.91`) while maintaining healthy utilization (`29.21%`) and minimal cash advance usage (`1.02%` share).
- **Balance & Liquidity Risk Concentration:** **Segment 3 (Cash Advance Reliant Revolvers, `n = 2,507`)** and **Segment 2 (High-Utilization Hybrid Revolvers, `n = 1,370`)** comprise `43.32%` of cardholders yet hold **`72.02%` of total balances** and **`96.42%` of total cash advances**, with `~60–61%` average utilization and `<4%` full-payment rates.
- **Multi-Channel Spend Multiplier:** Mixed-channel shoppers (`Campuran`, `n = 2,774` / `30.99%`) account for **`70.06%` of total purchase volume** (`mean 2,267.81`), whereas `2,042` non-purchasers (`22.82%`) carry an elevated mean balance (`2,147.76`) driven by cash advances.
- **Installment Discipline & Dormant Capacity:** **Segment 4 (`n = 1,867` / `20.86%`)** exhibits the highest purchase frequency (`0.798`) and highest full-payment rate (`30.23%`), while **Segment 5 (`n = 1,208` / `13.50%`)** holds `10.73%` of total credit limits (`mean 3,572.55`) at just `4.58%` utilization.

| Finding | Evidence / Metric | Interpretation |
| :--- | :--- | :--- |
| Segment 1 Spend Dominance | `22.32%` of customers -> `59.68%` of purchases (`1.02%` cash advance share) | Core interchange revenue engine with low liquidity stress and strong retention priority |
| Segment 2 & 3 Risk Concentration | `43.32%` of customers -> `72.02%` of balance & `96.42%` of cash advances | Primary source of revolving balance exposure requiring early warning and installment conversion |
| Critical Utilization Repayment Drop | `23.07%` (`2,065` accounts) at `>75%` utilization -> `0.56%` full pay vs. `36.09%` at `<10%` | High limit saturation is strongly associated with inability to clear monthly statements |
| Mixed-Channel Spend Concentration | `30.99%` of customers -> `70.06%` of purchases (`mean 2,267.81`) | Combining one-off and installment spending unlocks substantially higher wallet share |
| Segment 4 Repayment Stability | `20.86%` of customers -> `30.23%` full pay & `0.798` purchase frequency | Predictable, low-risk installment users suited for merchant financing partnerships |
| Segment 5 Idle Credit Capacity | `13.50%` of customers -> `10.73%` credit limit share & `4.58%` utilization | Underutilized credit allocation suited for time-bound reactivation or limit reallocation |

## Reporting & Business Recommendations

The statistical validation (`Kruskal-Wallis p < 0.0001` across all tested metrics) confirms that uniform portfolio treatments misallocate both marketing capital and credit risk capacity. Because the dataset is cross-sectional without historical default labels or internal interest/interchange rates, recommendations prioritize risk-adjusted interventions tested via controlled A/B pilots before portfolio-wide scaling.

1. **Deploy Early-Warning Controls & Installment Conversion for Segments 2 & 3 (`HIGH`):** Freeze automated credit limit increases for accounts with `UTILIZATION_RATIO > 75%` and active cash advances (`n = 2,065` critical accounts overall), while offering structured fixed-rate balance-to-installment conversion plans to reduce revolving liquidity strain.
2. **Launch Benefit-Led Retention & Selective Limit Upsells for Segment 1 (`HIGH`):** Protect `1,998` High-Value Active Shoppers (`59.68%` spend share, `29.21%` mean utilization) through tiered retail rewards, merchant cashback, and selective credit limit reviews for accounts with `CASH_ADVANCE = 0` and utilization `<40%`.
3. **Execute Mixed-Channel & 0% Installment Cross-Sell for Segment 4 & One-Off Buyers (`MEDIUM`):** Target `1,867` Frequent Installment Payers and `1,874` One-Off-only buyers with merchant 0% installment offers to encourage mixed-channel adoption (`70.06%` spend benchmark) and expand average ticket size.
4. **Run 60-Day Dormant Reactivation & Limit Reallocation for Segment 5 (`STRATEGIC`):** Target `1,208` Low-Activity Dormant Holders (`4.58%` utilization, `10.73%` limit share) with a low-cost first-transaction cashback campaign; reallocate idle credit capacity if accounts remain inactive after 90 days.
5. **Integrate Delinquency & Margin Telemetry for Next-Phase Modeling (`STRATEGIC`):** Connect segment assignments with internal days-past-due (DPD), net interest margin, and interchange fee ledgers to calibrate expected credit loss (ECL) and measure causal uplift from segment A/B experiments.

## Analysis Presentation

An executive 15-slide presentation deck synthesized in Canva translates the full analytical workflow, cluster economics, channel insights, and 90-day implementation plan for executive and cross-functional stakeholders. Both editable PowerPoint and static PDF deliverables are included in `presentation/`.

- **Executive Narrative & Framing:** Covers the business problem, five analytical questions, dataset scope boundaries, and contextual imputation methodology (Slides 1–7).
- **Quantitative Evidence & Segment Economics:** Presents portfolio baselines, five-cluster relative indices, channel mix donut breakdown, correlations, and utilization/tenure risk visuals (Slides 8–11).
- **Strategic Decision Roadmap:** Delivers the Grow/Deepen/Build/Protect/Test treatment matrix, `P0`–`P2` 90-day action plan, operationalization timeline, and model validation appendix (Slides 12–15).
- **PowerPoint Deliverable:** [Credit Card Customer Segmentation & Behavior Analysis.pptx](presentation/Credit%20Card%20Customer%20Segmentation%20%26%20Behavior%20Analysis.pptx)
- **PDF Deliverable:** [Credit Card Customer Segmentation & Behavior Analysis.pdf](presentation/Credit%20Card%20Customer%20Segmentation%20%26%20Behavior%20Analysis.pdf)

## Reproducibility & Execution

To reproduce the complete data pipeline, rebuild the native Excel dashboard, and verify KPI reconciliation locally on Windows (with Microsoft Excel installed for COM automation and `03_validate_outputs.py`), follow the steps below from the repository root.

1. **Clone the repository and navigate to the project directory:**
   ```bash
   git clone https://github.com/weztcy/Credit-Card-Customer-Segmentation-Behavior-Analysis.git
   cd "Credit Card Customer Segmentation & Behavior Analysis"
   ```
2. **Create a Python virtual environment and install the required packages:**
   ```bash
   python -m venv .venv
   .venv\Scripts\activate
   pip install pandas numpy scipy scikit-learn pywin32 pymupdf pillow
   ```
3. **Run raw dataset profiling, cleaning, feature engineering, clustering, and statistical tests:**
   ```bash
   python script/01_profile_data.py
   python script/02_clean_transform_analyze.py
   ```
4. **Rebuild the native dark-mode Excel dashboard and export the 300 DPI full-page PNG (Windows + Microsoft Excel):**
   ```bash
   python dashboard/excel/build_excel_dashboard.py
   ```
5. **Run automated Excel formula, KPI reconciliation, and Slicer validation:**
   ```bash
   python script/03_validate_outputs.py
   ```
6. **Explore interactively in Microsoft Excel:** Open [Credit_Card_Customer_Segmentation_Behavior.xlsx](dashboard/excel/Credit_Card_Customer_Segmentation_Behavior.xlsx) and use the four Slicers on the `Dashboard` sheet to dynamically filter KPIs, PivotTables, and charts.

## Contributing

Contributions, analytical enhancements, and documentation improvements are welcome through the standard pull request workflow below.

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
