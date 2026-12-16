# Week 3: Visualise The Data — Retail Sales Analytics

**Yuva Intern Data Analytics Winter Internship (Week 3 Submission)**

## Project Overview
This project builds on Week 1 (data cleaning) and Week 2 (formula-driven Excel analysis) of the **Sample Superstore** retail dataset (January 2015 – December 2018) to deliver executive-ready data visualizations, an interactive single-page BI dashboard, and a 3-page analytical internship report.

## Validated Dataset & KPIs
All metrics were independently recalculated in Python from `data/cleaned_dataset.csv` and reconciled against Week 2 results with **zero discrepancies**:
- **Records:** 9,993 rows across 21 columns (0 missing values, 0 duplicates)
- **Orders & Customers:** 5,009 unique orders | 793 unique customers
- **Date Range:** 2015-01-03 to 2018-12-30
- **Total Sales:** `$2,296,919.49`
- **Total Profit:** `$286,409.08`
- **Profit Margin:** `12.47%`
- **Loss-Making Transaction Lines:** `1,870` (`18.71%` of lines)

## Folder Structure
```text
Week3_Visualise_The_Data/
├── analysis/
│   └── week3_analysis.py               # Data validation, 300 DPI chart generation, JSON export
├── charts/
│   ├── 01_sales_by_category.png        # Horizontal bar chart: Category sales & share
│   ├── 02_monthly_sales_trend.png      # 48-month line chart with linear trend & peak callout
│   ├── 03_segment_contribution.png     # Donut chart: Customer segment revenue share
│   ├── 04_regional_profitability.png   # Bar chart: Regional profit & margin with $0 baseline
│   └── 05_discount_vs_profit.png       # Transaction-level scatter plot with $0 & OLS trendline
├── dashboard/
│   ├── build_dashboard.py              # Generates self-contained index.html
│   ├── dashboard_data.json             # Validated metrics & chart series
│   ├── index.html                      # Interactive Executive Dashboard
│   └── dashboard_screenshot.png        # High-resolution dashboard capture
├── data/
│   └── cleaned_dataset.csv             # Validated Sample Superstore dataset
├── report/
│   ├── build_report.py                 # Generates 3-page .docx and .pdf reports
│   ├── Week3_Visualise_The_Data_Report.docx
│   └── Week3_Visualise_The_Data_Report.pdf
└── README.md
```

## How to Open the Executive Dashboard
1. Navigate to `Week3_Visualise_The_Data/dashboard/index.html`.
2. Double-click `index.html` (or open it in Chrome/Edge/Firefox). Because all validated data and SVG/Canvas chart renderers are self-contained inside `index.html`, it works immediately offline with interactive hover tooltips—no local server or internet connection required.

## How to Reproduce All Outputs
From the `week 3` workspace root:
```powershell
python Week3_Visualise_The_Data\analysis\week3_analysis.py
python Week3_Visualise_The_Data\dashboard\build_dashboard.py
python Week3_Visualise_The_Data\report\build_report.py
```

## References
- **Dataset:** [Sample Superstore Dataset (Kaggle)](https://www.kaggle.com/datasets/leonism/sample-superstore)
- **Visualization Research:** [How to Choose the Right Data Visualization (Atlassian)](https://www.atlassian.com/data/charts/how-to-choose-data-visualization)
