# Retail Sales Analytics Report

**Author:** Sampeta Ganesh  
**Project:** Retail Sales Analytics Report – Business Performance, Insights and Recommendations

## Project overview

A beginner-friendly, reproducible retail transaction analysis using Python. The project cleans a real public dataset, calculates sales and customer metrics, creates eight PNG charts, and generates a formatted Word business report.

## Business problem

Retail stakeholders need a clear baseline for sales, order value, product performance, customer purchasing patterns, and geographic performance. This project turns raw invoice lines into measurable, documented insights and practical follow-up actions.

## Objectives

- Inspect and clean real transaction data, documenting exclusions and missing values.
- Measure revenue, orders, quantity, average order value, and customer activity.
- Explore monthly, product, inferred product-group, and country-level sales.
- Summarize distributions and relevant transaction-level correlations.
- Produce a polished Word report and reproducible analysis notebook.

## Dataset source

The project uses the **Online Retail** dataset from the [UCI Machine Learning Repository](https://archive.ics.uci.edu/dataset/352/online+retail), DOI [10.24432/C5BW33](https://doi.org/10.24432/C5BW33). It contains actual online retail transactions from 2010–2011; this is not synthetic data.

The source provides product descriptions and countries, but **does not provide product categories or geographic regions**. Category charts use an explicitly provisional, keyword-based grouping of descriptions; geographic comparisons use country. Neither should be mistaken for source-provided business dimensions.

## Technologies

Python 3.13 (or compatible Python 3.10+), Pandas, NumPy, Matplotlib, Seaborn, Jupyter Notebook, python-docx, and openpyxl.

## Installation

Open a terminal in this project folder and run:

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

In the VS Code notebook, select `.venv\Scripts\python.exe` as the kernel. If the Python launcher is unavailable, create the environment with your installed Python 3 interpreter and use its `.venv\Scripts\python.exe`.

## How to run

Run the end-to-end pipeline:

```powershell
.\.venv\Scripts\python.exe src\analysis.py
```

Or open and run all cells in `notebooks\Retail_Sales_Analysis.ipynb`. Both methods regenerate the cleaned CSV, charts, JSON summary, and Word report.

## Analysis performed

- Dataset dimensions, column types, missing values, and exact duplicates.
- Cleaning of invalid dates, missing or non-positive quantities/prices, cancellation invoices, and missing product IDs.
- Revenue (`quantity × unit price`), monthly trends, category-group and product performance, customer purchasing, and country comparisons.
- Mean, median, mode, minimum, maximum, standard deviation, revenue distributions, and Pearson correlations.
- Twelve evidence-based findings and business recommendations.

Returns/cancellations and invalid sales lines are excluded from positive-sales KPIs. Valid sales lines without customer IDs remain in sales totals but not customer profiling. Revenue is not profit: the source has no costs, margin, shipping, or tax.

## Key findings

Calculated from cleaned transactions dated **2010-12-01 to 2011-12-09**:

- The source contains **541,909 rows**; **524,878 positive sales lines** remain after cleaning and **19,960 distinct orders** are included.
- Positive-line revenue is **£10,642,110.80** on **5,572,420 units**. Revenue is quantity multiplied by listed unit price, not profit.
- Average order value is **£533.17**, while the median is **£303.30**, showing a right-skewed order-value distribution.
- **November 2011** is the highest-revenue month at **£1,503,866.78** (14.1% of observed revenue); this is a historical peak, not a forecast.
- **REGENCY CAKESTAND 3 TIER** is the leading merchandise item at **£174,156.54** after excluding postage/manual/adjustment charges from product rankings. Those charges remain in total revenue.
- The **United Kingdom** contributes **£9,001,744.09** (84.6%) of positive-line revenue. Geography is country-level, not source-provided regions.
- **2,845 of 4,338 known customers (65.6%)** placed at least two orders. The top 10% of known customers account for 61.5% of revenue attached to known customer IDs.
- The provisional description-based taxonomy places **£4,387,676.14** (41.2%) in “Other / Unclassified,” making product-catalog validation a priority.
- Cleaning removed **5,268 exact duplicate rows** and **11,763 invalid/return/cancellation lines**. Another **132,186 valid sales lines** have no customer ID and are retained only in sales totals.

The script writes all calculated metrics and twelve findings to `reports\analysis_summary.json`. Charts, findings, and interpretations are also embedded in `reports\Retail_Sales_Analytics_Report.docx`.

## Business recommendations

- Protect availability of high-revenue products after validating stock-outs, supplier lead times, and gross margin.
- Use monthly patterns as planning signals, not forecasts; compare like-for-like periods.
- Validate inferred product groups against an official product catalog.
- Examine country-level assortment, service, and delivery economics before reallocating investment.
- Improve customer ID capture and combine transaction data with cost, inventory, and returns data.
- Track retention and customer concentration while broadening the active-customer base.

## Charts preview

Charts are saved in `charts\`:

| Visualization | File |
|---|---|
| Monthly sales trend | `monthly_sales_trend.png` |
| Revenue by inferred product category | `category_wise_revenue.png` |
| Top 10 products by revenue | `top_10_products.png` |
| Top countries by revenue | `country_sales_comparison.png` |
| Customer purchasing patterns | `customer_purchasing_analysis.png` |
| Revenue distribution | `revenue_distribution.png` |
| Monthly revenue and order comparison | `sales_performance_comparison.png` |
| Transaction metric correlations | `correlation_heatmap.png` |

## Folder structure

```text
Analytics_Report_Insights/
├── data/
│   ├── retail_sales.csv
│   └── cleaned_retail_sales.csv
├── notebooks/
│   └── Retail_Sales_Analysis.ipynb
├── charts/
├── reports/
│   ├── Retail_Sales_Analytics_Report.docx
│   └── analysis_summary.json
├── src/
│   └── analysis.py
├── requirements.txt
├── README.md
└── .gitignore
```

## Author

**Sampeta Ganesh**

## References

- Chen, D. (2015). *Online Retail* [Dataset]. UCI Machine Learning Repository. <https://archive.ics.uci.edu/dataset/352/online+retail>
- Dataset DOI: <https://doi.org/10.24432/C5BW33>
