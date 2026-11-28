"""Reproducible retail sales analysis, chart generation, and Word reporting.

The source is the UCI Online Retail dataset. It has product descriptions, but
does not supply product categories or geographic regions. Product categories
in this analysis are transparent, keyword-based groups; geography is reported
at the source's country level rather than inventing regional assignments.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")

import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


PROJECT_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = PROJECT_DIR / "data"
CHART_DIR = PROJECT_DIR / "charts"
REPORT_PATH = PROJECT_DIR / "reports" / "Retail_Sales_Analytics_Report.docx"
RAW_PATH = DATA_DIR / "retail_sales.csv"
CLEAN_PATH = DATA_DIR / "cleaned_retail_sales.csv"
SUMMARY_PATH = PROJECT_DIR / "reports" / "analysis_summary.json"

SOURCE_URL = "https://archive.ics.uci.edu/dataset/352/online+retail"
SOURCE_DOI = "https://doi.org/10.24432/C5BW33"
AUTHOR = "Sampeta Ganesh"
CURRENCY = "GBP"

PALETTE = {
    "navy": "#17324D",
    "blue": "#2878B5",
    "teal": "#28A197",
    "gold": "#E7A33E",
    "red": "#C45A5A",
    "light": "#EDF3F7",
}


def _money(value: float) -> str:
    """Format a GBP amount for the report."""
    if value != 0 and abs(value) < 0.01:
        return "< £0.01"
    return f"£{value:,.2f}"


def _category_from_description(description: str) -> str:
    """Apply a simple and auditable keyword taxonomy to product descriptions."""
    text = str(description).lower()
    patterns = [
        ("Services & Charges", r"\b(postage|manual|discount|bank charges|adjustment|amazon fee|carriage|dotcom)\b"),
        ("Seasonal & Party", r"\b(christmas|easter|halloween|valentine|party|bunting)\b"),
        ("Lighting", r"\b(lamp|light|lantern|candle)\b"),
        ("Accessories", r"\b(bag|keyring|jewell?ery|necklace|bracelet|scarf|hat|belt)\b"),
        ("Stationery & Paper", r"\b(paper|notebook|pen|pencil|stationery|postage)\b"),
        ("Toys & Leisure", r"\b(toy|game|puzzle|craft|garden|sports|playing)\b"),
        (
            "Home & Kitchen",
            r"\b(mug|kitchen|plate|cutlery|napkin|bowl|glass|jug|dish|tea|cake|"
            r"cup|teapot|kettle|towel|storage|tray|tin|jar)\b",
        ),
        (
            "Gifts & Decor",
            r"\b(decoration|ornament|frame|holder|wall|cushion|sign|gift|"
            r"mirror|vase|home|decor)\b",
        ),
    ]
    for category, pattern in patterns:
        if re.search(pattern, text):
            return category
    return "Other / Unclassified"


def _normalize_columns(frame: pd.DataFrame) -> pd.DataFrame:
    """Map the published workbook's column labels to stable Python names."""
    aliases = {
        "Invoice": "order_id",
        "InvoiceNo": "order_id",
        "StockCode": "product_id",
        "Description": "product_name",
        "Quantity": "quantity",
        "InvoiceDate": "order_date",
        "Price": "unit_price",
        "UnitPrice": "unit_price",
        "Customer ID": "customer_id",
        "CustomerID": "customer_id",
        "Country": "country",
    }
    normalized = frame.rename(columns=aliases).copy()
    required = [
        "order_id", "product_id", "product_name", "quantity",
        "order_date", "unit_price", "customer_id", "country",
    ]
    missing = set(required).difference(normalized.columns)
    if missing:
        raise ValueError(f"Dataset is missing required columns: {sorted(missing)}")
    return normalized[required]


def load_and_clean_data() -> tuple[pd.DataFrame, dict[str, Any]]:
    """Load the supplied source CSV, clean sales lines, and save a clean copy."""
    if not RAW_PATH.exists():
        raise FileNotFoundError(
            f"Raw dataset not found at {RAW_PATH}. See README.md for the UCI download."
        )

    source = pd.read_csv(RAW_PATH, encoding="utf-8")
    source_columns = [
        {"name": str(column), "data_type": str(dtype)}
        for column, dtype in source.dtypes.items()
    ]
    raw = _normalize_columns(source)
    raw_rows = len(raw)
    missing_before = raw.isna().sum().to_dict()

    # Exact duplicate rows are redundant; keep the first occurrence.
    data = raw.drop_duplicates().copy()
    duplicate_rows = raw_rows - len(data)

    data["order_id"] = data["order_id"].astype("string").str.strip()
    data["product_id"] = data["product_id"].astype("string").str.strip()
    data["product_name"] = data["product_name"].astype("string").str.strip()
    data["country"] = data["country"].astype("string").str.strip()
    missing_product_names_filled = int(data["product_name"].isna().sum())
    data["quantity"] = pd.to_numeric(data["quantity"], errors="coerce")
    data["unit_price"] = pd.to_numeric(data["unit_price"], errors="coerce")
    data["customer_id"] = pd.to_numeric(data["customer_id"], errors="coerce")
    # The source export uses ISO timestamps (YYYY-MM-DD); do not apply day-first
    # parsing because it can swap month and day and discard valid transactions.
    data["order_date"] = pd.to_datetime(data["order_date"], errors="coerce")

    # Fill descriptive fields only; retain missing customer IDs so valid sales
    # remain in business totals, while excluding unknown customers from profiles.
    data["product_name"] = data["product_name"].fillna("Unknown product")
    data["country"] = data["country"].replace("", pd.NA).fillna("Unknown country")

    valid_date = data["order_date"].notna()
    valid_values = (
        data["quantity"].notna()
        & data["unit_price"].notna()
        & (data["quantity"] > 0)
        & (data["unit_price"] > 0)
    )
    valid_order = (
        data["order_id"].notna()
        & data["order_id"].ne("")
        & ~data["order_id"].str.startswith("C", na=False)
    )
    valid_product = data["product_id"].notna() & data["product_id"].ne("")
    keep = valid_date & valid_values & valid_order & valid_product
    invalid_or_return_rows = int((~keep).sum())
    clean = data.loc[keep].copy()

    clean["quantity"] = clean["quantity"].astype("int64")
    clean["unit_price"] = clean["unit_price"].astype("float64")
    clean["customer_id"] = clean["customer_id"].astype("Int64")
    clean["revenue"] = clean["quantity"] * clean["unit_price"]
    clean["month"] = clean["order_date"].dt.to_period("M").astype(str)
    clean["product_category"] = clean["product_name"].map(_category_from_description)
    clean = clean.sort_values(["order_date", "order_id", "product_id"]).reset_index(drop=True)

    DATA_DIR.mkdir(parents=True, exist_ok=True)
    clean.to_csv(CLEAN_PATH, index=False, date_format="%Y-%m-%d %H:%M:%S")
    cleaning = {
        "raw_rows": raw_rows,
        "source_dimensions": [int(source.shape[0]), int(source.shape[1])],
        "source_columns": source_columns,
        "exact_duplicates_removed": int(duplicate_rows),
        "invalid_returns_or_sales_lines_removed": invalid_or_return_rows,
        "clean_rows": int(len(clean)),
        "missing_values_before_cleaning": {
            str(key): int(value) for key, value in missing_before.items()
        },
        "missing_customer_ids_retained": int(clean["customer_id"].isna().sum()),
        "missing_product_names_filled": missing_product_names_filled,
        "excluded_criteria": (
            "Unparseable dates, non-positive/missing quantity or unit price, "
            "cancellation invoices (InvoiceNo starts with C), and missing product IDs."
        ),
    }
    return clean, cleaning


def _build_analysis(clean: pd.DataFrame, cleaning: dict[str, Any]) -> dict[str, Any]:
    """Calculate KPIs, descriptive statistics, trends, and evidence-based findings."""
    total_revenue = float(clean["revenue"].sum())
    total_quantity = int(clean["quantity"].sum())
    order_totals = clean.groupby("order_id", observed=True)["revenue"].sum()
    monthly = (
        clean.groupby(clean["order_date"].dt.to_period("M"))["revenue"]
        .sum()
        .sort_index()
    )
    monthly_orders = clean.groupby(clean["order_date"].dt.to_period("M"))["order_id"].nunique()
    category_revenue = clean.groupby("product_category")["revenue"].sum().sort_values(
        ascending=False
    )
    # Postage, manual, and adjustment codes are transaction charges, not
    # merchandise. Keep them in total revenue but exclude them from product rank.
    non_merchandise_pattern = (
        r"\b(?:postage|manual|discount|bank charges|adjustment|amazon fee|carriage|dotcom)\b"
    )
    merchandise = clean.loc[
        ~clean["product_name"].str.contains(non_merchandise_pattern, case=False, na=False)
        & ~clean["product_id"].str.upper().isin(
            {"DOT", "POST", "M", "D", "AMAZONFEE", "BANK CHARGES"}
        )
    ]
    product_revenue = (
        merchandise.groupby(["product_id", "product_name"], dropna=False)["revenue"]
        .sum()
        .sort_values(ascending=False)
    )
    country_revenue = clean.groupby("country")["revenue"].sum().sort_values(ascending=False)
    country_orders = clean.groupby("country")["order_id"].nunique()
    customer_revenue = clean.dropna(subset=["customer_id"]).groupby("customer_id")["revenue"].sum()
    customer_orders = clean.dropna(subset=["customer_id"]).groupby("customer_id")["order_id"].nunique()
    repeat_customers = int((customer_orders >= 2).sum())

    monthly_top = monthly.idxmax()
    monthly_low = monthly.idxmin()
    category_top = category_revenue.index[0]
    product_top = product_revenue.index[0]
    product_low = product_revenue.index[-1]
    country_top = country_revenue.index[0]
    valid_geographies = country_orders.index[
        ~country_orders.index.str.casefold().isin({"unspecified", "unknown country", ""})
    ]
    country_low_candidates = country_orders.loc[valid_geographies]
    country_low_candidates = country_low_candidates[country_low_candidates >= 10].index
    country_low = (
        country_revenue.loc[country_low_candidates].idxmin()
        if len(country_low_candidates)
        else country_revenue.index[-1]
    )

    customers_by_orders = customer_orders.value_counts().sort_index()
    order_line_revenue = clean["revenue"]
    order_stats = order_totals.describe()
    top_10_pct_count = max(1, int(np.ceil(len(customer_revenue) * 0.10)))
    top_customer_share = float(
        customer_revenue.nlargest(top_10_pct_count).sum() / customer_revenue.sum()
    )
    category_share = float(category_revenue.iloc[0] / total_revenue)
    top_country_share = float(country_revenue.iloc[0] / total_revenue)
    repeat_share = float(repeat_customers / len(customer_orders)) if len(customer_orders) else 0.0

    numeric = clean[["quantity", "unit_price", "revenue"]].copy()
    correlations = numeric.corr(method="pearson")
    stats = {
        "line_revenue": {
            "mean": float(order_line_revenue.mean()),
            "median": float(order_line_revenue.median()),
            "mode": float(order_line_revenue.mode().iloc[0]),
            "minimum": float(order_line_revenue.min()),
            "maximum": float(order_line_revenue.max()),
            "standard_deviation": float(order_line_revenue.std()),
        },
        "order_revenue": {
            "mean": float(order_totals.mean()),
            "median": float(order_totals.median()),
            "mode": float(order_totals.mode().iloc[0]),
            "minimum": float(order_totals.min()),
            "maximum": float(order_totals.max()),
            "standard_deviation": float(order_totals.std()),
        },
        "quantity": {
            "mean": float(clean["quantity"].mean()),
            "median": float(clean["quantity"].median()),
            "mode": float(clean["quantity"].mode().iloc[0]),
            "minimum": int(clean["quantity"].min()),
            "maximum": int(clean["quantity"].max()),
            "standard_deviation": float(clean["quantity"].std()),
        },
    }
    findings = [
        {
            "title": "Overall sales scale",
            "metric": f"{_money(total_revenue)} net positive-line revenue across {len(order_totals):,} orders.",
            "what": f"The cleaned dataset records {total_quantity:,} units and {total_revenue:,.2f} GBP in sales.",
            "why": "This establishes the measured baseline for planning and comparison.",
            "impact": "Use the same date range and return-exclusion rules when comparing future periods.",
        },
        {
            "title": "Average order value",
            "metric": f"{_money(float(order_totals.mean()))} average; median {_money(float(order_totals.median()))}.",
            "what": "The mean and median differ, indicating that order sizes are not evenly distributed.",
            "why": "A few large baskets can pull the average away from the typical order.",
            "impact": "Track both median and average order value when evaluating promotions.",
        },
        {
            "title": "Monthly peak",
            "metric": f"{monthly_top} generated {_money(float(monthly.loc[monthly_top]))} "
            f"({monthly.loc[monthly_top] / total_revenue:.1%} of observed revenue).",
            "what": "This was the strongest observed month by revenue.",
            "why": "Seasonality or campaign effects may influence demand; this dataset alone cannot separate causes.",
            "impact": "Review stock and campaign calendars ahead of comparable peak periods.",
        },
        {
            "title": "Monthly low",
            "metric": f"{monthly_low} generated {_money(float(monthly.loc[monthly_low]))}.",
            "what": "This was the lowest observed month by revenue.",
            "why": "It highlights a period to investigate for seasonality, incomplete coverage, or operational issues.",
            "impact": "Compare like-for-like calendar periods before making staffing or inventory changes.",
        },
        {
            "title": "Leading inferred product group",
            "metric": f"{category_top}: {_money(float(category_revenue.iloc[0]))} "
            f"({category_share:.1%} of revenue).",
            "what": "This category is based on transparent product-description keyword rules, not a source-provided field.",
            "why": "A directional grouping can help organize a broad catalog for initial review.",
            "impact": "Validate and refine these provisional groups with the retailer's product master before operational use.",
        },
        {
            "title": "Top product by revenue",
            "metric": f"{product_top[1]} ({product_top[0]}): {_money(float(product_revenue.iloc[0]))}.",
            "what": "This product generated the highest recorded revenue.",
            "why": "Leading items can merit closer attention to availability and margin.",
            "impact": "Check margin, stock-outs, and supplier lead times; revenue alone is not profit.",
        },
        {
            "title": "Lowest-revenue product",
            "metric": f"{product_low[1]} ({product_low[0]}): {_money(float(product_revenue.iloc[-1]))}.",
            "what": "This product generated the lowest positive revenue among products in the cleaned data.",
            "why": "Low observed revenue may reflect low demand, a recent introduction, or limited availability.",
            "impact": "Review lifecycle and inventory exposure before deciding to discount or discontinue.",
        },
        {
            "title": "Leading country market",
            "metric": f"{country_top}: {_money(float(country_revenue.iloc[0]))} "
            f"({top_country_share:.1%} of revenue).",
            "what": "The top country contributes the largest share of sales in this dataset.",
            "why": "Geographic concentration can affect how sales and fulfillment risks are managed.",
            "impact": "Compare service levels and customer acquisition opportunities across countries.",
        },
        {
            "title": "Lower-revenue established country",
            "metric": f"{country_low}: {_money(float(country_revenue.loc[country_low]))} "
            f"across {int(country_orders.loc[country_low]):,} orders "
            "(minimum 10 orders for this comparison).",
            "what": "This is the lowest-revenue country among countries with at least 10 orders.",
            "why": "The order threshold reduces the chance of treating a one-off transaction as a market benchmark.",
            "impact": "Investigate delivery cost, assortment, and local demand before increasing spend.",
        },
        {
            "title": "Repeat customer activity",
            "metric": f"{repeat_customers:,} of {len(customer_orders):,} known customers "
            f"({repeat_share:.1%}) placed at least two orders.",
            "what": "This measures repeat ordering among customers with an ID in the source data.",
            "why": "Repeat purchasing is a useful indicator of retention, but excludes anonymous sales.",
            "impact": "Use customer-level retention metrics alongside the missing-ID caveat.",
        },
        {
            "title": "Customer revenue concentration",
            "metric": f"The top 10% of known customers by revenue generated {top_customer_share:.1%} "
            "of revenue attached to known customer IDs.",
            "what": "A subset of known customers accounts for a measurable portion of identified revenue.",
            "why": "Concentration can create both loyalty opportunities and exposure to account churn.",
            "impact": "Consider service and retention plans for high-value accounts while broadening the base.",
        },
        {
            "title": "Cleaning impact and data coverage",
            "metric": f"{cleaning['exact_duplicates_removed']:,} exact duplicates and "
            f"{cleaning['invalid_returns_or_sales_lines_removed']:,} non-sale/invalid lines were removed; "
            f"{cleaning['missing_customer_ids_retained']:,} valid sales lines lack customer IDs.",
            "what": "Returns/cancellations and invalid values were excluded from sales KPIs; anonymous valid sales were retained.",
            "why": "This separates sales performance from return flows without discarding valid turnover.",
            "impact": "Improve customer-ID capture to make customer profiles more representative.",
        },
    ]
    return {
        "currency": CURRENCY,
        "source": SOURCE_URL,
        "source_doi": SOURCE_DOI,
        "date_start": clean["order_date"].min().strftime("%Y-%m-%d"),
        "date_end": clean["order_date"].max().strftime("%Y-%m-%d"),
        "raw_rows": cleaning["raw_rows"],
        "clean_rows": len(clean),
        "unique_products": int(clean["product_id"].nunique()),
        "unique_customers": int(clean["customer_id"].nunique()),
        "unique_countries": int(clean["country"].nunique()),
        "total_revenue": total_revenue,
        "total_quantity": total_quantity,
        "total_orders": int(clean["order_id"].nunique()),
        "average_order_value": float(order_totals.mean()),
        "median_order_value": float(order_totals.median()),
        "repeat_customer_count": repeat_customers,
        "repeat_customer_share": repeat_share,
        "top_customer_10pct_revenue_share": top_customer_share,
        "top_country": country_top,
        "top_country_revenue": float(country_revenue.iloc[0]),
        "top_country_share": top_country_share,
        "monthly_revenue": {str(k): float(v) for k, v in monthly.items()},
        "monthly_orders": {str(k): int(v) for k, v in monthly_orders.items()},
        "category_revenue": {str(k): float(v) for k, v in category_revenue.items()},
        "product_revenue_top10": [
            {"product_id": str(k[0]), "product_name": str(k[1]), "revenue": float(v)}
            for k, v in product_revenue.head(10).items()
        ],
        "country_revenue_top10": {
            str(k): float(v) for k, v in country_revenue.head(10).items()
        },
        "country_revenue_low10plus": {
            "country": str(country_low),
            "revenue": float(country_revenue.loc[country_low]),
            "orders": int(country_orders.loc[country_low]),
        },
        "customer_orders_distribution": {
            str(int(k)): int(v) for k, v in customers_by_orders.items()
        },
        "statistics": stats,
        "correlations": {
            str(row): {str(col): float(correlations.loc[row, col]) for col in correlations.columns}
            for row in correlations.index
        },
        "cleaning": cleaning,
        "findings": findings,
        "category_method": "Keyword-based product-description grouping; provisional, not source-provided.",
        "geography_method": "Country-level comparison; the source has no region field.",
        "product_ranking_method": (
            "Product rankings exclude postage, manual, discount, and adjustment charges; "
            "these remain included in total sales."
        ),
        "product_ranking_excluded_lines": int(len(clean) - len(merchandise)),
    }


def _save_charts(clean: pd.DataFrame, summary: dict[str, Any]) -> list[Path]:
    """Generate the eight requested chart files using reproducible formatting."""
    CHART_DIR.mkdir(parents=True, exist_ok=True)
    sns.set_theme(style="whitegrid", context="notebook")
    charts: list[Path] = []

    monthly = pd.Series(summary["monthly_revenue"], dtype=float)
    monthly.index = pd.PeriodIndex(monthly.index, freq="M")
    fig, ax = plt.subplots(figsize=(11, 5))
    ax.plot(monthly.index.to_timestamp(), monthly.values, marker="o", color=PALETTE["blue"], label="Revenue")
    ax.set(title="Monthly Sales Trend", xlabel="Month", ylabel="Revenue (GBP)")
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=max(1, len(monthly) // 12)))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %Y"))
    ax.legend()
    fig.autofmt_xdate()
    charts.append(_finish_chart(fig, "monthly_sales_trend.png"))

    category = pd.Series(summary["category_revenue"]).sort_values()
    fig, ax = plt.subplots(figsize=(10, 5))
    category.plot.barh(ax=ax, color=PALETTE["teal"], label="Revenue")
    ax.set(title="Revenue by Inferred Product Category", xlabel="Revenue (GBP)", ylabel="Product category")
    ax.legend()
    charts.append(_finish_chart(fig, "category_wise_revenue.png"))

    top_products = summary["product_revenue_top10"]
    labels = [f"{item['product_name'][:30]} ({item['product_id']})" for item in reversed(top_products)]
    values = [item["revenue"] for item in reversed(top_products)]
    fig, ax = plt.subplots(figsize=(11, 6))
    ax.barh(labels, values, color=PALETTE["blue"], label="Revenue")
    ax.set(title="Top 10 Products by Revenue", xlabel="Revenue (GBP)", ylabel="Product")
    ax.legend()
    charts.append(_finish_chart(fig, "top_10_products.png"))

    countries = pd.Series(summary["country_revenue_top10"]).sort_values()
    fig, ax = plt.subplots(figsize=(10, 6))
    countries.plot.barh(ax=ax, color=PALETTE["gold"], label="Revenue")
    ax.set(title="Revenue by Country (Top 10)", xlabel="Revenue (GBP)", ylabel="Country")
    ax.legend()
    charts.append(_finish_chart(fig, "country_sales_comparison.png"))

    known_customer_orders = (
        clean.dropna(subset=["customer_id"])
        .groupby("customer_id")["order_id"]
        .nunique()
    )
    fig, ax = plt.subplots(figsize=(9, 5))
    sns.histplot(known_customer_orders.clip(upper=known_customer_orders.quantile(0.99)), bins=30, ax=ax, color=PALETTE["teal"], label="Customers")
    ax.set(title="Customer Purchasing Patterns", xlabel="Distinct orders per known customer (99th percentile capped)", ylabel="Number of customers")
    ax.legend()
    charts.append(_finish_chart(fig, "customer_purchasing_analysis.png"))

    fig, ax = plt.subplots(figsize=(9, 5))
    sns.histplot(clean["revenue"], bins=50, kde=True, ax=ax, color=PALETTE["blue"], label="Sales lines")
    ax.set(title="Revenue per Sales Line Distribution", xlabel="Line revenue (GBP)", ylabel="Number of sales lines")
    ax.legend()
    charts.append(_finish_chart(fig, "revenue_distribution.png"))

    monthly_orders = pd.Series(summary["monthly_orders"], dtype=float)
    monthly_orders.index = pd.PeriodIndex(monthly_orders.index, freq="M")
    fig, ax1 = plt.subplots(figsize=(11, 5))
    ax1.plot(monthly.index.to_timestamp(), monthly.values, marker="o", color=PALETTE["blue"], label="Revenue (GBP)")
    ax1.set(title="Monthly Sales Performance: Revenue and Orders", xlabel="Month", ylabel="Revenue (GBP)")
    ax2 = ax1.twinx()
    ax2.plot(monthly_orders.index.to_timestamp(), monthly_orders.values, marker="s", color=PALETTE["gold"], label="Orders")
    ax2.set_ylabel("Distinct orders")
    handles1, labels1 = ax1.get_legend_handles_labels()
    handles2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(handles1 + handles2, labels1 + labels2, loc="upper left")
    fig.autofmt_xdate()
    charts.append(_finish_chart(fig, "sales_performance_comparison.png"))

    corr = clean[["quantity", "unit_price", "revenue"]].corr(method="pearson")
    fig, ax = plt.subplots(figsize=(7, 5))
    sns.heatmap(corr, annot=True, fmt=".2f", cmap="vlag", center=0, vmin=-1, vmax=1, ax=ax)
    ax.set(title="Correlation Heatmap: Transaction-Line Metrics")
    charts.append(_finish_chart(fig, "correlation_heatmap.png"))
    return charts


def _finish_chart(fig: plt.Figure, filename: str) -> Path:
    """Save a chart consistently and close its figure."""
    target = CHART_DIR / filename
    fig.tight_layout()
    fig.savefig(target, dpi=180, bbox_inches="tight")
    plt.close(fig)
    return target


def _shade_cell(cell: Any, fill: str) -> None:
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)
    properties.append(shading)


def _add_table(document: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Light Shading Accent 1"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for index, header in enumerate(headers):
        cell = table.rows[0].cells[index]
        cell.text = header
        _shade_cell(cell, "17324D")
        for run in cell.paragraphs[0].runs:
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
    for row in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row):
            cells[index].text = value
            cells[index].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    document.add_paragraph()


def _add_page_number(paragraph: Any) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run("Page ")
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    paragraph._p.append(field)


def _build_report(summary: dict[str, Any], chart_paths: list[Path]) -> None:
    """Create the formatted Word business report with calculated findings."""
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    section.footer_distance = Inches(0.35)
    section.header_distance = Inches(0.35)
    styles = document.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(10)
    styles["Normal"].font.color.rgb = RGBColor(45, 59, 71)
    for name, size in (("Title", 30), ("Heading 1", 19), ("Heading 2", 13)):
        styles[name].font.name = "Aptos Display"
        styles[name].font.size = Pt(size)
        styles[name].font.color.rgb = RGBColor(23, 50, 77)
    _add_page_number(section.footer.paragraphs[0])

    # Title page
    p = document.add_paragraph()
    p.paragraph_format.space_before = Pt(100)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("RETAIL SALES\nANALYTICS REPORT")
    run.bold = True
    run.font.size = Pt(31)
    run.font.color.rgb = RGBColor(23, 50, 77)
    p = document.add_paragraph("Business Performance, Insights and Recommendations")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].font.size = Pt(15)
    p.runs[0].font.color.rgb = RGBColor(40, 120, 181)
    document.add_paragraph("\n")
    p = document.add_paragraph(f"Prepared by {AUTHOR}")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].font.size = Pt(14)
    p = document.add_paragraph(
        f"Analysis period: {summary['date_start']} to {summary['date_end']}\n"
        "Source: UCI Online Retail dataset | Currency: GBP"
    )
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(20)
    document.add_page_break()

    document.add_heading("Executive Summary", level=1)
    document.add_paragraph(
        f"This report reviews {summary['total_orders']:,} completed orders from "
        f"{summary['date_start']} through {summary['date_end']}. After removing exact "
        f"duplicates, returns/cancellations, and invalid sales lines, the analysis covers "
        f"{summary['clean_rows']:,} positive sales lines, {summary['total_quantity']:,} units, "
        f"and {_money(summary['total_revenue'])} in revenue. The average order was "
        f"{_money(summary['average_order_value'])}; the median was "
        f"{_money(summary['median_order_value'])}. {summary['top_country']} is the largest "
        f"country market by sales, and {summary['top_country_share']:.1%} of revenue with "
        "a customer ID comes from the top 10% of identified customers. These are historical "
        "descriptive results, not forecasts or profit measures. Product groupings are inferred "
        "from descriptions and geography is compared by country because the source has no "
        "category or region fields."
    )
    document.add_heading("Introduction", level=1)
    document.add_paragraph(
        "Retail managers need a clear view of sales volume, product performance, customer "
        "activity, and geographic concentration to support assortment and inventory decisions. "
        "This project turns a public transaction-level dataset into reproducible business "
        "metrics and visual summaries. Revenue means quantity multiplied by listed unit price; "
        "it is not profit because cost, tax, shipping, and margin data are unavailable."
    )

    document.add_heading("Business Objectives", level=1)
    for item in [
        "Establish sales, order, quantity, and customer baselines.",
        "Describe month-to-month, product, inferred-category, and country performance.",
        "Measure transaction and order-value distributions and inspect selected correlations.",
        "Translate measured patterns into practical, qualified business actions.",
    ]:
        document.add_paragraph(item, style="List Bullet")

    document.add_heading("Dataset Description", level=1)
    document.add_paragraph(
        f"The source is the UCI Online Retail dataset ({summary['raw_rows']:,} source rows), "
        f"covering transactions dated {summary['date_start']} to {summary['date_end']}. "
        "It contains invoice identifiers, stock codes, product descriptions, quantities, "
        "invoice dates, unit prices, customer identifiers, and countries. Customer IDs are "
        "missing for some transactions. There is no source-provided product category or "
        "geographic region; the category chart uses a simple description-keyword taxonomy "
        "and geographic results are country-level."
    )
    document.add_paragraph(
        f"Source file dimensions: {summary['cleaning']['source_dimensions'][0]:,} rows × "
        f"{summary['cleaning']['source_dimensions'][1]} columns. Source columns and detected types:"
    )
    _add_table(
        document,
        ["Source column", "Detected data type"],
        [
            [column["name"], column["data_type"]]
            for column in summary["cleaning"]["source_columns"]
        ],
    )
    _add_table(
        document,
        ["Field", "Meaning"],
        [
            ["order_id", "Invoice/order identifier; source IDs beginning with C indicate cancellations."],
            ["product_id / product_name", "Stock code and item description."],
            ["quantity / unit_price", "Units on the line and listed price per unit (GBP)."],
            ["order_date", "Timestamp of the transaction."],
            ["customer_id", "Customer identifier; missing for some source lines."],
            ["country", "Country recorded for the transaction; used as the available geography."],
            ["revenue", "Derived as positive quantity multiplied by positive unit price."],
            ["product_category", "Provisional keyword-derived grouping; not supplied by UCI."],
        ],
    )
    document.add_heading("Tools and Technologies", level=1)
    document.add_paragraph(
        "Python, Pandas, NumPy, Matplotlib, Seaborn, Jupyter Notebook, and python-docx. "
        "Analysis runs from src/analysis.py and is also demonstrated in the notebook."
    )

    document.add_heading("Data Cleaning and Preprocessing", level=1)
    clean = summary["cleaning"]
    document.add_paragraph(
        f"From {clean['raw_rows']:,} source rows, {clean['exact_duplicates_removed']:,} "
        f"exact duplicates and {clean['invalid_returns_or_sales_lines_removed']:,} "
        "non-sale or invalid lines were excluded. Exclusions cover cancellation invoices, "
        "non-positive or missing quantity/price, invalid dates, and missing product IDs. "
        "Text fields were trimmed; date and numeric fields were parsed; revenue and month "
        "were derived. Valid sales with missing customer IDs were retained in sales totals "
        f"but omitted from customer-level calculations. {clean['missing_product_names_filled']:,} "
        "missing product descriptions were labeled as unknown; blank countries were "
        "labeled rather than silently discarded."
    )
    missing_rows = [[key, f"{value:,}"] for key, value in clean["missing_values_before_cleaning"].items()]
    _add_table(document, ["Source field", "Missing before cleaning"], missing_rows)

    document.add_heading("Exploratory Data Analysis and Business KPIs", level=1)
    _add_table(
        document,
        ["KPI", "Calculated result"],
        [
            ["Net positive-line revenue", _money(summary["total_revenue"])],
            ["Distinct orders", f"{summary['total_orders']:,}"],
            ["Quantity sold", f"{summary['total_quantity']:,} units"],
            ["Average order value", _money(summary["average_order_value"])],
            ["Median order value", _money(summary["median_order_value"])],
            ["Unique products", f"{summary['unique_products']:,}"],
            ["Known customers", f"{summary['unique_customers']:,}"],
            ["Countries represented", f"{summary['unique_countries']:,}"],
            ["Repeat known customers", f"{summary['repeat_customer_count']:,} ({summary['repeat_customer_share']:.1%})"],
        ],
    )
    document.add_paragraph(
        "Monthly revenue and order counts, product revenues, category-group totals, and "
        "country comparisons are calculated from the cleaned line-level data. A sales line "
        "is not an order: order value is calculated by summing line revenues within each "
        "invoice. Product rankings exclude postage, manual, discount, and adjustment charges "
        "while those amounts remain in total revenue."
    )

    document.add_heading("Statistical Analysis", level=1)
    stats_rows = []
    for measure, values in summary["statistics"].items():
        formatter = _money if "revenue" in measure else lambda x: f"{x:,.2f}"
        stats_rows.append(
            [
                measure.replace("_", " ").title(),
                formatter(values["mean"]),
                formatter(values["median"]),
                formatter(values["mode"]),
                formatter(values["minimum"]),
                formatter(values["maximum"]),
                formatter(values["standard_deviation"]),
            ]
        )
    _add_table(
        document,
        ["Measure", "Mean", "Median", "Mode", "Minimum", "Maximum", "Std. dev."],
        stats_rows,
    )
    document.add_paragraph(
        "Statistics are descriptive. The Pearson correlation heatmap uses transaction-line "
        "quantity, unit price, and revenue. Revenue is defined as quantity × unit price, so "
        "some correlations are mechanically related and should not be interpreted as causal."
    )

    document.add_heading("Visualizations", level=1)
    captions = {
        "monthly_sales_trend.png": ("Monthly sales trend", "Shows the timing and relative scale of monthly revenue."),
        "category_wise_revenue.png": ("Revenue by inferred product category", "Groups descriptions using the provisional keyword taxonomy; validate with a product master."),
        "top_10_products.png": ("Top 10 products by revenue", "Compares the ten highest-revenue stock codes in the cleaned data."),
        "country_sales_comparison.png": ("Country sales comparison", "Displays the ten highest-revenue countries; country is the source's available geography."),
        "customer_purchasing_analysis.png": ("Customer purchasing patterns", "Shows order frequency among customers with a recorded ID; the upper tail is capped at its 99th percentile for readability."),
        "revenue_distribution.png": ("Revenue distribution", "Displays positive sales-line revenue, which is typically right-skewed."),
        "sales_performance_comparison.png": ("Sales performance comparison", "Compares monthly revenue and distinct order counts on separate axes."),
        "correlation_heatmap.png": ("Correlation heatmap", "Shows Pearson correlations among line-level quantity, unit price, and revenue."),
    }
    for chart_path in chart_paths:
        title, interpretation = captions[chart_path.name]
        document.add_heading(title, level=2)
        document.add_picture(str(chart_path), width=Inches(6.2))
        p = document.add_paragraph(f"Figure: {interpretation}")
        p.paragraph_format.space_after = Pt(8)

    document.add_heading("Key Findings", level=1)
    for number, finding in enumerate(summary["findings"], start=1):
        document.add_heading(f"{number}. {finding['title']}", level=2)
        document.add_paragraph(f"Metric: {finding['metric']}")
        document.add_paragraph(f"What happened: {finding['what']}")
        document.add_paragraph(f"Why it matters: {finding['why']}")
        document.add_paragraph(f"Possible business impact: {finding['impact']}")

    document.add_heading("Business Insights", level=1)
    document.add_paragraph(
        f"Monthly peaks and troughs provide planning signals, but the history is short and "
        f"the highest month ({max(summary['monthly_revenue'], key=summary['monthly_revenue'].get)}) "
        "does not establish a recurring seasonal effect. Product and category revenue are "
        "useful for prioritizing further investigation, but margin and stock availability are "
        "not measured. Customer activity is limited to transactions with known IDs, and "
        "country revenue should be interpreted alongside country-level order volumes and "
        "fulfillment costs. The inferred category taxonomy is directional and should not "
        "replace a maintained product catalog."
    )
    document.add_heading("Actionable Recommendations", level=1)
    recommendations = [
        f"Protect availability of leading merchandise such as {summary['product_revenue_top10'][0]['product_name']}: review stock-outs, lead times, and gross margin before increasing replenishment.",
        f"Use the leading inferred group ({max(summary['category_revenue'], key=summary['category_revenue'].get)}) as a review priority, then validate the keyword groups against the retailer's official product taxonomy.",
        "Plan inventory using monthly demand profiles and compare like-for-like months; this dataset's observed peak alone is not a forecast.",
        f"Investigate the lower-revenue established market ({summary['country_revenue_low10plus']['country']}) by checking localized assortment, shipping costs, and customer service before changing regional investment.",
        f"Build retention activity for identified repeat customers ({summary['repeat_customer_share']:.1%} of known customers) and measure repeat rate and lifetime value in a future period.",
        f"Review concentration among the top 10% of identified customers ({summary['top_customer_10pct_revenue_share']:.1%} of identified-customer revenue) while developing a broader active-customer base.",
        "Improve customer-ID capture at checkout so future retention analysis covers a larger share of sales.",
        "Evaluate promotions using incremental gross profit and a holdout or pre/post comparison; revenue correlations do not prove campaign impact.",
        "Pair these sales measures with unit cost, returns, inventory, and delivery data before making margin, markdown, or assortment decisions.",
    ]
    for recommendation in recommendations:
        document.add_paragraph(recommendation, style="List Number")

    document.add_heading("Limitations", level=1)
    for limitation in [
        "This is a historical UK online-retail transaction dataset from 2010–2011; it is not a current or representative view of every retailer.",
        "The source contains no cost, gross margin, inventory, marketing, tax, shipping, or returns-reason fields; revenue is not profit.",
        "Category labels are keyword-derived and can misclassify ambiguous descriptions; regional data is only available as country.",
        "Customer analysis excludes missing customer IDs and may therefore not represent all buyers.",
        "Cancelled invoices and non-positive quantity/price lines are excluded from positive-sales KPIs; returns are not analyzed as a separate outcome.",
        "Country low-performance comparison uses a minimum of 10 distinct orders; it is still descriptive and not adjusted for market size.",
        "No causal inference or forecasting is performed.",
    ]:
        document.add_paragraph(limitation, style="List Bullet")

    document.add_heading("Conclusion", level=1)
    document.add_paragraph(
        f"The cleaned transactions provide a reproducible baseline of "
        f"{_money(summary['total_revenue'])} in positive-line revenue and "
        f"{summary['total_orders']:,} orders over the observed period. The analysis surfaces "
        "product, monthly, customer, and country patterns that can guide focused follow-up. "
        "The strongest next step is to combine this descriptive view with trusted product "
        "categories, cost and inventory data, and more recent transactions before committing "
        "to operational changes."
    )
    document.add_heading("References", level=1)
    document.add_paragraph(f"Chen, D. (2015). Online Retail [Dataset]. UCI Machine Learning Repository. {SOURCE_URL}")
    document.add_paragraph(f"Dataset DOI: {SOURCE_DOI}")
    document.add_paragraph("Analysis and visualizations prepared by Sampeta Ganesh.")

    REPORT_PATH.parent.mkdir(parents=True, exist_ok=True)
    document.save(REPORT_PATH)


def run_analysis() -> dict[str, Any]:
    """Run the full pipeline, persist results, and return a JSON-safe summary."""
    clean, cleaning = load_and_clean_data()
    summary = _build_analysis(clean, cleaning)
    chart_paths = _save_charts(clean, summary)
    _build_report(summary, chart_paths)
    SUMMARY_PATH.parent.mkdir(parents=True, exist_ok=True)
    SUMMARY_PATH.write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    print(json.dumps({
        "report": str(REPORT_PATH),
        "cleaned_data": str(CLEAN_PATH),
        "charts_generated": len(chart_paths),
        "summary": {
            key: summary[key]
            for key in ("date_start", "date_end", "raw_rows", "clean_rows", "total_revenue",
                        "total_orders", "total_quantity", "average_order_value",
                        "unique_products", "unique_customers", "unique_countries")
        },
    }, indent=2, ensure_ascii=False))
    return summary


if __name__ == "__main__":
    run_analysis()
