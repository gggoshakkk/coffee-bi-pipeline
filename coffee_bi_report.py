"""
Coffee Business Intelligence Report - Automated Reporting Pipeline
==================================================================
Processes raw transaction data and outputs a client-ready Excel Dashboard
with Executive Summary, Store Performance, Product Analytics, and charts.
"""

import pandas as pd
import xlsxwriter
from pathlib import Path
from typing import Tuple, Dict, Any


# =============================================================================
# CONFIGURATION
# =============================================================================
INPUT_FILE = "coffee_sales.xlsx"  # Primary path; falls back to "Coffee Shop Sales.xlsx"
OUTPUT_FILE = "Coffee_Business_Intelligence_Report.xlsx"
HEADER_FONT = "Calibri"
HEADER_FONT_SIZE = 11
BODY_FONT = "Calibri"
BODY_FONT_SIZE = 10
HEADER_BG_COLOR = "#1F4E79"  # Dark blue
HEADER_TEXT_COLOR = "#FFFFFF"


# =============================================================================
# 1. DATA LOADING & PRE-PROCESSING
# =============================================================================
def load_data(input_path: str | Path = INPUT_FILE) -> pd.DataFrame:
    """
    Load raw transaction data and apply pre-processing.
    - Converts transaction_date and transaction_time to datetime
    - Creates Revenue column (transaction_qty × unit_price)
    - Extracts hour of day and day of week for time-based analysis
    """
    path = Path(input_path)
    # Support alternate file names if primary not found
    if not path.exists():
        alt = Path("Coffee Shop Sales.xlsx")
        if alt.exists():
            path = alt

    df = pd.read_excel(path)

    # Ensure datetime types for temporal analysis
    df["transaction_date"] = pd.to_datetime(df["transaction_date"])
    # Combine date + time for full datetime (handles time-only or datetime columns)
    time_str = df["transaction_time"].apply(
        lambda x: x.strftime("%H:%M:%S") if hasattr(x, "strftime") else str(x).split()[-1][:8]
    )
    df["transaction_datetime"] = pd.to_datetime(
        df["transaction_date"].astype(str) + " " + time_str,
        errors="coerce",
    ).fillna(df["transaction_date"])

    # Financial: Revenue = quantity × unit price
    df["revenue"] = df["transaction_qty"] * df["unit_price"]

    # Time-based features for operational insights
    df["hour"] = df["transaction_datetime"].dt.hour
    df["day_of_week"] = df["transaction_datetime"].dt.day_name()

    return df


# =============================================================================
# 2. FINANCIAL ANALYSIS & METRICS
# =============================================================================
def analyze_data(df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Compute three analytical DataFrames plus hourly revenue for charts.
    Returns: (exec_summary, store_perf, product_analytics, revenue_by_hour)
    """
    total_revenue = df["revenue"].sum()
    total_transactions = len(df)
    # ATV = Total Revenue / Number of Transactions (industry standard)
    atv = total_revenue / total_transactions if total_transactions > 0 else 0

    # Peak Sales Hour: hour with highest revenue
    hourly = df.groupby("hour")["revenue"].sum()
    peak_hour = int(hourly.idxmax()) if len(hourly) > 0 else 0
    peak_hour_label = f"{peak_hour}:00" if peak_hour < 24 else "N/A"

    # Best Performing Location: store with highest revenue
    store_rev = df.groupby("store_location")["revenue"].sum()
    best_store = store_rev.idxmax() if len(store_rev) > 0 else "N/A"

    # --- Executive Summary (single-row metrics table) ---
    exec_summary = pd.DataFrame(
        {
            "Metric": [
                "Total Revenue",
                "Total Transactions",
                "Average Transaction Value (ATV)",
                "Peak Sales Hour",
                "Best Performing Location",
            ],
            "Value": [total_revenue, total_transactions, atv, peak_hour_label, best_store],
        }
    )

    # --- Store Performance ---
    store_group = df.groupby("store_location").agg(
        revenue=("revenue", "sum"),
        transaction_count=("transaction_id", "nunique"),
    ).reset_index()
    store_group["pct_total_sales"] = (store_group["revenue"] / total_revenue * 100).round(2)

    # --- Product Analytics (by category and type) ---
    product_group = df.groupby(["product_category", "product_type"]).agg(
        revenue=("revenue", "sum"),
        units_sold=("transaction_qty", "sum"),
    ).reset_index()

    # Identify Bottom 5 underperforming products by revenue
    product_sorted = product_group.sort_values("revenue", ascending=True).reset_index(drop=True)
    bottom_5_mask = product_sorted.index < 5
    product_group = product_sorted.copy()
    product_group["is_bottom_5"] = bottom_5_mask

    # Revenue by hour (for chart)
    revenue_by_hour = df.groupby("hour")["revenue"].sum().reset_index()
    revenue_by_hour.columns = ["hour", "revenue"]

    return exec_summary, store_group, product_group, revenue_by_hour


# =============================================================================
# 3. EXCEL EXPORT (XlsxWriter)
# =============================================================================
def _get_formats(workbook: xlsxwriter.Workbook) -> Dict[str, Any]:
    """Define reusable cell formats."""
    header_fmt = workbook.add_format(
        {
            "bold": True,
            "font_name": HEADER_FONT,
            "font_size": HEADER_FONT_SIZE,
            "bg_color": HEADER_BG_COLOR,
            "font_color": HEADER_TEXT_COLOR,
            "align": "left",
            "valign": "vcenter",
            "border": 1,
        }
    )
    body_fmt = workbook.add_format(
        {"font_name": BODY_FONT, "font_size": BODY_FONT_SIZE}
    )
    currency_fmt = workbook.add_format(
        {
            "font_name": BODY_FONT,
            "font_size": BODY_FONT_SIZE,
            "num_format": '$#,##0.00',
        }
    )
    pct_fmt = workbook.add_format(
        {"font_name": BODY_FONT, "font_size": BODY_FONT_SIZE, "num_format": "0.00%"}
    )
    return {
        "header": header_fmt,
        "body": body_fmt,
        "currency": currency_fmt,
        "pct": pct_fmt,
    }


def _write_dataframe(
    sheet,
    df: pd.DataFrame,
    start_row: int,
    formats: Dict[str, Any],
    currency_cols: list,
    pct_cols: list,
) -> int:
    """Write DataFrame to sheet with formatted headers and freeze panes."""
    for col_idx, col in enumerate(df.columns):
        sheet.write(start_row, col_idx, col, formats["header"])
    for r_idx, row in df.iterrows():
        for c_idx, col in enumerate(df.columns):
            val = row[col]
            if col in currency_cols and isinstance(val, (int, float)):
                sheet.write(start_row + 1 + r_idx, c_idx, val, formats["currency"])
            elif col in pct_cols and isinstance(val, (int, float)):
                sheet.write(start_row + 1 + r_idx, c_idx, val / 100, formats["pct"])
            else:
                sheet.write(start_row + 1 + r_idx, c_idx, val, formats["body"])
    # Freeze top rows
    sheet.freeze_panes(start_row + 1, 0)
    return start_row + 1 + len(df)


def export_to_excel(
    exec_summary: pd.DataFrame,
    store_perf: pd.DataFrame,
    product_analytics: pd.DataFrame,
    revenue_by_hour: pd.DataFrame,
    output_path: str | Path = OUTPUT_FILE,
) -> None:
    """
    Export all analysis to a formatted Excel workbook with charts.
    Uses professional formatting: dark blue headers, currency formats,
    conditional formatting for bottom 5 products, line & bar charts.
    """
    workbook = xlsxwriter.Workbook(str(output_path), {"nan_inf_to_errors": True})
    formats = _get_formats(workbook)

    # --- Executive Summary ---
    ws_exec = workbook.add_worksheet("Executive Summary")
    ws_exec.set_column("A:A", 35)
    ws_exec.set_column("B:B", 25)

    for col_idx, col in enumerate(exec_summary.columns):
        ws_exec.write(0, col_idx, col, formats["header"])
    for r_idx, row in exec_summary.iterrows():
        for c_idx, col in enumerate(exec_summary.columns):
            val = row[col]
            if col == "Value" and isinstance(val, (int, float)) and r_idx in (0, 2):
                ws_exec.write(r_idx + 1, c_idx, val, formats["currency"])
            else:
                ws_exec.write(r_idx + 1, c_idx, val, formats["body"])
    ws_exec.freeze_panes(1, 0)

    # Write revenue_by_hour data for chart (below summary)
    data_row = 10
    for i, row in enumerate(revenue_by_hour.itertuples(index=False)):
        ws_exec.write(data_row + i, 0, row.hour)
        ws_exec.write(data_row + i, 1, row.revenue)

    # 1) Revenue by Hour - Line Chart
    chart_rev_hour = workbook.add_chart({"type": "line"})
    chart_rev_hour.add_series({
        "name": "Revenue",
        "categories": ["Executive Summary", data_row, 0, data_row + len(revenue_by_hour) - 1, 0],
        "values": ["Executive Summary", data_row, 1, data_row + len(revenue_by_hour) - 1, 1],
    })
    chart_rev_hour.set_title({"name": "Revenue by Hour"})
    chart_rev_hour.set_x_axis({"name": "Hour of Day"})
    chart_rev_hour.set_y_axis({"name": "Revenue ($)"})
    ws_exec.insert_chart("D2", chart_rev_hour)

    # --- Store Performance ---
    ws_store = workbook.add_worksheet("Store Performance")
    ws_store.set_column("A:A", 25)
    ws_store.set_column("B:E", 18)
    _write_dataframe(
        ws_store,
        store_perf,
        0,
        formats,
        currency_cols=["revenue"],
        pct_cols=["pct_total_sales"],
    )

    # 2) Revenue by Store - Bar Chart (on Store Performance or Executive)
    chart_store = workbook.add_chart({"type": "column"})
    n_stores = len(store_perf)
    chart_store.add_series({
        "name": "Revenue",
        "categories": ["Store Performance", 1, 0, n_stores, 0],
        "values": ["Store Performance", 1, 1, n_stores, 1],
    })
    chart_store.set_title({"name": "Revenue by Store Location"})
    chart_store.set_x_axis({"name": "Store Location"})
    chart_store.set_y_axis({"name": "Revenue ($)"})
    ws_store.insert_chart("F2", chart_store)

    # --- Product Analytics ---
    ws_prod = workbook.add_worksheet("Product Analytics")
    ws_prod.set_column("A:B", 22)
    ws_prod.set_column("C:D", 18)
    for col_idx, col in enumerate(product_analytics.columns):
        if col == "is_bottom_5":
            continue
        ws_prod.write(0, col_idx, col, formats["header"])
    prod_df = product_analytics.drop(columns=["is_bottom_5"], errors="ignore")
    for r_idx, row in prod_df.iterrows():
        is_bottom = product_analytics.iloc[r_idx].get("is_bottom_5", False)
        row_fmt = workbook.add_format({
            "font_name": BODY_FONT,
            "font_size": BODY_FONT_SIZE,
            "bg_color": "#FFCCCB" if is_bottom else None,
        }) if is_bottom else formats["body"]
        for c_idx, col in enumerate(prod_df.columns):
            val = row[col]
            if col == "revenue" and isinstance(val, (int, float)):
                fmt_opts = {
                    "font_name": BODY_FONT,
                    "font_size": BODY_FONT_SIZE,
                    "num_format": '$#,##0.00',
                }
                if is_bottom:
                    fmt_opts["bg_color"] = "#FFCCCB"
                fmt = workbook.add_format(fmt_opts)
                ws_prod.write(r_idx + 1, c_idx, val, fmt)
            else:
                ws_prod.write(r_idx + 1, c_idx, val, row_fmt)
    ws_prod.freeze_panes(1, 0)

    workbook.close()


# =============================================================================
# MAIN PIPELINE
# =============================================================================
def main() -> None:
    """Run the full ETL and reporting pipeline."""
    print("Loading data...")
    df = load_data()

    print("Running financial analysis...")
    exec_summary, store_perf, product_analytics, revenue_by_hour = analyze_data(df)

    print("Exporting to Excel...")
    export_to_excel(
        exec_summary,
        store_perf,
        product_analytics,
        revenue_by_hour,
    )

    print(f"Report saved: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
