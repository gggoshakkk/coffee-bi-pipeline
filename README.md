## Coffee Shop Business Intelligence (BI) Pipeline

![Executive Dashboard](dashboard_preview.png)

This project automates the transformation of 149,000+ raw retail coffee shop transactions into a structured, executive-ready Excel Business Intelligence report. It performs end-to-end data preparation, financial aggregation, and visual reporting for a three-store NYC coffee chain. The output is a single, polished Excel workbook that a business owner or manager can use immediately for decision-making.

### Business Impact – Why This Matters

- **Operational Efficiency**  
  The pipeline automatically identifies peak sales hours (e.g. **10:00 AM**) by aggregating revenue by hour of day. This allows managers to align staffing levels with actual customer demand, reducing overtime and under-staffing risk.

- **Financial Health (Average Transaction Value)**  
  The script computes **Average Transaction Value (ATV)** as Total Revenue ÷ Total Transactions, a core retail KPI. This helps track upsell performance (e.g. add-ons, bakery items) and monitor whether pricing and promotion strategies are working.

- **Inventory Logic (Bottom 5 Products)**  
  The **Product Analytics** tab uses conditional formatting to flag the **“Bottom 5”** underperforming products by revenue. These items are highlighted in light red, guiding stock review decisions (e.g. discontinue, reprice, repackage, or actively promote).

---

### Tech Stack

- **Python** – Core ETL and orchestration
- **Pandas** – Data cleaning, feature engineering, and aggregation
- **XlsxWriter** – Professional Excel output, formatting, and charting

---

### Project Structure

- **`coffee_bi_report.py`**  
  Main pipeline script.  
  - Loads raw transaction data from Excel  
  - Creates financial features (Revenue, ATV) and time-based features (Hour, Day of Week)  
  - Builds three key analytical views:
    - **Executive Summary** (Total Revenue, Total Transactions, ATV, Peak Hour, Best Location)
    - **Store Performance** (Revenue, Transaction Count, % of Total Sales per store)
    - **Product Analytics** (Revenue & Units Sold by `product_category` and `product_type`, with “Bottom 5” flagged)
  - Exports a fully formatted Excel dashboard using XlsxWriter, including charts.

- **`requirements.txt`**  
  Minimal Python dependencies required to run the pipeline.

- **`Coffee Shop Sales.xlsx` / `coffee_sales.xlsx`**  
  Raw transaction dataset (149k+ rows).  
  - The script looks for `coffee_sales.xlsx` first and, if not found, falls back to `Coffee Shop Sales.xlsx`.  
  - Contains fields like `transaction_date`, `transaction_time`, `transaction_qty`, `unit_price`, `store_location`, `product_category`, and `product_type`.

- **`Coffee_Business_Intelligence_Report.xlsx`** *(generated)*  
  Output Excel dashboard with:
  - **Executive Summary** tab (high-level KPIs and a line chart for Revenue by Hour)
  - **Store Performance** tab (store-level metrics and a bar chart for Revenue by Store Location)
  - **Product Analytics** tab (category/type performance with conditional formatting for Bottom 5 products)

- **`dashboard_preview.png`** *(optional, for README)*  
  Static preview image of the Executive Dashboard for GitHub visitors.

---

### How to Run

1. **Clone the repository**
   git clone https://github.com/your-username/coffee-bi-pipeline.git
   cd coffee-bi-pipeline
   