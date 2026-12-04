# Excel Sales Analytics Dashboard with VBA Automation

An interactive sales analytics dashboard built in Excel (.xlsm) that turns 1,200 raw orders into clear business insights. It covers data cleaning, calculated columns, KPI analysis, pivot tables and slicer-driven charts, plus a one-click VBA macro that refreshes the dashboard and exports it to a dated PDF report.

![Sales Dashboard](https://github.com/neetesh-rajpoot-18/excel-sales-analytics-dashboard/blob/main/Excel_Sales_Analytics_Dashboard.png)

## Headline Numbers

| Metric | Value |
|---|---|
| Total Revenue | ₹ 1,42,16,069 (₹14.22M) |
| Total Profit | ₹ 38,93,394 (₹3.89M) |
| Total Orders | 1,200 |
| Profit Margin | 27.39% |
| Period | Jan 2025 – Nov 2026 |

## Features

- **KPI cards:** Total Revenue, Total Profit, Total Orders, Profit Margin %
- **Five charts:**
  - Revenue and Profit by Region (clustered column)
  - Revenue by Category (doughnut)
  - Revenue Trend by Month (line)
  - Revenue by Product, Top 10 (bar)
  - Salesperson Performance by Revenue (column)
- **Slicers:** Region, Category and Year, connected to the pivot tables
- **VBA automation:** a "Refresh and export" button refreshes pivots, recalculates and saves the dashboard as a dated PDF
- **Data cleaning:** a messy dataset alongside its cleaned version

## Workbook Structure

| Sheet | Purpose |
|---|---|
| `Sales` | Transaction table `tbsales` with 1,200 orders and calculated columns |
| `Products` | Product master: ProductID, Category, Cost Price, Unit Price (24 products) |
| `Analysis` | Formula-driven KPIs and summaries |
| `Pivot Table` | Pivot tables powering the charts and KPI cards |
| `Dashboard` | KPI cards, charts, slicers and export button |
| `Messy_Data` | Raw data with typical quality issues |
| `Cleaned_Data` | The same data after cleaning |

### Data Model (`tbsales`)

| Column | Description |
|---|---|
| OrderID, OrderDate | Order identifier and date |
| Region, Salesperson | 4 regions, 8 salespeople |
| ProductID, Product, Category | Linked to the `Products` sheet |
| Qty, UnitPrice, Discount | Quantity, list price, discount % |
| Revenue | Qty × UnitPrice × (1 − Discount) |
| CostPrice | Looked up from `Products` with INDEX/MATCH |
| Profit | Revenue − (Qty × CostPrice) |
| Month, Quarter, Year | Derived from OrderDate |
| Profit Margin % | Profit ÷ Revenue |

## Data Cleaning

The `Messy_Data` sheet is cleaned into `Cleaned_Data` by fixing:

- Inconsistent casing (`PRIYA SINGH`, `delhi`, `WEST`) converted to proper case
- Extra leading, trailing and double spaces
- Currency text (`Rs. 3283`) converted to numbers
- Mixed text date formats (`21/10/2026`, `7-Feb-2026`) converted to real dates

## Skills Demonstrated

- Excel Tables and structured references
- Formulas: SUMIFS, COUNTIFS, AVERAGEIFS, INDEX/MATCH, SUMPRODUCT, GETPIVOTDATA, TEXT
- PivotTables, PivotCharts and Slicers
- Dashboard design with KPI cards and a consistent theme
- VBA for refresh and PDF export automation
- Data cleaning

## How to Use

1. Download `Sales_Dashboard_project.xlsm`.
2. Open it in Microsoft Excel 2010 or later (desktop version; slicers and macros do not work in Excel Online).
3. Click **Enable Content** when prompted to allow macros.
4. Open the **Dashboard** sheet and filter with the Region, Category and Year slicers.
5. Click **Refresh and export** to refresh the data and save a PDF named `Dashboard_Report_yyyymmdd` in the workbook's folder.

Macros can run code, so only enable them if you trust the source.

## Key Insights

- Electronics generates the largest share of revenue (about 44%), followed by Accessories (28%) and Furniture (23%). Stationery contributes about 5%.
- North is the top region (about ₹39.6L revenue) and East is the lowest (about ₹32.4L).
- Laptop is the top product by revenue (about ₹24.6L), followed by Bluetooth Speaker and Sunglasses.
- Pooja Patil leads the sales team (about ₹21.5L), followed by Amit Sharma (about ₹20.4L).
- Monthly revenue is volatile, with peaks in Jun 2025 and Sep 2025 (about ₹10L each) and dips in May 2025, Jul 2025 and Jun 2026.

## Repository Structure

```
├── Sales_Dashboard_project.xlsm
├── images/
│   └── dashboard.png
└── README.md
```
