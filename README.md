# Smart Sales Intelligence Dashboard

A sales intelligence dashboard built in Microsoft Excel from raw order data — pivot tables, SUMIFS/COUNTIFS formulas, executive KPIs and trend charts that update when new data is added.

> Practice / portfolio project. `sample_sales_data.csv` is sample data generated for learning (240 orders, Jan–Jun 2025).

## Problem
A small retail business records every order in a spreadsheet but cannot quickly answer: *Which city sells most? Which category earns the most revenue? Are sales growing month by month?* This project turns the raw order list into a one-page dashboard that answers those questions.

## Tools
- Microsoft Excel (Office 365)
- PivotTables, PivotCharts, SUMIFS / COUNTIFS / AVERAGEIFS, data validation, conditional formatting

## Data
`sample_sales_data.csv` — 240 sample orders with columns:
`order_id, order_date, city, category, product, quantity, unit_price, total_amount, payment_method`

Cities: Lahore, Karachi, Islamabad, Faisalabad, Multan · Categories: Electronics, Clothing, Groceries, Home & Kitchen, Beauty

## How to build the dashboard
1. **Import the data** — Data → From Text/CSV → select `sample_sales_data.csv` → Load. Format it as a Table (`Ctrl+T`, name it `SalesData`) so formulas and pivots expand automatically with new rows.
2. **KPI cards (top of dashboard)** — use formulas on the table:
   - Total revenue: `=SUM(SalesData[total_amount])`
   - Total orders: `=COUNTA(SalesData[order_id])`
   - Average order value: `=AVERAGE(SalesData[total_amount])`
   - Total quantity sold: `=SUM(SalesData[quantity])`
3. **Revenue by city** — Insert → PivotTable: Rows = `city`, Values = Sum of `total_amount`. Add a bar PivotChart.
   Formula alternative: `=SUMIFS(SalesData[total_amount], SalesData[city], "Lahore")`
4. **Orders by category** — PivotTable: Rows = `category`, Values = Count of `order_id`.
   Formula alternative: `=COUNTIFS(SalesData[category], "Electronics")`
5. **Monthly sales trend** — PivotTable: Rows = `order_date` (grouped by Month), Values = Sum of `total_amount`. Add a line PivotChart to show growth.
6. **Revenue by payment method** — PivotTable: Rows = `payment_method`, Values = Sum of `total_amount`. Add a pie/doughnut chart.
7. **Slicers** — Insert slicers for `city` and `category` so a manager can filter the whole dashboard in one click.
8. **Formatting** — currency format (PKR), consistent colours, data bars / colour scales on the city table with conditional formatting.

## What this shows
- Turning raw transactional data into management-ready KPIs
- PivotTables and PivotCharts for fast summarising
- SUMIFS/COUNTIFS for criteria-based reporting without pivots
- Structured Table references so the dashboard stays correct as data grows
- Checking totals: pivot grand total must equal the KPI total revenue

## Author
Nabila Iftikhar — Database & Data Analyst | Lab Instructor, Lahore, Pakistan

## Files in this repository

- [`Sales_Dashboard.xlsx`](https://github.com/nabila-iftikhar/excel-sales-dashboard/blob/main/Sales_Dashboard.xlsx) — ready-made Excel dashboard (KPI cards, SUMIFS/COUNTIFS summaries, charts)
- [`sample_sales_data.csv`](https://github.com/nabila-iftikhar/excel-sales-dashboard/blob/main/sample_sales_data.csv) — 240 sample orders used by the dashboard
