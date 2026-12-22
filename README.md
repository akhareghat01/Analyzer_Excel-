
# 📊 SALES ANALYZER PROJECT

### Excel Data Analysis • Business Insights • Interactive Dashboard

**A practical sales analytics project built with spreadsheet formulas,
analysis tools, Pivot Tables, charts, and a dashboard.**

![Excel](https://img.shields.io/badge/Tool-WPS%20Office%20%2F%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Data
Analysis](https://img.shields.io/badge/Focus-Data%20Analysis-2563EB?style=for-the-badge)
![Status](https://img.shields.io/badge/Project-Completed-16A34A?style=for-the-badge)

**Created by: Armin Khareghat**
:::

------------------------------------------------------------------------

## 📌 Project Overview

The **Sales Analyzer Project** explores a sales dataset and turns
transaction-level data into useful business information. It covers
customer purchasing patterns, discount scenarios, sales and profit
relationships, descriptive statistics, monthly sales movement,
regional/product performance, and visual reporting.

The workbook contains **200 sales records** and the following working
sheets:

1.  `Project Instructions`
2.  `Dataset`
3.  `Customer Analysis`
4.  `What If Analysis`
5.  `Regression Analysis`
6.  `Descriptive Statistics`
7.  `Monthly Sales Growth`
8.  `High Value Customers`
9.  `Region Product Pivot`
10. `Product Category Summary`
11. `Sales Histogram`
12. `Dashboard`

## 🎯 Project Objectives

-   Highlight the top 10 customers by total purchase.
-   Evaluate how changing discount assumptions affect total profit.
-   Analyze the relationship between Sales and Profit using linear
    regression.
-   Generate descriptive statistics for key numeric fields.
-   Calculate month-wise sales growth and show directional arrows.
-   Add a dynamic timestamp using `NOW()`.
-   Identify high-value customers using lookup and ranking formulas.
-   Compare sales by Region and Product Category with a Pivot Table.
-   Build bar, line, pie, and histogram visuals.
-   Summarize key performance indicators and findings in a dashboard.

## 🧰 Tools & Excel Features

  -----------------------------------------------------------------------
  Area                                Tools / Features
  ----------------------------------- -----------------------------------
  Spreadsheet                         WPS Office Spreadsheet / Microsoft
                                      Excel

  Formulas                            `SUM`, `SUMIF`, `SUMIFS`,
                                      `COUNTIF`, `COUNTIFS`, `MAX`,
                                      `MIN`, `COUNTA`, `UNIQUE`, `INDEX`,
                                      `MATCH`, `LARGE`, `IF`, `IFERROR`,
                                      `NOW`, `SUBTOTAL`

  Analysis                            What-If Analysis, Data Analysis
                                      ToolPak, Descriptive Statistics,
                                      Linear Regression

  Reporting                           Pivot Table, Conditional
                                      Formatting, Custom Number Formats

  Visualization                       Bar / Column Chart, Line Chart, Pie
                                      Chart, Histogram

  Documentation                       Markdown, Mermaid Flowcharts
  -----------------------------------------------------------------------

## 🗂️ Workbook Sheet Guide

### 1. 📋 Project Instructions

Contains the original project topics, 10 main tasks, and deliverable
statement.

![Project Instructions](screenshots/01-project-instructions.png)

### 2. 🧾 Dataset

The source data contains 200 records with fields such as Customer ID,
Customer Name, Region, Product Category, Sales, Quantity, Discount %,
Order Date, Profit, and Timestamp.

![Dataset Preview](screenshots/02-dataset-preview.png)

### 3. 👥 Customer Analysis

Summarizes total purchases by customer and supports the top-customer
analysis.

![Customer Analysis](screenshots/03-customer-analysis.png)

### 4. 🧪 What If Analysis

Compares profit results under different discount scenarios.

![What If Analysis](screenshots/04-what-if-analysis.png)

### 5. 📉 Regression Analysis

Uses Sales as the explanatory variable and Profit as the outcome
variable. The sheet includes regression statistics such as slope,
intercept, and R-squared.

![Regression Analysis](screenshots/05-regression-analysis.png)

### 6. 📊 Descriptive Statistics

Presents descriptive-statistics inputs for Sales, Quantity, Discount,
and Profit.

![Descriptive Statistics](screenshots/06-descriptive-statistics.png)

### 7. 📅 Monthly Sales Growth

Calculates monthly sales, previous-month sales, growth percentage, and
an up/down/steady indicator.

![Monthly Sales Growth
Table](screenshots/07-monthly-sales-growth-table.png)

The monthly trend is also visualized with a line chart.

![Monthly Sales Growth
Chart](screenshots/08-monthly-sales-growth-chart.png)

### 8. 🏆 High Value Customers

Ranks high-value customers and displays customer ID, customer name, and
total purchase.

![High Value Customers](screenshots/09-high-value-customers.png)

### 9. 🌍 Region Product Pivot

Uses a Pivot Table to compare total sales by region and product
category.

![Region Product Pivot](screenshots/10-region-product-pivot.png)

### 10. 🛍️ Product Category Summary

Summarizes sales by product category and supports the category
distribution pie chart.

![Product Category Summary](screenshots/11-product-category-summary.png)

### 11. 📦 Sales Histogram

Groups sales into bins and counts how many records fall into each range.

![Sales Histogram Table](screenshots/12-sales-histogram-table.png)

![Sales Histogram Chart](screenshots/13-sales-histogram-chart.png)

### 12. 📈 Dashboard

Combines the KPI cards, regional/product sales chart, product-category
pie chart, monthly sales trend, histogram, and business insight summary.

![Dashboard Overview](screenshots/14-dashboard-overview.png)

![Dashboard Trends and
Histogram](screenshots/15-dashboard-trends-and-histogram.png)

> **Screenshot note:** These previews were rendered from the uploaded
> workbook. The full workbook print preview is also included in this
> package as `Analyzer_Full_Workbook_Print_Preview.pdf`. Some long data
> sheets span multiple printed pages; the PDF preserves the complete
> print output.

## 🔄 Project Workflow

``` mermaid
flowchart TD
    A[📥 Raw Sales Dataset] --> B[🧹 Review & Prepare Data]
    B --> C[👥 Customer Analysis]
    B --> D[🧪 What-If Discount Analysis]
    B --> E[📉 Sales vs Profit Regression]
    B --> F[📊 Descriptive Statistics]
    B --> G[📅 Monthly Sales Growth]
    B --> H[⏱️ Timestamp Column]
    C --> I[🏆 High-Value Customers]
    B --> J[🌍 Region × Product Pivot]
    B --> K[🛍️ Product Category Summary]
    B --> L[📦 Sales Histogram]
    G --> M[📈 Line Chart]
    J --> N[📊 Bar Chart]
    K --> O[🥧 Pie Chart]
    L --> P[📊 Histogram Chart]
    I --> Q[📌 Dashboard]
    M --> Q
    N --> Q
    O --> Q
    P --> Q
    D --> Q
    E --> Q
    F --> Q
```

## 🧮 Key Formula Examples

> Formula references below are examples of the workbook logic. Adjust
> ranges if the source data layout changes.

**Total Sales**

``` excel
=SUM(Dataset!E2:E201)
```

**Total Profit**

``` excel
=SUM(Dataset!I2:I201)
```

**Total Quantity**

``` excel
=SUM(Dataset!F2:F201)
```

**Unique Customer Names**

``` excel
=COUNTA(UNIQUE(Dataset!B2:B201))
```

**Monthly Sales Growth**

``` excel
=IFERROR((B3-C3)/C3,0)
```

**Growth Direction**

``` excel
=IF(D3>0,"↑",IF(D3<0,"↓","→"))
```

**Timestamp**

``` excel
=NOW()
```

**Sales Frequency up to ₹500**

``` excel
=COUNTIF(Dataset!$E$2:$E$201,"<=500")
```

## 📌 Dashboard KPIs

The workbook dashboard displays these key indicators:

  KPI                                Workbook Result
  -------------------------------- -----------------
  💰 Total Sales                         ₹195,217.76
  💵 Total Profit                         ₹68,287.01
  📦 Total Quantity                            1,999
  👤 Total Unique Customer Names                  27

*The customer KPI uses distinct customer names from the `Customer_Name`
column, as calculated in the workbook.*

## 🔍 Analysis Highlights

-   Sales are compared across five product categories: Books, Clothing,
    Electronics, Furniture, and Office Supplies.
-   Regional sales are compared across Central, East, North, South, and
    West.
-   Monthly sales are tracked over time to identify increases and
    decreases.
-   Discount scenarios are used to observe changes in the profit result.
-   Regression analysis evaluates the relationship between Sales and
    Profit.
-   The histogram groups transaction sales into ranges to show their
    frequency distribution.

## 🧭 Analysis Flow by Topic

``` mermaid
flowchart LR
    A[Customer & Purchase Data] --> B[Customer Ranking]
    A --> C[Regional Analysis]
    A --> D[Product Analysis]
    A --> E[Time Analysis]
    A --> F[Profit Analysis]
    B --> G[Business Insights]
    C --> G
    D --> G
    E --> G
    F --> G
    G --> H[📊 Sales Dashboard]
```

## 📁 Repository Structure

``` text
Sales-Analyzer-Project/
│
├── README.md
├── Analyzer.xlsx
├── Analyzer_Full_Workbook_Print_Preview.pdf
└── screenshots/
    ├── 01-project-instructions.png
    ├── 02-dataset-preview.png
    ├── 03-customer-analysis.png
    ├── 04-what-if-analysis.png
    ├── 05-regression-analysis.png
    ├── 06-descriptive-statistics.png
    ├── 07-monthly-sales-growth-table.png
    ├── 08-monthly-sales-growth-chart.png
    ├── 09-high-value-customers.png
    ├── 10-region-product-pivot.png
    ├── 11-product-category-summary.png
    ├── 12-sales-histogram-table.png
    ├── 13-sales-histogram-chart.png
    ├── 14-dashboard-overview.png
    └── 15-dashboard-trends-and-histogram.png
```

## ✅ Project Deliverables

-   Completed sales analysis workbook with dedicated sheets.
-   Customer purchase analysis and high-value customer ranking.
-   Discount scenario analysis and regression analysis.
-   Descriptive statistics and monthly sales growth analysis.
-   Region/product Pivot Table and category summary.
-   Bar, line, pie, and histogram charts.
-   Dashboard with KPI cards and business insights.
-   README documentation with workbook screenshots and flowcharts.

## 👨‍💻 Author

**Armin Khareghat**

📌 *Sales Analyzer Project --- turning raw sales records into meaningful
business insights.*

------------------------------------------------------------------------


### ⭐ Thank you for viewing this project!

**If you find this project useful, feel free to star the repository.**
🚀
:::
