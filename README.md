# Financial Sales Performance Dashboard

**Elevate Labs | Data Analyst Internship — Task 4**

![Power BI](https://img.shields.io/badge/Power%20BI-F2C811?style=flat-square&logo=powerbi&logoColor=black)
![Power Query](https://img.shields.io/badge/Power%20Query-217346?style=flat-square)
![DAX](https://img.shields.io/badge/DAX-F2C811?style=flat-square)
![Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=flat-square&logo=microsoftexcel&logoColor=white)
![GitHub](https://img.shields.io/badge/GitHub-181717?style=flat-square&logo=github&logoColor=white)

## Project Overview

This project demonstrates the application of Microsoft Power BI to analyze financial sales data and develop an interactive dashboard for business stakeholders.

The dashboard provides a consolidated view of sales performance, profitability, year-over-year growth, country-wise revenue and product-wise profit. Power Query is used for data preparation, while DAX measures support financial calculations and dynamic reporting.

The project includes data cleaning, data modelling, KPI development, interactive visualizations, business insights and a PowerPoint summary presentation.

## Business Objectives

- Monitor overall financial performance using key performance indicators.
- Analyze monthly sales and profit trends.
- Identify high-performing countries based on revenue.
- Evaluate product performance based on profitability.
- Calculate profit margin and comparable year-over-year sales growth.
- Enable interactive analysis through Year, Country and Segment slicers.
- Support data-driven business decisions.

## Tools and Technologies

| Technology | Purpose |
|---|---|
| Microsoft Power BI | Interactive dashboard development and visualization |
| Power Query | Data cleaning, transformation and preparation |
| DAX | Financial calculations and KPI development |
| Microsoft Excel | Source dataset |
| Microsoft PowerPoint | Project summary and business insights |
| GitHub | Project documentation and file management |

## Dataset Overview

The project uses the Microsoft Financial Sample dataset containing financial and sales information across multiple countries, products and customer segments.

| Parameter | Details |
|---|---|
| Dataset | Financial Sample.xlsx |
| Total records | 700 |
| Total columns | 16 |
| Reporting period | September 2013 – December 2014 |
| Countries | 5 |
| Products | 6 |
| Customer segments | 5 |
| File format | Excel (.xlsx) |

### Dataset Structure

| Column | Description |
|---|---|
| Segment | Customer segment |
| Country | Country associated with the sale |
| Product | Product name |
| Discount Band | Discount classification |
| Units Sold | Quantity of products sold |
| Manufacturing Price | Manufacturing cost per unit |
| Sale Price | Selling price per unit |
| Gross Sales | Sales before discounts |
| Discounts | Discount amount |
| Sales | Revenue after discounts |
| COGS | Cost of goods sold |
| Profit | Sales minus cost of goods sold |
| Date | Sales transaction date |
| Month Number | Numerical month |
| Month Name | Name of the month |
| Year | Reporting year |

## Data Cleaning and Preparation

Power Query was used to prepare the dataset before developing the dashboard.

The preparation process included:

- Importing the Excel dataset into Power BI.
- Renaming the source table to `Financials`.
- Standardizing column names.
- Checking missing values and data errors.
- Reviewing duplicate records.
- Validating numerical and categorical data types.
- Converting financial columns to fixed decimal numbers.
- Ensuring the Date column uses the correct date format.
- Loading the prepared dataset into the Power BI data model.

## Data Modelling

A separate Date table was created using DAX to support time-based analysis and comparable-period calculations.

### Data Model Diagram

```mermaid
erDiagram
    DateTable ||--o{ Financials : filters
    DateTable {
        date Date PK
        int Year
    }
    Financials {
        date Date FK
        string Segment
        string Country
        string Product
        decimal Units_Sold
        decimal Sales
        decimal Profit
        decimal COGS
        decimal Discounts
    }
```

### Relationship Configuration

| Property | Configuration |
|---|---|
| Primary table | DateTable |
| Related table | Financials |
| Relationship column | Date |
| Cardinality | One-to-many (1:*) |
| Cross-filter direction | Single |
| Relationship status | Active |

The Date table provides a unique date reference for filtering financial records.

### Date Table Creation

```dax
DateTable =
CALENDAR(
    MIN(Financials[Date]),
    MAX(Financials[Date])
)
```

### Year Column

```dax
Year = YEAR(DateTable[Date])
```

## Power BI Concepts Implemented

| Concept | Implementation |
|---|---|
| Data import | Excel workbook connection |
| Data cleaning | Power Query Editor |
| Data profiling | Column quality, distribution and profile |
| Data modelling | Date table and table relationship |
| DAX aggregation | SUM |
| Safe division | DIVIDE |
| Filter context | CALCULATE, FILTER and ALL |
| Date functions | CALENDAR, DATE and YEAR |
| Time intelligence | Previous-year sales calculation |
| KPI visualization | Financial performance cards |
| Trend analysis | Line chart |
| Comparative analysis | Bar and column charts |
| Interactive filtering | Year, Country and Segment slicers |
| Dashboard formatting | Consistent dark theme and visual alignment |

## Analysis Workflow

```mermaid
flowchart TD
    A[Financial Excel Dataset] --> B[Import into Power BI]
    B --> C[Data Cleaning using Power Query]
    C --> D[Data Modelling and Date Table]
    D --> E[DAX Measures and KPI Calculations]
    E --> F[Dashboard Design]
    F --> G[Interactive Slicers]
    G --> H[Business Insights]
    H --> I[PowerPoint Summary]
```

## DAX Measures

### Total Sales

```dax
Total Sales = SUM(Financials[Sales])
```

### Total Profit

```dax
Total Profit = SUM(Financials[Profit])
```

### Total Units Sold

```dax
Total Units Sold = SUM(Financials[Units Sold])
```

### Profit Margin

```dax
Profit Margin =
DIVIDE(
    [Total Profit],
    [Total Sales],
    0
)
```

### Total Discounts

```dax
Total Discounts = SUM(Financials[Discounts])
```

### Total COGS

```dax
Total COGS = SUM(Financials[COGS])
```

### Total Gross Sales

```dax
Total Gross Sales = SUM(Financials[Gross Sales])
```

### Previous Year Sales

```dax
Previous Year Sales =
CALCULATE(
    [Total Sales],
    SAMEPERIODLASTYEAR(DateTable[Date])
)
```

This measure demonstrates previous-year sales calculation. The final growth KPI uses comparable reporting periods instead.

## Comparable Year-over-Year Sales Growth

The dataset contains unequal reporting periods:

- 2013: September to December.
- 2014: January to December.

Comparing the complete reporting periods directly would produce a misleading growth percentage.

To ensure a fair comparison, the final dashboard compares September–December 2014 with September–December 2013.

### Comparable Sales 2013

```dax
Comparable Sales 2013 =
CALCULATE(
    [Total Sales],
    FILTER(
        ALL(DateTable),
        DateTable[Date] >= DATE(2013, 9, 1) &&
        DateTable[Date] <= DATE(2013, 12, 31)
    )
)
```

### Comparable Sales 2014

```dax
Comparable Sales 2014 =
CALCULATE(
    [Total Sales],
    FILTER(
        ALL(DateTable),
        DateTable[Date] >= DATE(2014, 9, 1) &&
        DateTable[Date] <= DATE(2014, 12, 31)
    )
)
```

### Sales Growth Percentage

```dax
Sales Growth % =
DIVIDE(
    [Comparable Sales 2014] -
    [Comparable Sales 2013],
    [Comparable Sales 2013]
)
```

The comparable growth measure responds to Country and Segment filters but intentionally ignores the Year slicer because it compares two fixed reporting periods.

## Business KPIs

The following results represent the dashboard with all slicers cleared.

| KPI | Result |
|---|---:|
| Total Sales | $118.73M |
| Total Profit | $16.89M |
| Profit Margin | 14.23% |
| Comparable YoY Sales Growth | 36.88% |

### KPI Definitions

- **Total Sales:** Total revenue generated after discounts.
- **Total Profit:** Total sales minus cost of goods sold.
- **Profit Margin:** Total profit divided by total sales, expressed as a percentage.
- **Sales Growth:** Percentage change in sales between comparable September–December reporting periods.

### Sales by Country

| Country | Total Sales (Approx.) |
|---|---:|
| United States of America | $25.0M |
| Canada | $24.9M |
| France | $24.4M |
| Germany | $23.5M |
| Mexico | $20.9M |

### Profit by Product

| Product | Total Profit (Approx.) |
|---|---:|
| Paseo | $4.8M |
| VTT | $3.0M |
| Amarilla | $2.8M |
| Velo | $2.3M |
| Montana | $2.1M |
| Carretera | $1.8M |

Monetary values in these tables are rounded dashboard values and may not sum exactly to the displayed totals.

## Dashboard Design

The dashboard uses a single-page layout with a consistent dark theme and interactive financial visualizations.

### Dashboard Components

| Visualization | Purpose |
|---|---|
| Total Sales Card | Monitor overall revenue |
| Total Profit Card | Monitor overall profitability |
| Profit Margin Card | Evaluate profit relative to sales |
| Sales Growth Card | Measure comparable-period sales growth |
| Monthly Sales and Profit Trend | Analyze financial performance over time |
| Sales by Country | Compare geographical revenue performance |
| Profit by Product | Identify high- and low-profit products |
| Year Slicer | Filter reporting years |
| Country Slicer | Filter geographical performance |
| Segment Slicer | Filter customer segments |

### Dashboard Theme

| Element | Colour |
|---|---|
| Dashboard background | #101827 |
| Visual background | #1E293B |
| Sales accent | #60A5FA |
| Profit accent | #34D399 |
| Primary text | #FFFFFF |

## Dashboard Preview

![Financial Sales Performance Dashboard](Dashboard_Preview.png)

## Interactive Dashboard Features

- Dynamic KPI calculations using DAX measures.
- Interactive filtering by Year, Country and Segment.
- Cross-filtering between relevant dashboard visuals.
- Monthly financial trend analysis.
- Country-wise sales comparison.
- Product-wise profitability analysis.
- Currency and percentage formatting.
- Consistent visual alignment and dashboard styling.

## Key Business Insights

- **Highest-revenue country:** The United States generated approximately $25 million in sales.
- **Lowest-revenue country:** Mexico generated approximately $20.9 million in sales.
- **Most profitable product:** Paseo generated approximately $4.8 million in profit.
- **Least profitable product:** Carretera generated approximately $1.8 million in profit.
- **Overall profitability:** The business recorded a profit margin of 14.23%.
- **Sales growth:** Sales increased by 36.88% across comparable September–December reporting periods.

These findings describe the supplied sample dataset and should not be generalized to a real business without additional supporting data.

## Business Recommendations

- Evaluate opportunities to expand high-performing products such as Paseo.
- Investigate market conditions and opportunities to improve sales in Mexico.
- Review pricing, discounts and costs associated with lower-profit products.
- Use historical sales trends to support future business planning.
- Monitor profit margins alongside revenue to evaluate financial performance.

## Repository Structure

```text
Financial-Sales-Performance-Dashboard/
├── Financial Sample.xlsx
├── Financial_Sales_Performance_Dashboard.pbix
├── Financial_Sales_Performance_Dashboard_Task4.pptx
├── Dashboard_Preview.png
└── README.md
```

| File | Description |
|---|---|
| Financial Sample.xlsx | Original financial dataset |
| Financial_Sales_Performance_Dashboard.pbix | Interactive Power BI report |
| Financial_Sales_Performance_Dashboard_Task4.pptx | Nine-slide project summary |
| Dashboard_Preview.png | Final dashboard screenshot |
| README.md | Project documentation |

## How to Run

### Option 1 — Explore the Power BI Dashboard

1. Download the repository files.
2. Install Microsoft Power BI Desktop if it is not already installed.
3. Open `Financial_Sales_Performance_Dashboard.pbix`.
4. Navigate to the Financial Overview report page.
5. Use the Year, Country and Segment slicers to explore financial performance.
6. Clear slicer selections to return to the overall dashboard.

The saved Power BI file contains imported data and can be explored without refreshing the source dataset.

### Option 2 — Refresh the Dataset

If Power BI cannot locate the original Excel file during refresh:

1. Open Power BI Desktop.
2. Select Transform Data.
3. Open Data Source Settings.
4. Select the Excel data source.
5. Choose Change Source.
6. Select the downloaded `Financial Sample.xlsx` file.
7. Apply the changes and refresh the report.

### Option 3 — View the Project Presentation

Open `Financial_Sales_Performance_Dashboard_Task4.pptx` using Microsoft PowerPoint.

The presentation includes:

- Project objectives.
- Dataset and tools.
- Project methodology.
- Dashboard overview.
- Financial KPIs.
- Business insights.
- Recommendations.
- Conclusion.

## Key Learnings

- Importing and preparing Excel datasets using Power Query.
- Performing data quality checks and validating data types.
- Creating Date tables and one-to-many relationships.
- Writing DAX measures for financial calculations.
- Understanding filter context and comparable-period analysis.
- Developing interactive dashboards using Power BI.
- Selecting appropriate visualizations for business questions.
- Implementing slicers for dynamic reporting.
- Applying consistent dashboard formatting.
- Translating financial data into actionable business insights.
- Presenting analytical findings to business stakeholders.

## Conclusion

This internship project demonstrates how Microsoft Power BI can transform raw financial data into an interactive business intelligence dashboard.

The dashboard combines data preparation, data modelling, DAX calculations, financial KPIs and interactive visualizations to support sales analysis, profitability evaluation and data-driven decision-making.

## Author

**Darshan R N**  
Data Analyst Intern — Elevate Labs  
Task 4: Dashboard Design
# Financial_Sales_Performance_Dashboard_main
