# -Superstore--Excel--Project
Excel data analysis project including data cleaning, pivot tables, lookup formulas, and dashboard creation.

## Project Overview
This project was developed in **Microsoft Excel** to analyze Superstore sales data through data cleaning, Pivot Tables, formulas, and an interactive dashboard.
The project includes:
- Data cleaning using Power Query
- Business analysis with Pivot Tables
- Data integration using INDEX-MATCH and XLOOKUP
- Calculated fields using Excel formulas
- Interactive dashboard with Pivot Charts and Slicers
- Conditional Formatting
- Formula documentation


## Dataset
The project uses the following tables:
- Orders
- Products
- People
- Returns

## Data Cleaning (Power Query)
The dataset was imported using **Data → Get Data → From Excel Workbook**.

## Business Analysis with Pivot Tables
A total of **14 Pivot Tables** were created to answer business questions.
The analyses include:
- Sales & Profit by Region
- Sales & Profit by Segment
- Sales & Profit by Category
- Most Profitable Sub-Category
- Top 10 Customers
- Top 10 Sub-Categories
- Top 10 Cities
- Sales by Regional Manager
- Segment Performance
- Orders by Ship Mode
- Monthly Sales Trend
- Yearly Sales Trend
- Sales Contribution by Sub-Category
- Returned Orders Analysis

## Lookup Formulas
- =INDEX(People[Regional Manager];MATCH([@Region];People[Region];0))
- =XLOOKUP([@[ProductID]];Products[ProductID];Products[Supplier];"N/A")
- =XLOOKUP([@[Product ID]];Products[Product ID];Products[Unit Cost];"N/A")
- =XLOOKUP([@[Product ID]];Products[Product ID];Products[Target Margin];"N/A")
- =XLOOKUP([@[Order ID]];Returns[Order ID];Returns[Returned];"No")

## Calculated Fields
The project includes several calculated columns using Excel formulas.
Examples include:
- Profit Category (Nested IF)
- Target Status (IF)
- Delivery Days (DAYS)
- Delivery Status (IFS + AND)
- Total Sales (SUMIFS)
- Total Profit (SUMIFS)
- Average Sales (AVERAGEIFS)
- Average Profit (AVERAGEIFS)
- Unique Orders (FILTER + UNIQUE + COUNTA)

# Dashboard

![Dashboard](Dashboard.jpeg)

## KPI Cards

- Total Sales
- Total Profit
- Total Quantity
- Total Orders


## Visualizations
- Line Chart – Monthly Sales & Profit Trends
- Pie Chart – Orders by Ship Mode
- Doughnut Chart – Sales by Category
- Doughnut Chart – Profit by Category
- Bar Chart – Top 10 Customers
- Column Chart – Sales by Sub-Category
- Clustered Column Chart – Sales & Profit by Segment
- Doughnut Chart – Returned Orders
- Bar Chart – Top 5 Cities

The dashboard includes interactive slicers for:
- Year
- Month
- Region

## Conditional Formatting
Conditional Formatting was applied to compare **Profit Margin** with **Target Margin**.
- 🟢 Green → Target Achieved
- 🔴 Red → Below Target

## Formula Documentation
| Formula | Purpose |
|---------|---------|
| INDEX-MATCH | Retrieve Regional Manager |
| XLOOKUP | Retrieve Supplier, Unit Cost, Target Margin, Returned Status |
| IF / Nested IF | Profit Category, Target Status |
| DAYS | Calculate delivery days |
| IFS + AND | Delivery status |
| SUMIFS | Total Sales & Profit |
| AVERAGEIFS | Average Sales & Profit |
| FILTER + UNIQUE + COUNTA | Unique Orders |

## Tools Used
- Microsoft Excel
- Power Query
- Pivot Tables
- Pivot Charts
- Pivot Table Filters
- Slicers
- Conditional Formatting
- Excel Formulas
