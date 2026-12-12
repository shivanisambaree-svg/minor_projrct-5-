# Sales Operations Analytics – Excel Minor Project

## Project Overview

This project, developed as part of the **The Unlox Academy – DA/DS Track**, focuses on analysing sales operations data for a fast-growing, multi-category retail business operating across six Indian cities.

The project uses Microsoft Excel to explore sales performance, identify data-quality issues, analyse customer and product information, evaluate sales representatives, and compare actual revenue with monthly targets. It is designed as an interview-grade Data Analytics assessment covering 30 questions for a total of 100 marks.

## Objectives

- Perform lookups across multiple related datasets.
- Identify duplicates, missing references, inconsistent text formats, and other data-quality issues.
- Calculate revenue and order metrics using conditional aggregation.
- Analyse sales by region, product category, month, quarter, and sales representative.
- Compare sales performance against monthly targets.
- Apply advanced Excel techniques to rank and identify top-performing products and sales representatives.

## Dataset Description

The workbook contains five main data sheets:

| Sheet | Description |
|---|---|
| `Orders` | Approximately 2,000 order records, including order date, customer, product, sales representative, quantity, price, discount, final amount, payment status, and shipping city. |
| `Customers` | 300 customer records with customer name, age, city, segment, and signup date. |
| `Products` | 60 products with product name, category, unit cost, unit price, and active/discontinued status. |
| `Sales_Reps` | 30 sales representatives with their region, hire date, and team-lead details. |
| `Targets` | Monthly sales targets for 30 representatives from January to December 2024. |

The workbook also includes question sheets, helper sheets, calculation sheets, and an answer-notes sheet.

## Tools and Excel Functions Used

**Tool:** Microsoft Excel

**Functions and features covered:**
- `VLOOKUP`
- `INDEX` and `MATCH`
- `SUMIFS`, `COUNTIFS`, and `AVERAGEIFS`
- `SUMPRODUCT`
- `COUNTIF`
- `IF` and nested `IF`
- `RANK`
- `LARGE`
- `TEXTJOIN`
- `MAXIFS`
- PivotTables and calculated fields
- Sorting, filtering, and helper columns
- Date and quarter-based analysis
- Text cleaning using `TRIM` and `PROPER`

## Project Modules

### 1. Lookup Functions – 25 Marks
Uses lookup techniques to retrieve customer, product, category, sales representative, and target information across worksheets. It includes exact-match, approximate-match, two-way, chained, and self-join lookups.

### 2. Data Cleaning and Quality Diagnostics – 20 Marks
Examines duplicate order IDs, whitespace in customer names, inconsistent city names, missing customer references, discontinued products, and potentially suspicious combinations of cancelled orders and high discounts.

### 3. Conditional Aggregation – 25 Marks
Calculates revenue and order counts using multiple conditions. It includes city- and date-based revenue, discount and payment-status analysis, category and customer-segment analysis, top-three representative revenue, performance tiers, and age-based customer segmentation.

### 4. Pivot Table Analysis – 20 Marks
Analyses revenue by sales region and product category, by month and representative, and by quarter. It also examines percentage contribution and profit margin.

### 5. Advanced Excel Analysis – 10 Marks
Ranks sales representatives, calculates cumulative revenue, identifies high-revenue products in the West region, combines the top five representative names, and finds the highest qualifying order value using multiple conditions.

## Workbook Structure

| Worksheet | Purpose |
|---|---|
| `README` | Original project scenario, assessment rules, marks distribution, and dataset overview. |
| `Orders`, `Customers`, `Products`, `Sales_Reps`, `Targets` | Source data sheets. |
| `Q1_Lookups` | Lookup-function questions and answers. |
| `Q2_Cleaning` | Data-cleaning and quality-diagnostic questions. |
| `Q3_Aggregation` | Conditional aggregation questions. |
| `Q4_Pivot` | Pivot-table analysis questions. |
| `Q5_Advanced` | Advanced Excel questions. |
| `Helper_Orders` | Helper columns that bring related customer, product, and representative information together and standardise shipping-city text. |
| `Calc_Reps`, `Calc_Products`, `Calc_Q3`, `Calc_Pivots` | Supporting calculations and formula-driven analysis. |
| `Answer_Notes` | Summary of answers, methods, and important data-quality assumptions. |

## Data Quality Considerations

The source data intentionally contains real-world issues. Examples documented in the workbook include:
- Repeated order IDs that may represent different order records rather than identical duplicate rows.
- Leading or trailing whitespace in customer names.
- Inconsistent capitalisation of city names.
- Orders that refer to customer IDs not present in the Customers sheet.
- Orders involving discontinued products.
- Cancelled orders with high discount percentages.

The analysis uses helper columns where required. The original source data sheets are kept unchanged, in line with the project instructions. Refer to `Answer_Notes` for the assumptions applied to individual questions.

## How to Use the Workbook

1. Open `Excel_Minor_Project_Solved.xlsx` in Microsoft Excel.
2. Review the `README` worksheet for the project scenario and assessment structure.
3. Explore the five source data sheets to understand the data.
4. Review the question sheets from `Q1_Lookups` to `Q5_Advanced`.
5. Refer to the helper and calculation sheets to understand how the results are derived.
6. Use `Answer_Notes` to review the methods and data-quality assumptions.

Some formulas, including `TEXTJOIN` and `MAXIFS`, require a compatible version of Microsoft Excel (such as Microsoft 365 or Excel 2019 and later, depending on the function).

## Expected Learning Outcomes

After completing this project, a learner should be able to:
- Work with multiple related datasets in Excel.
- Apply lookup and conditional aggregation functions.
- Detect and explain common data-quality problems.
- Build summary tables and PivotTable-style analyses.
- Interpret sales trends and representative performance.
- Document assumptions and communicate findings clearly.

## Conclusion

This Excel minor project demonstrates how spreadsheet-based data analytics can support business decisions. By combining data retrieval, data cleaning, aggregation, ranking, and pivot-style analysis, the workbook turns raw sales records into useful insights about revenue, customers, products, regions, and sales-team performance.

---

**Project:** Excel Minor Project – Sales Operations Analytics  
**Track:** Data Analytics / Data Science  
**Platform:** Microsoft Excel  
**Assessment:** 30 Questions | 100 Marks
