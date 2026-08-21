# A001 | Excel Sales Analysis

![Project](https://img.shields.io/badge/PROJECT-A001-1F6FEB?style=for-the-badge)
![Tool](https://img.shields.io/badge/TOOL-MICROSOFT_EXCEL-217346?style=for-the-badge)
![Level](https://img.shields.io/badge/LEVEL-FOUNDATIONAL-8250DF?style=for-the-badge)
![Status](https://img.shields.io/badge/STATUS-COMPLETED-2DA44E?style=for-the-badge)
![Time](https://img.shields.io/badge/ESTIMATED_TIME-35_MINUTES-F2C811?style=for-the-badge)

## Project Overview

This project analyzes sales transactions for four retail products.

The original dataset contained comma-separated sales records with information about products, units sold, prices, and advertising expenses.

I organized the data in Microsoft Excel, calculated revenue and profit, sorted transactions by performance, and identified the product with the highest single-transaction revenue.

## Project Objective

Answer the following business questions:

- How many units were sold?
- How much revenue did the transactions generate?
- How much was spent on advertising?
- How much profit remained after advertising costs?
- Which product generated the highest revenue from a single transaction?

## Project Files

| File | Description |
|------|-------------|
| [A001.docx](./A001.docx) | Original sales dataset and source material |
| [A001.xlsx](./A001.xlsx) | Completed Excel workbook with calculations and results |
| [README.md](./README.md) | Project documentation and analysis |

## Dataset Overview

| Detail | Information |
|--------|-------------|
| Transactions | 10 |
| Products | 4 |
| Date range | August 11–15, 2026 |
| Original data columns | 5 |
| Additional calculated columns | 2 |

Products included:

- Lip Gloss
- Perfume
- Phone Stand
- Hair Oil

## Original Dataset

```csv
Date,Product,Units Sold,Price,Advertising Cost
08/11/2026,Lip Gloss,4,8.99,6
08/11/2026,Perfume,2,24.99,10
08/12/2026,Phone Stand,5,12.50,8
08/12/2026,Hair Oil,3,14.99,7
08/13/2026,Lip Gloss,6,8.99,9
08/13/2026,Perfume,1,24.99,5
08/14/2026,Phone Stand,4,12.50,6
08/14/2026,Hair Oil,2,14.99,4
08/15/2026,Lip Gloss,3,8.99,5
08/15/2026,Perfume,3,24.99,12
```

## Assignment Requirements

- [x] Format the Price column as currency.
- [x] Format the Advertising Cost column as currency.
- [x] Add a Revenue column.
- [x] Calculate revenue using units sold multiplied by price.
- [x] Add a Profit column.
- [x] Calculate profit by subtracting advertising cost from revenue.
- [x] Calculate total units sold.
- [x] Calculate total revenue.
- [x] Calculate total advertising cost.
- [x] Calculate total profit.
- [x] Sort transactions from highest revenue to lowest revenue.
- [x] Identify the product with the highest single-transaction revenue.

## Data Preparation

The original records initially appeared together in a single Excel column.

I separated the data using the following steps:

1. Selected the cells containing the raw sales records.
2. Opened the Data tab.
3. Selected Text to Columns.
4. Chose Delimited.
5. Selected Comma as the delimiter.
6. Separated the records into individual columns.
7. Confirmed that each value appeared under the correct heading.
8. Formatted the financial columns as currency.

## Final Workbook Structure

| Column | Field | Purpose |
|--------|-------|---------|
| A | Date | Transaction date |
| B | Product | Product sold |
| C | Units Sold | Number of units purchased |
| D | Price | Price per unit |
| E | Advertising Cost | Advertising expense |
| F | Revenue | Units sold multiplied by price |
| G | Profit | Revenue minus advertising cost |

## Excel Formulas

### Revenue Per Transaction

```excel
=C2*D2
```

This formula multiplies the number of units sold by the price of each unit.

Example:

```text
3 units × $24.99 = $74.97
```

### Profit Per Transaction

```excel
=F2-E2
```

This formula subtracts advertising cost from transaction revenue.

Example:

```text
$74.97 − $12.00 = $62.97
```

### Total Units Sold

```excel
=SUM(C2:C11)
```

Result:

```text
33 units
```

### Total Advertising Cost

```excel
=SUM(E2:E11)
```

Result:

```text
$72.00
```

### Total Revenue

```excel
=SUM(F2:F11)
```

Result:

```text
$454.26
```

### Total Profit

```excel
=SUM(G2:G11)
```

Result:

```text
$382.26
```

### Highest Single-Transaction Revenue

```excel
=MAX(F2:F11)
```

Result:

```text
$74.97
```

### Product With the Highest Revenue

```excel
=XLOOKUP(MAX(F2:F11),F2:F11,B2:B11)
```

Result:

```text
Perfume
```

## Sorting Process

To rank transactions from highest revenue to lowest revenue:

1. Selected the complete transaction range.
2. Excluded the totals row.
3. Opened the Data tab.
4. Selected Sort.
5. Chose Revenue as the sorting column.
6. Selected Largest to Smallest.

Sorting the full dataset kept each product, date, advertising cost, and profit matched to the correct transaction.

## Transactions Ranked by Revenue

| Date | Product | Units Sold | Price | Advertising Cost | Revenue | Profit |
|------|---------|------------|-------|------------------|---------|--------|
| 08/15/2026 | Perfume | 3 | $24.99 | $12.00 | $74.97 | $62.97 |
| 08/12/2026 | Phone Stand | 5 | $12.50 | $8.00 | $62.50 | $54.50 |
| 08/13/2026 | Lip Gloss | 6 | $8.99 | $9.00 | $53.94 | $44.94 |
| 08/14/2026 | Phone Stand | 4 | $12.50 | $6.00 | $50.00 | $44.00 |
| 08/11/2026 | Perfume | 2 | $24.99 | $10.00 | $49.98 | $39.98 |
| 08/12/2026 | Hair Oil | 3 | $14.99 | $7.00 | $44.97 | $37.97 |
| 08/11/2026 | Lip Gloss | 4 | $8.99 | $6.00 | $35.96 | $29.96 |
| 08/14/2026 | Hair Oil | 2 | $14.99 | $4.00 | $29.98 | $25.98 |
| 08/15/2026 | Lip Gloss | 3 | $8.99 | $5.00 | $26.97 | $21.97 |
| 08/13/2026 | Perfume | 1 | $24.99 | $5.00 | $24.99 | $19.99 |

## Final Results

| Performance Metric | Result |
|--------------------|--------|
| Total transactions | 10 |
| Total units sold | 33 |
| Total advertising cost | $72.00 |
| Total revenue | $454.26 |
| Total profit after advertising costs | $382.26 |
| Highest single-transaction revenue | $74.97 |
| Winning product | Perfume |

## Main Business Finding

Perfume generated the highest single-transaction revenue.

On August 15, 2026, three units sold at $24.99 each:

```text
Revenue: 3 × $24.99 = $74.97

Advertising cost: $12.00

Profit after advertising: $62.97
```

For this assignment, profit represents revenue minus advertising expenses. Product costs, shipping, taxes, and platform fees were not included.

## Challenges and Solutions

| Challenge | Solution |
|-----------|----------|
| All transaction data appeared in one column | Used Text to Columns with a comma delimiter |
| Financial values needed consistent formatting | Applied currency formatting |
| Some values appeared as `#####` | Increased the column width |
| Sorting only one column would misalign the data | Sorted the complete transaction range |
| Identifying the highest-performing product required two values | Combined MAX and XLOOKUP |

## Skills Demonstrated

- Data cleaning and preparation.
- Working with comma-separated data.
- Excel Text to Columns.
- Currency formatting.
- Revenue calculations.
- Profit calculations.
- SUM formulas.
- MAX formulas.
- XLOOKUP.
- Sorting and organizing transactions.
- Reviewing business performance.
- Documenting analytical work.

## Future Improvements

Future assignments can build on this project by adding:

- Revenue totals by product.
- Profit comparisons by product.
- Pivot tables.
- Charts and visualizations.
- Advertising performance analysis.
- Interactive Excel dashboards.

## Project Information

Author: Henders Noel

Project: A001

Tool: Microsoft Excel

Level: Foundational

Status: Completed

[Return to the main portfolio](../../README.md)
