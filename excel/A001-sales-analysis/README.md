\# A001: Excel Sales and Profit Analysis



\## Project Overview



This project demonstrates how I transformed raw sales data into an organized Excel report. I cleaned the dataset, calculated revenue and profit, sorted transactions, and identified the product with the highest single-transaction revenue.



\## Project Files



\- A001.docx: Original raw sales data.

\- A001.xlsx: Completed Excel workbook with calculations and analysis.



\## Dataset



The dataset contains 10 sales transactions recorded between August 11 and August 15, 2026.



Products included:



\- Lip Gloss

\- Perfume

\- Phone Stand

\- Hair Oil



Original data fields:



\- Date

\- Product

\- Units Sold

\- Price

\- Advertising Cost



\## Data Cleaning Process



1\. Copied the raw sales data into Microsoft Excel.

2\. Selected the cells containing the comma-separated data.

3\. Used Data > Text to Columns.

4\. Selected Delimited and chose Comma as the delimiter.

5\. Separated the data into individual columns.

6\. Formatted dates and currency values.

7\. Added Revenue and Profit columns.

8\. Created a totals row.

9\. Sorted transactions by revenue from highest to lowest.

10\. Created a summary identifying the winning product.



\## Excel Formulas



Revenue per transaction:



=C2\*D2



Profit per transaction:



=F2-E2



Total units sold:



=SUM(C2:C11)



Total advertising cost:



=SUM(E2:E11)



Total revenue:



=SUM(F2:F11)



Total profit:



=SUM(G2:G11)



Highest single-transaction revenue:



=MAX(F2:F11)



Product with the highest single-transaction revenue:



=XLOOKUP(MAX(F2:F11),F2:F11,B2:B11)



\## Results



\- Total transactions: 10

\- Total units sold: 33

\- Total advertising cost: $72.00

\- Total revenue: $454.26

\- Total profit after advertising costs: $382.26

\- Highest single-transaction revenue: $74.97

\- Winning product: Perfume



\## Business Finding



Perfume generated the highest single-transaction revenue. Three units sold at $24.99 each produced $74.97 in revenue.



Profit in this project represents revenue minus advertising cost. Product costs, shipping, taxes, and platform fees are not included.



\## Skills Practiced



\- Data cleaning

\- Text to Columns

\- Currency formatting

\- Excel formulas

\- SUM

\- MAX

\- XLOOKUP

\- Revenue and profit calculations

\- Sorting data

\- Identifying business insights

