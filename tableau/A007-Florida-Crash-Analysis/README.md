# A007 | Florida Crash Analysis

**Excel · Power Query · Tableau**

Which Florida counties recorded the most crashes, and how did the pattern change by time of day? I used Power Query to prepare the records in Excel and Tableau to compare locations, time periods, injuries, and fatalities.

## Questions behind the dashboard

- Which counties and roads account for the most recorded crashes?
- How do hourly patterns differ by day of the week?
- Do the locations with the most crashes also have the most fatalities?

## How I prepared the data

I combined source files in Power Query, filtered the records to Florida, and standardized the column names. I converted dates such as `20121120` to November 20, 2012, and standardized four-digit times for hourly analysis. I treated `1200` as noon and `2400` as midnight.

I used the cleaned table, `Florida_Crashes_Clean`, to explore the data in Tableau.

## Reading the results

Start with a single year and compare counties. Select a county, then look at how crash counts vary by road and hour. Keep the same filters when comparing injuries and fatalities.

A crash can involve several people. Crash totals count events, while injury and fatality totals count people. A county with more crashes may also have more traffic. Measuring risk per mile would require traffic exposure data.
