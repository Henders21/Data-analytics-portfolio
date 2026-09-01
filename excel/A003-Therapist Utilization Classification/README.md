# A003 | Therapist Utilization Classification

![Project](https://img.shields.io/badge/PROJECT-A003-1F6FEB?style=for-the-badge)
![Tool](https://img.shields.io/badge/TOOL-MICROSOFT_EXCEL-217346?style=for-the-badge)
![Level](https://img.shields.io/badge/LEVEL-FOUNDATIONAL-8250DF?style=for-the-badge)
![Status](https://img.shields.io/badge/STATUS-COMPLETED-2DA44E?style=for-the-badge)
![Time](https://img.shields.io/badge/ESTIMATED_TIME-20_MINUTES-F2C811?style=for-the-badge)

## Project Overview

This project calculates therapist utilization and referral conversion for each synthetic clinic-day record.

I used Excel formulas and conditional formatting to classify each row as High Utilization or Needs Review.

## Project Objective

Answer the following business questions:

- Which clinic days reached at least 80% utilization?
- How many clinic days met the utilization target?
- Which clinic days require further review?
- How can management use utilization classifications without making a rushed staffing decision?

## Project Files

| File | Description |
|------|-------------|
| [A003.xlsx](./A003.xlsx) | Completed Excel workbook with utilization classifications |
| [A003_therapist_utilization_report.docx](./A003_therapist_utilization_report.docx) | Portfolio case-study report |
| [therapist_utilization.png](./therapist_utilization.png) | Screenshot of formulas and classifications |
| [README.md](./README.md) | Project documentation and findings |

## Dataset Overview

| Detail | Information |
|--------|-------------|
| Records | 12 clinic-day records |
| Clinics | Lake Highlands and Rockwall |
| Utilization threshold | 80% |
| Data type | Synthetic and de-identified |

This project uses the same synthetic clinic dataset as A002.

## Assignment Requirements

- [x] Add a Utilization Rate column.
- [x] Add a Conversion Rate column.
- [x] Add a Utilization Status column.
- [x] Calculate utilization for every clinic day.
- [x] Calculate conversion for every clinic day.
- [x] Classify each row using an 80% threshold.
- [x] Format the rate columns as percentages.
- [x] Highlight High Utilization in green.
- [x] Highlight Needs Review in yellow.
- [x] Count high-utilization therapist days.

## Final Workbook Structure

| Column | Field | Purpose |
|--------|-------|---------|
| K | Utilization Rate | Completed hours divided by available hours |
| L | Conversion Rate | First appointments divided by inquiries |
| M | Utilization Status | High Utilization or Needs Review |

## Excel Formulas

### Utilization Rate

```excel
=IFERROR(G2/E2,0)
```

G2 contains completed hours. E2 contains available hours. The slash means division.

Example:

```text
7 completed hours ÷ 8 available hours = 0.875 = 87.50%
```

### Conversion Rate

```excel
=IFERROR(I2/H2,0)
```

I2 contains first appointments. H2 contains new inquiries.

### Utilization Status

```excel
=IF(K2>=0.8,"High Utilization","Needs Review")
```

The formula checks whether the utilization rate in K2 is greater than or equal to 0.80.

### High-Utilization Count

```excel
=COUNTIF(M2:M13,"High Utilization")
```

COUNTIF counts every cell in M2:M13 containing the exact text High Utilization.

## Formula Behavior

- `>=` means greater than or equal to.
- `0.8` represents 80%.
- Quotation marks identify text returned by the IF formula.
- K2, G2, E2, I2, and H2 are relative references.
- When the formula moves down one row, G2/E2 becomes G3/E3.
- Percentage formatting changes the display, not the stored ratio.

## Final Results

| Status | Clinic-Day Count |
|--------|------------------|
| High Utilization | 4 |
| Needs Review | 8 |

## High-Utilization Clinic Days

| Clinic | Therapy | Completed Hours | Available Hours | Utilization |
|--------|---------|-----------------|-----------------|-------------|
| Rockwall | Occupational | 7 | 8 | 87.50% |
| Rockwall | Physical | 8 | 8 | 100.00% |
| Lake Highlands | Speech | 7 | 8 | 87.50% |
| Rockwall | Speech | 7 | 8 | 87.50% |

## Main Business Finding

Four of the twelve clinic-day records reached the 80% utilization threshold.

The eight Needs Review rows should be investigated by clinic, therapy, booking level, cancellations, and scheduling gaps. Low utilization alone does not prove that staffing should be reduced.

## Challenges and Solutions

| Challenge | Solution |
|-----------|----------|
| Calculating a ratio safely | Used IFERROR around the division |
| Applying a management threshold | Used IF with the `>=` operator |
| Making results easy to scan | Applied conditional formatting |
| Counting a text classification | Used COUNTIF |
| Interpreting low utilization responsibly | Recommended investigating the cause before changing staffing |

## Skills Demonstrated

- IF.
- IFERROR.
- COUNTIF.
- Ratio calculations.
- Relative references.
- Percentage formatting.
- Conditional formatting.
- Therapist-capacity analysis.
- Business interpretation.

## Future Improvements

- Compare utilization by clinic and therapy.
- Include booking rates and cancellation rates.
- Track utilization by week and month.
- Add an interactive PivotTable.
- Create a staffing-capacity dashboard.

## Project Information

Author: Henders Noel

Project: A003

Tool: Microsoft Excel

Level: Foundational

Status: Completed

[Return to the main portfolio](../../README.md)
