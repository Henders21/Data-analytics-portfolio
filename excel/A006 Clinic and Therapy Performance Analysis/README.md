# A006 | Excel Clinic and Therapy Performance Analysis

![Project](https://img.shields.io/badge/PROJECT-A006-1F6FEB?style=for-the-badge)
![Tool](https://img.shields.io/badge/TOOL-MICROSOFT_EXCEL-217346?style=for-the-badge)
![Level](https://img.shields.io/badge/LEVEL-FOUNDATIONAL-8250DF?style=for-the-badge)
![Status](https://img.shields.io/badge/STATUS-COMPLETED-2DA44E?style=for-the-badge)
![Time](https://img.shields.io/badge/ESTIMATED_TIME-40_MINUTES-F2C811?style=for-the-badge)

## Project Overview

This project analyzes synthetic clinic activity in Microsoft Excel through a selectable clinic-and-therapy performance report.

I used multiple-condition formulas to summarize patient demand, first appointments, available therapist hours, completed hours, and cancellations. I calculated utilization and conversion ratios and compared Speech therapy at Lake Highlands and Rockwall.

All records are synthetic training data. The workbook contains no real patient information.

## Project Objective

Answer the following business questions:

- How many records match the selected clinic and therapy?
- How many new inquiries and first appointments were recorded?
- How much therapist capacity was available and used?
- What proportion of inquiries is represented by first appointments?
- How many cancellations occurred?
- Which differences warrant further management review?

## Project Files

| File | Description |
|------|-------------|
| [A006_clinic_therapy_performance.xlsx](./A006_clinic_therapy_performance.xlsx) | Completed Excel workbook with the source data, analysis report, and assignment answers |
| [README.md](./README.md) | Project documentation, formulas, results, and business recommendation |

## Dataset Overview

| Detail | Information |
|--------|-------------|
| Data type | Synthetic clinic-day activity records |
| Source records | 20 |
| Source worksheet | Clinic Therapy Data |
| Source data rows | 2–21 |
| Locations compared | Lake Highlands and Rockwall |
| Therapy used in the reported comparison | Speech |
| Report controls | Clinic in Analysis!B4; Therapy in Analysis!B5 |
| Privacy | No actual patient information |

## Original Dataset

The original records are retained in the **Clinic Therapy Data** worksheet. The comparison below reports the completed analysis results.

Relevant source fields:

| Source column | Field | Purpose |
|---------------|-------|---------|
| B | Clinic | Location criterion |
| C | Therapy | Therapy criterion |
| E | New Inquiries | Patient-demand activity |
| F | First Appointments | Initial appointment activity |
| G | Available Hours | Therapist capacity offered |
| H | Completed Hours | Hours of completed care |
| I | Cancellations | Cancelled appointment count |

## Assignment Requirements

- [x] Analyze a selected clinic and therapy using multiple conditions.
- [x] Count matching records with COUNTIFS.
- [x] Summarize inquiries, appointments, hours, and cancellations with SUMIFS.
- [x] Calculate utilization and conversion with IFERROR-protected division.
- [x] Display both ratios as percentages with two decimal places.
- [x] Test the report with Lake Highlands–Speech and Rockwall–Speech.
- [x] Complete the workbook knowledge and interview answers.
- [x] Document findings and a management recommendation in this README.

## Data Preparation

1. Opened the provided workbook containing the prepared synthetic dataset.
2. Used the **Analysis** worksheet for the report.
3. Selected the clinic in B4 and therapy in B5.
4. Referenced the source rows without overwriting the original data.
5. Used matching-sized source ranges for every multi-condition calculation.
6. Formatted utilization and conversion as percentages.
7. Compared the report under two clinic selections while keeping Speech selected.

## Final Workbook Structure

| Worksheet | Purpose |
|-----------|---------|
| Clinic Therapy Data | Original synthetic records |
| Analysis | Selection controls, formulas, results, and business meanings |
| A006 Answers | Knowledge checks and interview explanations |
| Instructions | Assignment guidance |

| Analysis cell | Report field |
|---------------|--------------|
| B4 | Selected clinic |
| B5 | Selected therapy |
| B8 | Matching records |
| B9 | New inquiries |
| B10 | First appointments |
| B11 | Available hours |
| B12 | Completed hours |
| B13 | Utilization rate |
| B14 | Conversion ratio |
| B15 | Cancellations |

## Excel Formulas

### Formula Symbols and References

- `=` starts an Excel formula.
- Parentheses enclose a function's arguments; commas separate those arguments.
- A colon includes all cells between two endpoints: `$B$2:$B$21` means B2 through B21.
- Single quotation marks surround the worksheet name because it contains spaces. The `!` separates the worksheet name from its cell reference.
- `$` locks a reference; it is not currency formatting. `$B$4` locks both column B and row 4.
- Every source range and selector reference in the COUNTIFS and SUMIFS formulas is fully locked, so copying them down or across does not move those references.
- A relative reference such as `B12` moves when copied: one row down it becomes `B13`; one column right it becomes `C12`.
- `/` means division. The `0` in IFERROR is the fallback value if the calculation produces an error.

### Matching Clinic-Therapy Records — B8

```excel
=COUNTIFS('Clinic Therapy Data'!$B$2:$B$21,$B$4,'Clinic Therapy Data'!$C$2:$C$21,$B$5)
```

Syntax: `COUNTIFS(criteria_range1, criteria1, criteria_range2, criteria2)`.

Excel checks source column B against the clinic selected in B4 and source column C against the therapy selected in B5. Both conditions must match on the same row for that row to be counted. This counts activity records, not unique patients.

### New Inquiries — B9

```excel
=SUMIFS('Clinic Therapy Data'!$E$2:$E$21,'Clinic Therapy Data'!$B$2:$B$21,$B$4,'Clinic Therapy Data'!$C$2:$C$21,$B$5)
```

Syntax: `SUMIFS(sum_range, criteria_range1, criteria1, criteria_range2, criteria2)`.

The first argument identifies inquiry values to add. The next two argument pairs restrict the sum to the selected clinic and therapy. An analyst chooses SUMIFS to add activity for multiple conditions; COUNTIFS instead counts qualifying rows.

Separate miniature example: three matching records with 4, 6, and 5 inquiries produce **15 inquiries** with SUMIFS but **3 records** with COUNTIFS.

### First Appointments — B10

```excel
=SUMIFS('Clinic Therapy Data'!$F$2:$F$21,'Clinic Therapy Data'!$B$2:$B$21,$B$4,'Clinic Therapy Data'!$C$2:$C$21,$B$5)
```

This adds column F for rows matching both selectors. It uses the same criteria arguments as B9, but sums first appointments rather than inquiries.

### Available Hours — B11

```excel
=SUMIFS('Clinic Therapy Data'!$G$2:$G$21,'Clinic Therapy Data'!$B$2:$B$21,$B$4,'Clinic Therapy Data'!$C$2:$C$21,$B$5)
```

This adds available therapist hours from column G for the selected clinic and therapy, establishing the capacity denominator.

### Completed Hours — B12

```excel
=SUMIFS('Clinic Therapy Data'!$H$2:$H$21,'Clinic Therapy Data'!$B$2:$B$21,$B$4,'Clinic Therapy Data'!$C$2:$C$21,$B$5)
```

This adds completed care hours from column H using the same two conditions, establishing the utilization numerator.

### Therapist Utilization — B13

```excel
=IFERROR(B12/B11,0)
```

Syntax: `IFERROR(value, value_if_error)`.

Excel evaluates `B12/B11` first: completed hours divided by available hours. If it succeeds, Excel returns that ratio; if it produces an error, Excel returns zero.

Submitted example: **20 ÷ 24 = 0.833333…**, displayed as **83.33%**. Percentage formatting changes the display, not the stored ratio.

These references are relative. Copying B13 down one row would change the calculation to `B13/B12`, which is not the conversion formula. Enter the separate B14 formula below instead.

### Inquiry-to-First-Appointment Conversion — B14

```excel
=IFERROR(B10/B9,0)
```

Excel divides first appointments in B10 by new inquiries in B9, then returns zero if that calculation errors. The numerator is first appointments; the denominator is inquiries.

Submitted examples:

- Lake Highlands–Speech: **12 ÷ 18 = 66.67%**.
- Rockwall–Speech: **11 ÷ 17 = 64.71%**.

This is the assignment's conversion measure. In real reporting, confirming conversion requires matching first appointments to the same inquiry cohort; daily aggregate totals alone do not establish that link.

### Cancellations — B15

```excel
=SUMIFS('Clinic Therapy Data'!$I$2:$I$21,'Clinic Therapy Data'!$B$2:$B$21,$B$4,'Clinic Therapy Data'!$C$2:$C$21,$B$5)
```

This sums cancellation counts in column I for the selected clinic and therapy. It is a count, not a cancellation rate: calculating a rate would require a defined eligible appointment denominator.

### Formula Checks and Limitations

- Every sum range and criteria range must cover corresponding rows of equal length.
- SUMIFS places the sum range first and supports multiple conditions; SUMIF supports one condition.
- Because the source ranges are locked, copying B9 down will not switch its sum range from E to F. Each metric needs its specified formula.
- IFERROR can hide errors other than division by zero. A zero-denominator ratio is undefined, even though this workbook displays zero as its fallback.
- Fixed ranges stop at row 21. New rows would require updated ranges or a future conversion to Excel Table references.

## Dropdown Testing Process

1. Selected **Lake Highlands** in Analysis!B4 and **Speech** in Analysis!B5.
2. Reviewed the calculated report results.
3. Changed the clinic to **Rockwall**, leaving Speech selected.
4. Compared the recalculated results for both locations.

Changing a selector causes dependent formulas to recalculate. It does **not** mean every displayed number must differ: both submitted selections have identical record counts, hours, utilization, and cancellations.

## Clinic Performance Comparison

| Metric | Lake Highlands — Speech | Rockwall — Speech |
|--------|------------------------:|------------------:|
| Matching records | 3 | 3 |
| New inquiries | 18 | 17 |
| First appointments | 12 | 11 |
| Available hours | 24 | 24 |
| Completed hours | 20 | 20 |
| Utilization | 83.33% | 83.33% |
| Conversion | 66.67% | 64.71% |
| Cancellations | 3 | 3 |

## Final Results

Lake Highlands–Speech recorded one more inquiry and one more first appointment than Rockwall–Speech. Its conversion ratio was approximately **1.96 percentage points higher**, calculated from the underlying ratios.

Both selections used 20 of 24 available hours, leaving **4 available hours unused** in each selection. Both recorded three cancellations. These results summarize the submitted synthetic records only.

## Main Business Finding

The two Speech selections had equal utilization and cancellation counts but slightly different inquiry and first-appointment totals. Rockwall's lower conversion ratio is a reasonable starting point for exploratory review, not proof of a process problem.

Recommended decision: review referral follow-up and appointment scheduling at Rockwall, compare additional reporting periods, and check inquiry-to-appointment timing before changing staffing. The small synthetic sample does not support a definitive claim that one clinic performs worse.

## Challenges and Solutions

The following checks address common analytical pitfalls rather than claiming each occurred during this project.

| Challenge | Solution or safeguard |
|-----------|-----------------------|
| Counting records instead of adding inquiries | Distinguish COUNTIFS from SUMIFS |
| Criteria references moving when copied | Use fully locked source ranges and selection cells |
| Dividing capacity by completed hours | Keep completed hours as the numerator and available hours as the denominator |
| Expecting every dropdown result to change | Check recalculation against source data; equal results may be correct |
| Mistaking a display fallback for a meaningful rate | Investigate zero denominators and other errors masked by IFERROR |
| Overinterpreting a small conversion gap | Review more periods and verify cohort alignment |

## Skills Demonstrated

- Multiple-condition analysis with COUNTIFS and SUMIFS.
- Absolute and relative cell references.
- Cross-worksheet formulas.
- IFERROR and ratio calculations.
- Percentage formatting and metric definitions.
- Dropdown-driven reporting.
- Comparing clinic demand and therapist capacity.
- Evidence-based recommendations and analytical limitations.
- Workbook documentation and interview preparation.

## Knowledge and Interview Talking Points

- **Why SUMIFS?** The report must match both clinic and therapy before adding a value.
- **Why lock references?** Source ranges and selector cells must stay fixed if a formula is copied.
- **What measures demand?** New inquiries measure inquiry activity, not necessarily unique patients.
- **What measures utilization?** Completed hours divided by available hours measures the share of offered capacity used.
- **How would I explain this to leadership?** “I would compare the same therapy across clinics over a consistent period, reviewing inquiries, first appointments, conversion, utilization, and cancellations. I would validate the data, distinguish small differences from persistent patterns, and recommend a focused follow-up review before a staffing change.”

## Future Improvements

- Convert source ranges to an Excel Table for easier expansion.
- Add PivotTables, trend charts, and slicers.
- Compare additional therapy selections and reporting periods.
- Link inquiries and first appointments by a synthetic identifier for cohort conversion.
- Add appropriate denominators for cancellation and no-show rates.
- Incorporate wait times, retention, and staffing forecasts in later projects.
- Distinguish undefined metrics from genuine zero performance in a leadership dashboard.

## Project Information

Author: Henders Noel

Project: A006

Original assignment date: August 27, 2026

Tool: Microsoft Excel

Level: Foundational

Estimated time: 40 minutes

Status: Completed

Data: Synthetic healthcare training data only.

[Return to the main portfolio](../../README.md)
