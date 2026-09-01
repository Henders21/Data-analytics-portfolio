# A005 | Patient Wait-Time Target

![Project](https://img.shields.io/badge/PROJECT-A005-1F6FEB?style=for-the-badge)
![Tool](https://img.shields.io/badge/TOOL-MICROSOFT_EXCEL-217346?style=for-the-badge)
![Level](https://img.shields.io/badge/LEVEL-FOUNDATIONAL-8250DF?style=for-the-badge)
![Status](https://img.shields.io/badge/STATUS-OPEN-D29922?style=for-the-badge)
![Time](https://img.shields.io/badge/ESTIMATED_TIME-15_MINUTES-F2C811?style=for-the-badge)

## Project Overview

This project compares valid referral wait times with a 10-day management target.

I use a nested IF formula to protect invalid records from being classified as usable data. I then use COUNTIFS to count referrals that are both valid and within the target.

## Project Objective

Answer the following business questions:

- How many valid referrals met the 10-day target?
- Which valid referrals exceeded the target?
- Which rows must remain under review?
- How can wait-time performance support staffing decisions?

## Project Files

| File | Description |
|------|-------------|
| [A005_wait_time_target.xlsx](./A005_wait_time_target.xlsx) | Excel workbook to complete and submit |
| [wait_target_analysis.png](./wait_target_analysis.png) | Required screenshot of the finished analysis |
| [README.md](./README.md) | Project documentation and analysis |

## Dataset Overview

| Detail | Information |
|--------|-------------|
| Source worksheet | A004 Raw Referrals |
| Referral rows | 13 |
| Wait-day target | 10 days |
| Validation field | Column K |
| Target classification field | Column M |
| Data type | Synthetic and de-identified |

## Assignment Requirements

- [ ] Add the Wait Target Status heading in M1.
- [ ] Enter the management target of 10 days in O11.
- [ ] Classify every referral as Review, Within Target, or Over Target.
- [ ] Copy the nested IF formula through row 14.
- [ ] Count valid referrals that met the target.
- [ ] Highlight Within Target in green.
- [ ] Highlight Over Target in red.
- [ ] Highlight Review in yellow.
- [ ] Explain how the metric supports a staffing decision.
- [ ] Submit the completed workbook and screenshot for verification.

## Final Workbook Structure

| Cell or Column | Field | Purpose |
|----------------|-------|---------|
| M1 | Wait Target Status | Classification heading |
| M2:M14 | Referral classifications | Review, Within Target, or Over Target |
| N11 | Wait-Day Target | Management-target label |
| O11 | 10 | Fixed target value |
| N12 | Valid Referrals Within Target | Summary-metric label |
| O12 | Target count | Number of valid referrals meeting the target |

## Excel Formulas

### Wait Target Status

```excel
=IF(K2="Review","Review",IF(F2<=$O$11,"Within Target","Over Target"))
```

Excel evaluates this formula from the outside inward.

1. `K2="Review"` checks whether the row failed the earlier data-quality test.
2. If K2 contains Review, the formula returns Review.
3. If the row is valid, Excel evaluates the second IF.
4. `F2<=$O$11` compares the wait time with the 10-day target.
5. A wait time at or below the target returns Within Target.
6. A wait time above the target returns Over Target.

The dollar signs fully lock O11. When the formula moves down, F2 becomes F3, F4, and later rows. O11 remains O11.

### Valid Referrals Within Target

```excel
=COUNTIFS(K2:K14,"Valid",M2:M14,"Within Target")
```

COUNTIFS counts a row only when both conditions are true:

- Column K contains Valid.
- Column M contains Within Target.

## Symbols and References

| Symbol or Reference | Meaning |
|---------------------|---------|
| `=` | Starts an Excel formula |
| `"Review"` | Exact text value |
| `<=` | Less than or equal to |
| `$O$11` | Fully locked target cell |
| `F2` | Relative reference that changes when copied |
| `K2:K14` | Every cell from K2 through K14 |

## Results

The workbook results remain unverified until the completed A005 file and screenshot are submitted.

| Performance Metric | Status |
|--------------------|--------|
| Valid referrals within target | Pending workbook verification |
| Valid referrals over target | Pending workbook verification |
| Rows requiring review | Pending workbook verification |

## Planned Business Interpretation

The final metric will show whether the clinic is meeting its 10-day wait-time goal with valid referral records.

If many valid referrals exceed the target, management can review therapist availability, referral demand, scheduling delays, and therapy-specific capacity before changing staffing.

## Challenges and Solutions

| Challenge | Solution |
|-----------|----------|
| Preventing invalid rows from receiving a target result | Check Review status before the wait-time comparison |
| Reusing one target across all rows | Lock O11 with dollar signs |
| Handling three possible outcomes | Use a nested IF formula |
| Counting records with two conditions | Use COUNTIFS |
| Making classifications easy to scan | Apply conditional formatting |

## Skills Demonstrated

- Nested IF.
- COUNTIFS.
- Comparison operators.
- Absolute references.
- Relative references.
- Conditional formatting.
- Wait-time target analysis.
- Staffing-oriented business interpretation.

## Future Improvements

- Calculate the percentage of valid referrals meeting the target.
- Compare target performance by clinic.
- Compare wait times by therapy category.
- Create a weekly wait-time trend.
- Add a management dashboard and staffing forecast.

## Project Information

Author: Henders Noel

Project: A005

Tool: Microsoft Excel

Level: Foundational

Status: Open until workbook evidence is verified

[Return to the main portfolio](../../README.md)
