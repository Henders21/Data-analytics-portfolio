# A004 | Referral Data Cleaning

![Project](https://img.shields.io/badge/PROJECT-A004-1F6FEB?style=for-the-badge)
![Tool](https://img.shields.io/badge/TOOL-MICROSOFT_EXCEL-217346?style=for-the-badge)
![Level](https://img.shields.io/badge/LEVEL-FOUNDATIONAL-8250DF?style=for-the-badge)
![Status](https://img.shields.io/badge/STATUS-COMPLETED-2DA44E?style=for-the-badge)
![Time](https://img.shields.io/badge/ESTIMATED_TIME-50_MINUTES-F2C811?style=for-the-badge)

## Project Overview

This project cleans and validates synthetic pediatric-clinic referral data.

The original data contained inconsistent capitalization, extra spaces, therapy abbreviations, a negative wait time, a missing wait time, and a repeated referral ID.

I preserved the raw data, created standardized columns, flagged questionable records, and calculated quality-control metrics.

## Project Objective

Answer the following business questions:

- Can clinic leadership trust the referral dataset?
- Which records contain invalid wait times?
- Which referral ID appears more than once?
- How many records are valid?
- What is the average wait time among valid records?

## Project Files

| File | Description |
|------|-------------|
| [A004_referral_data_cleaning.xlsx](./A004_referral_data_cleaning.xlsx) | Completed Excel cleaning workbook |
| [raw_referrals.csv](./raw_referrals.csv) | Original synthetic referral records |
| [cleaned_referrals.csv](./cleaned_referrals.csv) | Standardized referral output |
| [cleaning_validation.png](./cleaning_validation.png) | Screenshot of the completed worksheet |
| [A004_referral_data_cleaning_report.docx](./A004_referral_data_cleaning_report.docx) | Portfolio case-study report |
| [README.md](./README.md) | Project documentation and findings |

## Dataset Overview

| Detail | Information |
|--------|-------------|
| Referral rows | 13 |
| Clinics | Lake Highlands and Rockwall |
| Therapy categories | Speech, Occupational, Physical, Feeding, and Sensory |
| Raw columns | 6 |
| Cleaned and validation columns | 6 |
| Data type | Synthetic and de-identified |

## Original Dataset

```csv
ReferralID,Clinic,Therapy,Referral Source,Status,Wait Days
R1001, lake highlands ,speech,Pediatrician,Scheduled,5
R1002,ROCKWALL,OT,school,FIRST VISIT,8
R1003,Lake Highlands,Speech Therapy,family,waiting,12
R1004,rockwall ,Physical Therapy,PEDIATRICIAN,scheduled,4
R1005, Lake Highlands,Feeding,Website,First Visit,7
R1006,ROCKWALL,speech ,school,Cancelled,10
R1007,lake highlands,Sensory,family,Waiting,15
R1008,Rockwall,PT,website,Scheduled,6
R1009,Lake Highlands,occupational,Pediatrician,FIRST VISIT,9
R1010,rockwall,Feeding ,School,waiting,18
R1011,Lake Highlands,speech,Website,Scheduled,-2
R1012,ROCKWALL,OT,family,First Visit,
R1003, Lake Highlands ,Speech Therapy,family,waiting,12
```

## Assignment Requirements

- [x] Create cleaned clinic, therapy, referral-source, and status columns.
- [x] Build a therapy lookup table.
- [x] Remove extra spaces and standardize capitalization.
- [x] Convert therapy abbreviations to approved categories.
- [x] Flag missing and negative wait times.
- [x] Identify later duplicate referral IDs.
- [x] Add conditional formatting.
- [x] Add clinic-name data validation.
- [x] Calculate quality-control metrics.
- [x] Preserve invalid and duplicate rows for investigation.

## Final Workbook Structure

| Column | Field | Purpose |
|--------|-------|---------|
| G | Clean Clinic | Standardized clinic name |
| H | Standard Therapy | Approved therapy category |
| I | Clean Referral Source | Standardized referral source |
| J | Clean Status | Standardized referral status |
| K | Wait Validation | Valid or Review |
| L | Duplicate Check | Unique or Duplicate |

## Excel Formulas

### Clean Clinic

```excel
=PROPER(TRIM(B2))
```

TRIM removes unnecessary spaces. PROPER standardizes capitalization.

### Standard Therapy

```excel
=XLOOKUP(PROPER(TRIM(C2)),$P$2:$P$9,$Q$2:$Q$9,"Review")
```

XLOOKUP matches the cleaned therapy name with an approved category. The dollar signs keep the lookup ranges fixed.

### Clean Referral Source

```excel
=PROPER(TRIM(D2))
```

### Clean Status

```excel
=PROPER(TRIM(E2))
```

### Wait Validation

```excel
=IF(OR(F2="",F2<0),"Review","Valid")
```

OR checks whether the wait time is blank or negative. IF returns Review when either condition is true.

### Duplicate Check

```excel
=IF(COUNTIF($A$2:A2,A2)>1,"Duplicate","Unique")
```

The range starts at the locked cell A2 and expands as the formula moves down. Later occurrences of an ID receive Duplicate status.

### Valid Referrals

```excel
=COUNTIF(K2:K14,"Valid")
```

### Rows Requiring Review

```excel
=COUNTIF(K2:K14,"Review")
```

### Duplicate Rows

```excel
=COUNTIF(L2:L14,"Duplicate")
```

### Rockwall Scheduled Referrals

```excel
=COUNTIFS(G2:G14,"Rockwall",J2:J14,"Scheduled")
```

COUNTIFS requires both the clinic and status conditions to match.

### Average Valid Wait Days

```excel
=AVERAGEIFS(F2:F14,K2:K14,"Valid")
```

AVERAGEIFS calculates the average from records marked Valid. Excel uses AVERAGE. SQL commonly uses AVG.

## Final Results

| Quality Metric | Result |
|----------------|--------|
| Valid referrals | 11 |
| Rows requiring review | 2 |
| Duplicate rows | 1 |
| Rockwall scheduled referrals | 2 |
| Average valid wait days | 9.6 days |

## Main Business Finding

The dataset was not fully reporting-ready.

One negative wait time and one missing wait time required review. Referral ID R1003 appeared twice, which could inflate patient demand and distort wait-time reporting.

The questionable rows remained visible so the source records could be investigated before correction or removal.

## Challenges and Solutions

| Challenge | Solution |
|-----------|----------|
| Extra spaces and inconsistent capitalization | Used TRIM and PROPER |
| Multiple therapy labels for the same service | Used XLOOKUP with a reference table |
| Missing or impossible wait times | Used IF with OR |
| Repeated referral IDs | Used COUNTIF with an expanding range |
| Multiple counting conditions | Used COUNTIFS |
| Invalid values affecting the average | Used AVERAGEIFS |

## Skills Demonstrated

- TRIM.
- PROPER.
- XLOOKUP.
- IF and OR.
- COUNTIF and COUNTIFS.
- AVERAGEIFS.
- Absolute, relative, and expanding references.
- Data validation.
- Conditional formatting.
- Healthcare data-quality analysis.

## Future Improvements

- Resolve invalid records with source-system confirmation.
- Add automated duplicate-removal rules after approval.
- Track referral quality by source and clinic.
- Create a monthly data-quality dashboard.
- Add Power Query for repeatable cleaning.

## Project Information

Author: Henders Noel

Project: A004

Tool: Microsoft Excel

Level: Foundational

Status: Completed

[Return to the main portfolio](../../README.md)
