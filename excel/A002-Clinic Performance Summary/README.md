# A002 | Clinic Performance Summary

![Project](https://img.shields.io/badge/PROJECT-A002-1F6FEB?style=for-the-badge)
![Tool](https://img.shields.io/badge/TOOL-MICROSOFT_EXCEL-217346?style=for-the-badge)
![Level](https://img.shields.io/badge/LEVEL-FOUNDATIONAL-8250DF?style=for-the-badge)
![Status](https://img.shields.io/badge/STATUS-COMPLETED-2DA44E?style=for-the-badge)
![Time](https://img.shields.io/badge/ESTIMATED_TIME-45_MINUTES-F2C811?style=for-the-badge)

## Project Overview

This project summarizes synthetic pediatric-clinic activity for Lake Highlands and Rockwall.

I used Microsoft Excel to calculate patient inquiries, first appointments, available therapist hours, completed therapist hours, utilization rates, and referral conversion rates by clinic.

## Project Objective

Answer the following business questions:

- Which clinic received more patient inquiries?
- Which clinic converted inquiries into first appointments more effectively?
- Which clinic used its available therapist hours more effectively?
- Which clinic should management investigate first?

## Project Files

| File | Description |
|------|-------------|
| [A002.xlsx](./A002.xlsx) | Completed Excel workbook with clinic-level calculations |
| [A002_clinic_performance_report.docx](./A002_clinic_performance_report.docx) | Portfolio case-study report |
| [clinic_performance.png](./clinic_performance.png) | Screenshot of the completed summary |
| [README.md](./README.md) | Project documentation and findings |

## Dataset Overview

| Detail | Information |
|--------|-------------|
| Records | 12 clinic-day records |
| Clinics | Lake Highlands and Rockwall |
| Therapy categories | Speech, Occupational, Physical, and Feeding |
| Date range | August 17–22, 2026 |
| Data type | Synthetic and de-identified |

## Original Dataset

```csv
Date,Clinic,Therapy,Therapist,Available Hours,Booked Hours,Completed Hours,New Inquiries,First Appointments,Cancellations
08/17/2026,Lake Highlands,Speech,Jordan,8,7,6,5,3,1
08/17/2026,Rockwall,Occupational,Taylor,8,8,7,4,3,1
08/18/2026,Lake Highlands,Physical,Morgan,8,6,5,3,2,1
08/18/2026,Rockwall,Speech,Casey,8,7,6,6,4,1
08/19/2026,Lake Highlands,Feeding,Riley,6,5,4,4,2,1
08/19/2026,Rockwall,Physical,Avery,8,8,8,3,3,0
08/20/2026,Lake Highlands,Occupational,Cameron,8,7,6,5,3,1
08/20/2026,Rockwall,Feeding,Bailey,6,4,3,2,1,1
08/21/2026,Lake Highlands,Speech,Jordan,8,8,7,6,4,1
08/21/2026,Rockwall,Occupational,Taylor,8,6,5,4,2,1
08/22/2026,Lake Highlands,Physical,Morgan,8,7,6,3,2,1
08/22/2026,Rockwall,Speech,Casey,8,8,7,5,3,1
```

## Assignment Requirements

- [x] Create a clinic summary table.
- [x] Count therapist-day records by clinic.
- [x] Calculate total inquiries by clinic.
- [x] Calculate total first appointments by clinic.
- [x] Calculate available and completed hours by clinic.
- [x] Calculate therapist utilization rates.
- [x] Calculate referral conversion rates.
- [x] Format utilization and conversion as percentages.
- [x] Compare clinic performance.
- [x] Write a management recommendation.

## Final Summary Structure

| Column | Field | Purpose |
|--------|-------|---------|
| O | Clinic | Clinic being summarized |
| P | Therapist Days | Number of clinic-day records |
| Q | Inquiries | Total new patient inquiries |
| R | First Appointments | Total initial appointments |
| S | Available Hours | Total therapist capacity |
| T | Completed Hours | Hours of completed care |
| U | Utilization Rate | Completed hours divided by available hours |
| V | Conversion Rate | First appointments divided by inquiries |

## Excel Formulas

### Therapist Days

```excel
=COUNTIF($B$2:$B$13,O2)
```

COUNTIF counts rows where the clinic in column B matches the clinic named in O2.

### Total Inquiries

```excel
=SUMIF($B$2:$B$13,O2,$H$2:$H$13)
```

SUMIF adds New Inquiries from column H for the selected clinic.

### Total First Appointments

```excel
=SUMIF($B$2:$B$13,O2,$I$2:$I$13)
```

This formula adds First Appointments from column I for the selected clinic.

### Available Hours

```excel
=SUMIF($B$2:$B$13,O2,$E$2:$E$13)
```

This formula adds Available Hours for the selected clinic.

### Completed Hours

```excel
=SUMIF($B$2:$B$13,O2,$G$2:$G$13)
```

This formula adds Completed Hours for the selected clinic.

### Utilization Rate

```excel
=IFERROR(T2/S2,0)
```

Utilization equals completed hours divided by available hours. IFERROR returns zero if Excel cannot complete the division.

### Conversion Rate

```excel
=IFERROR(R2/Q2,0)
```

Conversion equals first appointments divided by inquiries.

The dollar signs lock the source ranges when formulas are copied. They do not represent currency.

## Final Results

| Clinic | Therapist Days | Inquiries | First Appointments | Available Hours | Completed Hours | Utilization | Conversion |
|--------|-----------------|-----------|--------------------|-----------------|-----------------|-------------|------------|
| Lake Highlands | 6 | 26 | 16 | 46 | 34 | 73.91% | 61.54% |
| Rockwall | 6 | 24 | 16 | 46 | 36 | 78.26% | 66.67% |

## Main Business Finding

Lake Highlands received more inquiries, but both clinics produced 16 first appointments.

Rockwall completed more hours from the same available capacity. It also achieved the higher conversion rate.

Management should review Lake Highlands scheduling and inquiry follow-up because the clinic attracted more demand but converted a smaller percentage and used less therapist capacity.

## Challenges and Solutions

| Challenge | Solution |
|-----------|----------|
| Summarizing many daily rows by clinic | Used COUNTIF and SUMIF |
| Preventing source ranges from moving | Used absolute references with dollar signs |
| Avoiding division errors | Used IFERROR |
| Comparing ratios clearly | Applied percentage formatting |
| Turning calculations into a decision | Compared demand, conversion, and utilization together |

## Skills Demonstrated

- COUNTIF.
- SUMIF.
- IFERROR.
- Absolute and relative references.
- Clinic-level data aggregation.
- Therapist utilization analysis.
- Referral conversion analysis.
- Percentage formatting.
- Business recommendations.

## Future Improvements

- Compare performance by therapy category.
- Add cancellation and no-show rates.
- Create PivotTables and charts.
- Add weekly and monthly trends.
- Build an interactive management dashboard.

## Project Information

Author: Henders Noel

Project: A002

Tool: Microsoft Excel

Level: Foundational

Status: Completed

[Return to the main portfolio](../../README.md)
