# Advanced Excel for Analytics

Practical assignments covering data cleaning, Excel formulas,
data analysis, reporting and spreadsheet management.

## Session Index

| Session | Topic | Workbook |
|---|---|---|
| 01 | Excel Interface, Layout & Data Types | [Open Workbook](two_wheeler_listings.xlsx) |

---

## Session 01 – Excel Interface, Layout & Data Types

### Overview

This session uses a fictional Ahmedabad two-wheeler dealership
dataset containing 40 vehicle listings to demonstrate data type
identification, error handling, data cleaning and cell referencing.

### Project Files

| File | Description |
|---|---|
| [two_wheeler_listings.xlsx](two_wheeler_listings.xlsx) | Excel workbook containing all three worksheets |
| [Raw Dataset](ex1_1.png) | Original dataset |
| [Data Type Audit](ex1_2.png) | Data type and error validation |
| [Clean Dataset](ex1_3.png) | Corrected data types |
| [Transfer Fee Calculation](ex1_4.png) | Absolute cell referencing |

### Workbook Structure

| Worksheet | Purpose |
|---|---|
| raw | Original 40 vehicle listings |
| type_audit | Data type identification and error testing |
| clean | Corrected data and transfer fee calculation |

### Task 1 – Raw Dataset Creation

Created 40 vehicle listings with intentionally mixed data types
for prices, dates and verification status.

![Raw Dataset](ex1_1.png)

### Task 2 – Data Type Audit

Used TYPE, ISNUMBER, ISTEXT, ISERROR and ISNA
to identify data types and evaluate spreadsheet errors.

![Data Type Audit](ex1_2.png)

### Task 3 – Data Cleaning

Converted text-based prices and dates into numerical values
and verification status into Boolean values.

![Clean Dataset](ex1_3.png)

### Task 4 – Absolute Cell Referencing

Calculated the final vehicle price by applying a fixed
2% transfer fee using an absolute cell reference.

![Transfer Fee Calculation](ex1_4.png)

### Functions Used

- ROW
- CHOOSE
- MOD
- RANDBETWEEN
- DATE
- TYPE
- ISNUMBER
- ISTEXT
- VALUE
- DATEVALUE
- IF
- ISERROR
- ISNA

### Learning Outcomes

- Identification of incorrect data types
- Spreadsheet error detection
- Data cleaning and validation
- Relative and absolute cell referencing
- Percentage-based calculations

### Platform Note

Microsoft Excel Online was used for this assignment.
Desktop-specific Quick Access Toolbar customization and
R1C1 reference mode remain pending.

---
