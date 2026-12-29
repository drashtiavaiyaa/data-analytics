# Advanced Excel for Analytics

Practical assignments covering data cleaning, Excel formulas,
data analysis, reporting and spreadsheet management.

## Session Index

| Session | Topic | Workbook |
|---|---|---|
| 01 | Excel Interface, Layout & Data Types | [Open Workbook](two_wheeler_listings.xlsx) |
| 03 | Sorting, Basic & Advanced Filtering | [Open Workbook](fest_registrations.xlsx) |
| 05 | Text Functions (Part 1) | [Open Workbook](upi_transactions.xlsx) |
| 06 | Text Functions (Part 2) | [Open Workbook](upi_transactions.xlsx) |
| 07 | Date & Time Functions | [Open Workbook](gym_members.xlsx) |
| 08 | Logical Functions | [Open Workbook](gym_retention.xlsx) |
| 09 | Lookup Functions (Part 1) | [Open Workbook](society_power.xlsx) |
| 10 | Modern Lookup Functions (XLOOKUP) | [Open Workbook](society_xlookup.xlsx) |
| 11 | Advanced Lookup - INDEX & MATCH | [Open Workbook](society_index.xlsx) |
| 12 | Conditional Formatting | [Open Workbook](nbfc_loans.xlsx) |
| 13 | Pivot Tables (Part 1: Basics) | [Open Workbook](tiffin_orders.xlsx) |
| 14 | Pivot Tables (Part 2: Advanced Features) | [Open Workbook](tiffin_advanced.xlsx) |
| 16 | Pivot Charts and Dashboard | [Workbook](tiffin_charts.xlsx) | [View Details](#session-16--pivot-charts-and-dashboard) |
| 17 | Power Query (Basics) | [Open Workbook](recharge_usage.xlsx) |
| 18 | Power Query – Merging & Appending | [Open Workbook](recharge_sources.xlsx) |
| 19 | Excel Dashboard Design | [Open Workbook](recharge_dashboard.xlsx) |
| 21 | Case Study Integration + Mini Dashboard Project | [Open Workbook](expense_dashboard.xlsx) |
| Case Study | Retail Store Sales Dashboard & Analysis | [Open Workbook](kirana_chain.xlsx) |
| 2 | Cell Referencing, Named Ranges & Data Validation | [Open Workbook](two_wheeler_listing.xlsx) |
| 4 | Advanced Filtering & Custom Views | [Open Workbook](fest_registrations.xlsx) |
| 16 | Data Cleaning Tools & Error Handling | [Open Workbook](coaching_admissions.xlsx) |
| 15 | PivotCharts, Slicers & Timelines | [Open Workbook](tiffin_orders.xlsx) |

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
## Session 03 – Sorting, Basic & Advanced Filtering

For this session, I created a college fest registration dataset
with 80 entries, including student names, colleges, events,
team sizes, registration fees and dates.

**Workbook:** [fest_registrations.xlsx](fest_registrations.xlsx)

### Task 1 – Dataset Preparation

Created 80 registrations using Excel formulas and inserted
six blank rows for the filtering exercise.

![Registration dataset](ex3_1.png)

### Task 2 – Removing Blank Rows

Used AutoFilter to identify and remove the six blank rows.
Verified that 80 registrations remained in the dataset.

![Row count](row_count.png)

### Task 3 – Sorting

Created a separate worksheet and sorted the data by college
and event in alphabetical order, followed by registration
fees from highest to lowest.

![Sort settings](ex3_sort.png)

![Sorted data](ex3_3.png)

### Task 4 – Filtering Coding Registrations

Created a criteria sheet for the Coding event and extracted
13 matching registrations with their registration IDs,
student names, colleges and fees.

![Criteria](ex3_criteria.png)

![Coding registrations](ex3_4.png)

The FILTER function was used as an alternative to the
Advanced Filter dialog, which is unavailable in Excel Online.

---


## Session 05 – Text Functions (Part 1)

In this session, I worked with 60 fictional UPI transactions
to practise extracting, masking and formatting text in Excel.

**Workbook:** [upi_transactions.xlsx](upi_transactions.xlsx)

### Task 1 – Transaction Data

Created a dataset containing transaction IDs, payment
amounts and transaction dates.

![Transaction data](ex5_1.png)

### Task 2 – Extracting Transaction Details

Used MID and RIGHT to extract the state code, year,
serial number and bank code. Converted the serial number
into a numeric value using VALUE and checked the length
of each transaction ID using LEN.

![Extracted details](ex5_2.png)

### Task 3 – Masking Transaction IDs

Replaced the six-digit serial number with X characters
using LEFT, RIGHT and REPT while keeping the remaining
parts of the transaction ID unchanged.

![Masked transaction IDs](ex5_3.png)

### Task 4 – Payment Receipts

Generated payment receipts using the transaction amount,
formatted date and masked transaction ID. Used TEXT to
display the amounts and dates in a consistent format.

![Payment receipts](ex5_4.png)

---
## Session 06 – Text Functions (Part 2)

Continued working with the UPI transaction dataset from
Session 5. This session focused on cleaning inconsistent
names, city names and payment remarks.

**Workbook:** [upi_transactions.xlsx](upi_transactions.xlsx)

### Task 1 – Preparing Text Data

Added payer names, cities and payment remarks containing
extra spaces, inconsistent capitalization, special characters
and line breaks.

![Original text data](ex6_1.png)

### Task 2 – Cleaning Payer Names

Used TRIM and PROPER to remove unnecessary spaces and
correct the capitalization of payer names. Compared the
length of each name before and after cleaning using LEN.

![Cleaned payer names](ex6_2.png)

### Task 3 – Cleaning Remarks and Cities

Used CLEAN and SUBSTITUTE to remove unwanted characters
and replace Rs. with INR. Converted city names to uppercase
using UPPER and checked for remaining line breaks.

![Cleaned remarks and cities](ex6_3.png)

### Task 4 – Unique Payer Names

Combined the text cleaning functions, saved the cleaned
names as values and extracted 12 unique payer names.

![Unique payer names](ex6_4.png)

Used UNIQUE instead of the Advanced Filter option because
the latter is unavailable in Excel Online.

---
## Session 07 – Date & Time Functions

Worked with a fictional dataset of 50 gym members to calculate
ages, membership duration, expiry dates and working days.

**Workbook:** [gym_members.xlsx](gym_members.xlsx)

### Task 1 – Membership Data

Created a dataset with joining dates, dates of birth,
membership plans, last visits and personal training details.

![Gym membership data](ex7_1.png)

### Task 2 – Date Calculations

Calculated age and membership tenure using DATEDIF.
Extracted the birth month, joining year and joining day
using MONTH, YEAR and DAY. Displayed the current date
and time using NOW.

![Date calculations](ex7_2.png)

### Task 3 – Membership Expiry

Used EOMONTH to calculate membership expiry dates and
TODAY to calculate the remaining days.

![Membership expiry calculations](ex7_3.png)

Created a separate sheet for upcoming expiries, sorted
by the remaining days. Only two memberships had upcoming
expiry dates at the time of completing this assignment.

![Upcoming expiries](ex7_expiry.png)

### Task 4 – Working Days

Created a list of five sample holiday dates.

![Holiday dates](ex7_holidays.png)

Used NETWORKDAYS to calculate the working days between
joining and the first personal training session, excluding
weekends and listed holidays. Calculated the average
waiting time using AVERAGE.

![PT waiting days](ex7_4.png)

---
## Session 08 – Logical Functions

Continued working with the gym membership dataset from
Session 7 to identify membership status, renewal discounts
and members who need follow-up calls.

**Workbook:** [gym_retention.xlsx](gym_retention.xlsx)

### Task 1 – Membership Status and Tier

Used IF to identify active and expired memberships.
Applied nested IF to classify members into Gold, Silver,
Bronze and New categories based on their tenure.

![Membership status and tier](ex8_1.png)

### Task 2 – Renewal Offers

Calculated the number of days since each member's last
visit and used IFS to assign renewal discounts ranging
from 5% to 20%. Tested all four discount conditions.

![Renewal offers](ex8_2.png)

### Task 3 – Retention Call Flags

Used AND and OR to identify members who need follow-up
calls. Applied XOR to check whether a member belongs
to exactly one of the PT and online membership categories.

![Logical function results](ex8_3.png)

### Task 4 – Retention List

Created a separate retention list and applied AutoFilter
to display members with a TRUE call flag.

Out of 50 members, 44 were identified for follow-up calls,
accounting for 88% of the dataset.

![Filtered retention list](retention_count.png)

---
## Session 09 – Lookup Functions (Part 1)

Worked with electricity consumption data for 40 flats in
a fictional housing society to calculate electricity bills,
maintenance charges and total outstanding dues.

**Workbook:** [society_power.xlsx](society_power.xlsx)

### Task 1 – Electricity Consumption Data

Created a dataset containing flat numbers, blocks, flat
types, owner names and electricity consumption.

![Electricity readings](ex9_1.png)

Prepared a tariff table with different rates based on
the number of units consumed.

![Tariff table](ex9_tariff.png)

### Task 2 – Electricity Bill Calculation

Used approximate-match VLOOKUP to find the applicable
electricity rate and calculate the bill for each flat.

![Bill calculations](ex9_2.png)

Tested the formula with 100, 101, 300 and 301 units
to check the tariff boundaries.

![Boundary tests](ex9_test.png)

### Task 3 – Exact-Match VLOOKUP

Created a lookup panel to find an owner's name using
the flat number. Also demonstrated the limitation of
VLOOKUP when attempting to retrieve data from a column
to the left of the lookup column.

![Lookup panel](ex9_3.png)

### Task 4 – Maintenance Charges

Created a horizontal table containing sample maintenance
charges for 1BHK, 2BHK and 3BHK flats.

![Maintenance table](ex9_maintenance.png)

Used HLOOKUP to retrieve the maintenance charges and
added them to the electricity bills to calculate total dues.

![Total dues](ex9_4.png)

---
---

## Session 10 - Modern Lookup Functions (XLOOKUP)

[Download Excel Workbook](society_xlookup.xlsx)

### Task 1 - Meter Reading History

Created 120 meter readings for 40 flats with different reading dates and electricity consumption values.

![Meter History](ex10_1.png)

### Task 2 - Latest Meter Reading

Used XLOOKUP to find the most recent meter reading for each flat and handled missing flat numbers.

![Latest Reading](ex10_2.png)

### Task 3 - Reverse Lookup

Retrieved flat numbers using owner names and handled names that were not found.

![Reverse Lookup](ex10_3.png)

### Task 4 - Tariff Calculation

Calculated electricity charges using XLOOKUP and compared them with the existing VLOOKUP calculations.

![Tariff Comparison](ex10_4.png)
---

## Session 11 - Advanced Lookup (INDEX & MATCH)

[Download Excel Workbook](society_index.xlsx)

### Task 1 - Monthly Usage Matrix

Created a monthly electricity usage table for 40 flats from January to June.

![Usage Matrix](ex11_1.png)

### Task 2 - Two-Way Lookup

Used INDEX and MATCH to find electricity consumption based on the selected flat number and month. Added dropdowns for both inputs.

![Two-Way Lookup](ex11_2.png)

### Task 3 - Left Lookup

Retrieved flat numbers and blocks using owner names. Inserted a blank column to check whether the formulas continued working.

![Left Lookup](ex11_3.png)

### Task 4 - Peak Usage Month

Used INDEX, MATCH and MAX to identify the month with the highest electricity consumption for each flat.

![Peak Usage Month](ex11_4.png)

## Session 12 – Conditional Formatting

### Overview
Applied conditional formatting techniques to a dataset of 60 fictional NBFC loans.

### Tasks
- Created a dataset of 60 loan records.
- Highlighted duplicate loan IDs.
- Highlighted the top 5 principal amounts and bottom 5 credit scores.
- Applied a three-colour credit score scale and traffic-light indicators.
- Applied formula-based row highlighting based on collection targets.

### Files
- [Excel Workbook](nbfc_loans.xlsx)
- [Task 1 Screenshot](ex12_1.png)
- [Task 2 Screenshot](ex12_2.png)
- [Conditional Formatting Rules](rules_manager.png)

### Screenshots

#### Loan Dataset
![Loan Dataset](ex12_1.png)

#### Conditional Formatting
![Conditional Formatting](ex12_2.png)

#### Rules Manager and Final Output
![Rules Manager](rules_manager.png)

### Note
Custom traffic-light thresholds were implemented using an IF formula due to Excel Online limitations.

---
---

## Session 13 – Pivot Tables (Part 1: Basics)

### Overview

Analyzed 400 tiffin orders using PivotTables to summarize revenue, delivery performance and order distribution across Ahmedabad.

### Workbook

[Open Excel Workbook](tiffin_orders.xlsx)

### Task 1 – Orders Dataset

Created a dataset of 400 tiffin orders containing order dates, areas, meal types, subscription plans, quantities, revenue, delivery personnel and ratings.

![Orders Dataset](ex13_1.png)

### Task 2 – Area and Meal Revenue Analysis

Created a PivotTable summarizing revenue by area and meal type. Verified the grand total of ₹1,200,240 against the original dataset.

![Area and Meal PivotTable](ex13_2.png)

### Task 3 – Delivery Performance

Summarized order counts, average ratings and total revenue by delivery person using the Monthly plan filter.

![Delivery Performance PivotTable](ex13_3.png)

### Task 4 – Order Summary

Created a PivotTable showing order counts by area and meal type, sorted by grand total in descending order.

![Order Summary PivotTable](ex13_4.png)
---

## Session 14 – Pivot Tables (Part 2: Advanced Features)

### Overview
Advanced PivotTable analysis of tiffin service orders using monthly and quarterly summaries, revenue calculations, slicers and drill-down analysis.

### Workbook
[Open Excel Workbook](tiffin_advanced.xlsx)

### Task 1 – Monthly Revenue Analysis
Summarized revenue by year and month using a PivotTable.

![Monthly Revenue](ex14_1.png)

### Task 2 – Quarterly Revenue Analysis
Analyzed quarterly revenue across different meal types.

![Quarterly Revenue](quarterly_trend.png)

### Task 3 – Revenue per Meal
Calculated revenue per meal using total revenue divided by total quantity. Worksheet formulas were used as an alternative to the Calculated Field feature in Excel Online.

![Revenue per Meal](ex14_3.png)

### Task 4 – Slicers and Drill-down
Applied area and meal type slicers to filter orders for Satellite and Veg.

![Slicer Analysis](ex14_4.png)

Extracted detailed order records using PivotTable drill-down.

![Drill-down Details](ex14_5.png)
---

## Session 16 – Pivot Charts and Dashboard

### Workbook
[Download Excel Workbook](tiffin_charts.xlsx)

### Task 1 – Revenue by Area

Created a PivotTable showing total revenue by area, sorted in descending order, and visualized the results using a bar chart with data labels.

![Revenue by Area](ex16_1.png)

### Task 2 – Monthly Trends

Created a line chart showing monthly order counts by subscription plan.

![Monthly Orders](ex16_2.png)

Created a stacked area chart showing monthly revenue by meal type.

![Monthly Revenue](ex16_3.png)

### Task 3 – Revenue Share

Created a pie chart showing the revenue contribution of Diet, Jain and Veg meal categories.

![Revenue Share](ex16_4.png)

### Task 4 – Tiffin Service Dashboard

Combined all four charts into a single dashboard for visual analysis of revenue, order trends and meal preferences.

![Tiffin Service Dashboard](dashboard.png)

### Key Insights

- Total revenue: INR 1,200,240.
- Total orders: 400.
- Maninagar generated the highest revenue.
- Diet meals contributed the highest overall revenue.
- Daily plans recorded the highest order count.

### Excel Online Limitation

Shared area and plan slicers connected to all four charts remain incomplete due to Excel Online limitations.

---
---

## Session 17 – Power Query (Basics)

### Project: Mobile Recharge Data Cleaning

This session focuses on importing CSV data, removing blank rows and duplicates, transforming columns, correcting data types and refreshing the cleaned dataset.

### Project Files

| File | Access |
|---|---|
| Original Excel Workbook | [Open Workbook](recharge_usage.xlsx) |
| Source CSV Dataset | [Open Dataset](recharge_raw.csv) |
| Power Query Project | [Download Power BI File](recharge_usage.pbix) |

### Task 1 – Raw Dataset Preparation

Prepared 292 distinct mobile recharge records with 8 duplicate rows and 8 blank rows.

![Raw Dataset](ex17_1.png)

### Task 2 – Data Cleaning

- Imported the CSV dataset.
- Removed blank rows and duplicate records.
- Removed the circle column.

![Data Cleaning](ex17_2.png)

### Task 3 – Data Transformation

- Removed the Rs prefix from recharge amounts.
- Converted recharge amounts to whole numbers.
- Converted recharge dates using English (India) locale.
- Renamed the query to recharge_clean.

![Data Transformation](ex17_3.png)

### Task 4 – Data Loading and Refresh

Loaded the cleaned dataset containing 292 records. Added one new record to the source CSV and refreshed the query successfully.

**Before Refresh – 292 Records**

![Before Refresh](ex17_4.png)

**After Refresh – 293 Records**

![After Refresh](ex17_5.png)

### Results

| Metric | Result |
|---|---:|
| Original Records | 292 |
| Duplicate Rows Removed | 8 |
| Blank Rows Removed | 8 |
| Cleaned Columns | 5 |
| Records After Refresh | 293 |

**Tool Used:** Power BI Desktop – Power Query Editor.

Power BI was used as an alternative because the required Power Query Editor was unavailable in Excel Online. Excel-specific Close & Load was not performed.

---
## Session 18 – Power Query (Merging & Appending)

### Project Files

- [Source Excel Workbook](recharge_sources.xlsx)
- [Power BI Project](recharge_sources.pbix)

### Task 1 – Import Source Tables

Imported April, May, June and plan reference tables into Power Query.

![Imported Tables](ex18_1.png)

### Task 2 – Append Queries

Standardized column names and appended three monthly tables into recharge_all containing 180 records.

![Appended Queries](ex18_2.png)

### Task 3 – Merge Queries

Performed a Left Outer Join using plan_code, expanded plan details and replaced missing plan names with Unknown plan.

![Merged Queries](ex18_3.png)

### Task 4 – Identify Unmatched Records

Performed a Left Anti Join to identify five unmatched P999 recharge records.

![Unmatched Records](ex18_4.png)

### Tools Used

- Microsoft Excel Online
- Power BI Desktop
- Power Query

### Implementation Note

Power BI Desktop was used for Power Query transformations due to Excel Online limitations. Final queries were loaded into the Power BI data model instead of an Excel worksheet.

---
---

## Session 19 – Excel Dashboard Design

### Workbook

[Open Recharge Dashboard Workbook](recharge_dashboard.xlsx)

### Task 1 – Dashboard Wireframe

Designed a dashboard layout with a header, KPI cards, revenue trends and business insights sections.

![Dashboard Wireframe](ex19_1.png)

### Task 2 – KPI Cards

Created four KPI cards using MIN, MAX, AVERAGE and COUNT functions.

| KPI | Result |
|---|---:|
| Minimum Recharge | ₹149 |
| Maximum Recharge | ₹999 |
| Average Recharge | ₹353.44 |
| Total Recharges | 180 |

![KPI Cards](ex19_2.png)

### Task 3 – Revenue Trends

Created a monthly revenue line chart and a donut chart showing revenue share by plan.

![Revenue Trends](ex19_3.png)

### Task 4 – Revenue Contribution and Business Insights

Added a revenue contribution chart and dynamic business insights using TEXT and concatenation formulas.

![Business Insights](ex19_4.png)

### Key Findings

- Total revenue generated: ₹63,620
- Premium plan generated the highest revenue: ₹28,153
- April recorded the highest monthly revenue: ₹23,600
- Total recharges analysed: 180

### Final Dashboard

![Mobile Recharge Dashboard](dashboard19.png)
---

---

## Session 21 – Case Study Integration + Mini Dashboard Project

### Workbook
[Open Expense Dashboard Workbook](expense_dashboard.xlsx)

### Task 1 – Raw Expense Dataset

Created 120 expense records containing dates, categories, amounts and payment modes.

![Raw Expense Data](ex21_1.png)

### Task 2 – Data Cleaning and Validation

Used TRIM, PROPER, VALUE, DATEVALUE and ISNUMBER to clean and validate the dataset.

![Cleaned Expense Data](ex21_2.png)

### Task 3 – Category Mapping and Data Enrichment

Created a category mapping table containing expense groups and spending limits.

![Category Mapping Table](ex21_map.png)

Used XLOOKUP, TEXT, IF and AND to enrich expense records and identify overspending.

![Enriched Expense Data](ex21_3.png)

### Task 4 – Personal Expense Dashboard

Created three KPI cards and two PivotCharts to analyse personal expenses.

- Total Expenses: ₹313,857
- Average Expense: ₹2,615.48
- Overspend Count: 41
- Spending by Category Group
- Monthly Spending

The payment mode slicer remains on the category_pivot sheet due to difficulties moving it in Excel Online.

![Personal Expense Dashboard](ex21_4.png)
---

## Case Study – Retail Store Sales Dashboard & Analysis

### Project Overview

Analysed sales, revenue and profitability for a fictional Ahmedabad retail chain using Excel and Power Query.

### Project Files

- [Excel Workbook](kirana_chain.xlsx)
- [Power Query Project](kirana.pbix)

### Task 1 – Raw Dataset Preparation

Created 500 sales records with six additional duplicate records, ten missing outlet values and twelve amounts stored as text.

![Raw Sales Dataset](k1.png)

### Task 2 – Power Query Cleaning

- Removed duplicate records.
- Replaced missing outlet values.
- Corrected data types.
- Calculated revenue and profit.
- Prepared 500 cleaned sales records.

![Power Query Cleaning](k2.png)

### Task 3 – Data Enrichment

Used XLOOKUP, TEXT and IF functions to assign suppliers, generate month labels and classify profit margins.

![Enriched Sales Data](k3.png)

### Task 4 – Retail Sales Dashboard

Created four KPI cards displaying minimum profit, maximum profit, average profit and total revenue.

Created PivotTables and PivotCharts to analyse profitability across outlets, categories and months.

![Retail Sales Dashboard](k4.png)

### Timeline and Monthly Analysis

Created an interactive date timeline and analysed monthly profitability from January to June 2026.

![Monthly Analysis and Timeline](k5.png)

### Conditional Formatting

Highlighted the five highest-profit individual sales entries using conditional formatting.

![Top Five Profit Values](k6.png)

### Key Findings

- Total cleaned sales records: 500
- Total profit: ₹189,926.24
- Analysis period: January to June 2026
- Profitability analysed across outlets and product categories.

### Implementation Notes

Power BI Desktop was used for Power Query transformations because of Excel Online limitations.

The outlet slicer and date timeline remain on their respective PivotTable worksheets rather than being placed directly on the dashboard.

---
---

## Session 2 – Cell Referencing, Named Ranges & Data Validation

### Project File

- [Download Excel Workbook](two_wheeler_listing.xlsx)

### Task 1 – Named Ranges

- Created a lists worksheet containing six brands and ten models.
- Created a static named range using brand_list.
- Created a dynamic named range using model_list with INDEX and COUNTA.

![Named Ranges](ex2_1.png)

### Task 2 – Data Validation

Applied validation rules for:

- Brand dropdown list
- Year between 2010 and 2026
- Kilometres driven between 0 and 150000
- Price between INR 15000 and 400000

![Data Validation Error](ex2_2.png)

### Task 3 – Custom Validation

- Restricted listing dates from 1 January 2026 to the current date.
- Validated listing IDs using AND, LEFT and LEN.
- Restricted listing IDs to eight characters beginning with TWL-.

### Task 4 – Invalid Data Identification

Created ten test records containing five valid and five deliberately invalid entries.

Used formula-based conditional formatting to highlight invalid cells in red as an alternative to Circle Invalid Data, which is unavailable in Excel Online.

![Invalid Data Identification](validation_circles.png)

---
---

## Session 4 – Advanced Filtering & Custom Views

### Project File

- [Open Excel Workbook](fest_registrations.xlsx)

### Task 1 – AND Filtering

Created a paid column with 20% of registrations marked as unpaid.

Applied AND criteria to filter records based on:

- Event: Coding
- Fee: Greater than INR 300
- Paid: Yes

![AND Filtering](and_filter.png)

### Task 2 – OR Filtering

Created a criteria worksheet and extracted unpaid registrations for Dance or Quiz events into the pending_fee worksheet.

Used FILTER and CHOOSECOLS to extract the required columns.

![OR Filtering](or_filter.png)

### Task 3 – Custom Views

Created two named Sheet Views:

- all_data: All 80 registration records.
- unpaid_view: 16 unpaid registration records.

![Custom Views](custom_views.png)

### Task 4 – Unique College List

Used SORT and UNIQUE functions to extract a sorted list of distinct college names without duplicate entries.

![Unique College List](unique_colleges.png)

### Implementation Notes

Due to Excel Online limitations:

- Regular filtering and FILTER formulas were used instead of Advanced Filter.
- Sheet Views were used instead of Custom Views.
- Column visibility was adjusted manually where necessary.
- UNIQUE was used to extract distinct college names.

---
---

## Session 16 – Data Cleaning Tools & Error Handling

### Project File

- [Open Excel Workbook](coaching_admissions.xlsx)

### Task 1 – Raw Dataset Preparation

Created a fictional coaching admissions dataset containing 60 student records, including six duplicate records, inconsistent class labels and three intentional division errors.

### Task 2 – Remove Duplicates and Text to Columns

Removed six duplicate records using student_id and record as matching fields, leaving 54 unique records.

Used Text to Columns with a custom pipe delimiter to separate full_name, class_label and stream.

![Duplicate Removal](ex16_1.png)

![Text to Columns](ex16_2.png)

### Task 3 – Flash Fill

Used Flash Fill to extract first and last names from the full_name column for all 54 student records.

![Flash Fill](ex16_3.png)

### Task 4 – Data Standardization and Error Handling

- Standardized inconsistent class labels to Std 11 using Find and Replace with wildcards.
- Used the IF function to prevent division by zero.
- Formatted fee per instalment values to two decimal places.
- Retained the original raw dataset separately.

![Final Cleaned Dataset](ex16_4.png)

### Final Results

| Metric | Result |
|---|---|
| Original records | 60 |
| Duplicates removed | 6 |
| Cleaned records | 54 |
| Division errors corrected | 3 |
| Remaining errors in cleaned data | 0 |

### Implementation Notes

The Error Checking ribbon tool was unavailable in Excel Online. Division errors were corrected directly using the IF function. Zero was used as a placeholder where no instalments were defined.

---
---

## Session 15 – PivotCharts, Slicers & Timelines

### Objective
Create a dashboard to analyse quarterly revenue and monthly order trends for a tiffin delivery business.

### Excel Workbook
[Open or download tiffin_orders.xlsx](./tiffin_orders.xlsx)

### Task 1 – Quarterly Revenue PivotChart
Created a clustered column PivotChart showing quarterly revenue by meal type.

![Quarterly Revenue PivotChart](./ex15_1.png)

### Task 2 – Monthly Order Trend
Created a second PivotTable and a line PivotChart displaying monthly order counts.

![Quarterly Revenue and Monthly Order Trend](./ex15_2.png)

### Task 3 – Slicers and Timeline
Added area and plan slicers, configured PivotTable connections and created an order date timeline.

### Task 4 – Final Dashboard
Designed the Tiffin Orders Overview dashboard with charts, slicers and a timeline.

![Final Tiffin Orders Dashboard](./dash_test.png)

### Tools Used
- Microsoft Excel Online
- PivotTables
- PivotCharts
- Slicers
- Timeline


---
