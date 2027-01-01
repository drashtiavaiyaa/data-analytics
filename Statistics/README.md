# Statistics and Probability

This repository section contains practical assignments covering statistical concepts, data classification, measurement scales and data analysis.

## Session Index

| Session | Topic | Files |
|---|---|---|
| 2 | Types of Data & Measurement Scales | [Open Workbook](gym_member.xlsx) |
| 3 | Measures of Central Tendency | [Open Workbook](auto_rickshaw_trips.xlsx) |
| 04 | Measures of Dispersion | [Open Workbook](auto_rickshaw_trips.xlsx) |
| 05 | Percentiles, Quartiles & Boxplots | [Workbook](auto_rickshaw_trips.xlsx) · [Notebook](fare_boxplot.ipynb) · [Dataset](auto_rickshaw_trips.csv) |
| 06 | Probability Basics | [Open Workbook](fest_registrations.xlsx) |
| 07 | Conditional Probability & Bayes' Theorem | [Open Workbook](fest_registrations.xlsx) |
| 01 | Introduction to Statistics | [Open Workbook](society_electricity.xlsx) |
| 08 | Probability Distributions (Discrete) | [Open Workbook](kirana_stats.xlsx) |

---

## Session 2 – Types of Data & Measurement Scales

### Project File

- [Open Excel Workbook](gym_member.xlsx)

### Task 1 – Dataset Preparation

Created a fictional dataset containing 150 gym members and 10 variables, including demographic, membership and fitness information.

![Gym Members Dataset](st2_1.png)

### Task 2 – Data Dictionary

Created a data dictionary identifying Excel data types, distinct value counts, statistical data types and measurement scales.

Classified variables using nominal, ordinal, interval and ratio scales.

![Data Dictionary](st2_2.png)

### Task 3 – Data Visualization

Created three charts:

- Members by Plan
- Age Distribution
- Daily Gym Check-ins

Used simulated daily check-in data for the time-series visualization.

![Statistical Charts](st2_3.png)

### Task 4 – Data Validation

Applied dropdown lists, numerical restrictions and date validation to ensure consistent data entry.

Tested invalid inputs using validation error alerts.

![Data Validation](st2_4.png)

### Tools Used

- Microsoft Excel Online
- Statistical data classification
- Excel formulas
- Data visualization
- Data validation

---
## Session 3 – Measures of Central Tendency

### Project File

- [Open Excel Workbook](auto_rickshaw_trips.xlsx)

### Task 1 – Dataset Preparation

Created a fictional Ahmedabad auto-rickshaw dataset containing 300 regular trips and 6 airport trips to analyse the impact of outliers.

![Rickshaw Trips Dataset](st3_1.png)

### Task 2 – Mean, Median and Mode

Calculated measures of central tendency for fare, distance and waiting time.

Compared fare statistics before and after excluding airport trips.

![Central Tendency Analysis](st3_2.png)

### Task 3 – Fare Distribution

Created a frequency distribution using COUNTIFS with ₹50-wide fare intervals and visualised it using a clustered column chart.

![Fare Distribution](st3_3.png)

### Task 4 – Recommended Statistical Measures

Calculated the percentage difference between mean and median using Excel formulas and recommended the appropriate measure using IF conditions.

![Recommended Measures](st3_4.png)

### Key Findings

- Airport trips significantly influence the mean fare.
- Median is less sensitive to extreme values.
- Mean is suitable for waiting time because the percentage difference is below 5%.

### Tools and Functions Used

- Microsoft Excel Online
- AVERAGE
- MEDIAN
- MODE.SNGL
- COUNTIFS
- IF
- ABS
- Column Charts

### Formatting Note

The chart gap width adjustment to 0% remains pending due to Excel Online limitations.

---
---

## Session 4 – Measures of Dispersion

### Workbook
[Open Excel Workbook](auto_rickshaw_trips.xlsx)

### Objective
Analyse the variability and consistency of auto-rickshaw trip fares, travel distances and waiting times.

### Task 1 – Range, Variance and Standard Deviation

Calculated the range, sample variance, sample standard deviation and population standard deviation. Compared fare dispersion with and without airport trips.

![Task 1 - Measures of Dispersion](st4_1.png)

### Task 2 – Coefficient of Variation

Calculated the coefficient of variation for fare, distance and waiting time. Ranked the variables according to their consistency.

![Task 2 - Coefficient of Variation](st4_2.png)

### Task 3 – Manual Variance Calculation

Calculated variance manually using squared deviations and compared the result with Excel's statistical functions.

![Task 3 - Variance Verification](st4_3.png)

### Task 4 – Time Band Analysis

Grouped 300 regular trips into Morning, Afternoon and Night categories. Calculated mean fare, standard deviation and coefficient of variation for each group.

Created a bar chart to compare fare variability across time bands.

![Task 4 - Time Band Analysis](st4_4.png)

### Excel Functions Used

- MAX and MIN
- VAR.S
- STDEV.S and STDEV.P
- AVERAGE and AVERAGEIF
- RANK.EQ
- DEVSQ
- SUMPRODUCT
- COUNTIF
- SQRT
- CHOOSE and RANDBETWEEN

---
---

## Session 5 – Percentiles, Quartiles & Boxplots

### Project Files

- [Excel Workbook](auto_rickshaw_trips.xlsx)
- [CSV Dataset](auto_rickshaw_trips.csv)
- [Python Notebook](fare_boxplot.ipynb)
- [Exported Boxplot](fare_by_timeband_boxplot.png)

### Objective

Analyse the distribution of auto-rickshaw fares, identify outliers and compare fare patterns across different time bands using Excel and Python.

### Task 1 – Quartiles and Outlier Detection

Calculated Q1, Q2, Q3, interquartile range, lower and upper fences, and outlier counts for fare, distance and waiting time across 306 trips.

![Quartiles and Outlier Detection](st5_1.png)

### Task 2 – Percentile Analysis

Calculated the 10th, 90th and 95th percentiles, the percentile rank of a ₹250 fare and the number of trips above the 95th percentile.

![Percentile Analysis](st5_2.png)

### Task 3 – Boxplot Using Python

Created a horizontal boxplot using Seaborn and calculated quartiles using Pandas for comparison with Excel results.

![Python Boxplot](st5_3.png)

### Task 4 – Boxplots by Time Band

Compared fare distributions across Morning, Afternoon and Night trips and calculated median fares for each time band.

![Time Band Analysis](st5_4.png)

### Exported Visualization

![Fare Distribution by Time Band](fare_by_timeband_boxplot.png)

### Tools and Functions Used

- Microsoft Excel
- Google Colab
- Pandas
- Matplotlib
- Seaborn
- QUARTILE.INC
- PERCENTILE.INC
- PERCENTRANK.INC
- COUNTIF

---
---

## Session 6 – Probability Basics

### Workbook

[Open Excel Workbook](fest_registrations.xlsx)

### Objective

Understand classical, experimental and conditional probability through college fest registrations and dice simulations.

### Task 1 – Fest Registration Dataset

Created a fictional dataset of 400 college fest registrations containing student year, pass type, coupon purchases and T-shirt purchases.

![Fest Registration Dataset](st6_1.png)

### Task 2 – Dice Simulation

Generated all 36 possible outcomes of rolling two dice and simulated 1,000 rolls. Compared classical probabilities with observed frequencies and experimental probabilities.

![Dice Simulation](st6_2.png)

### Task 3 – Addition Rule of Probability

Calculated individual, joint and combined probabilities of coupon and T-shirt purchases. Verified the addition rule using a direct probability calculation.

![Addition Rule](st6_3.png)

### Task 4 – Conditional Probability

Calculated the probability of purchasing a T-shirt based on coupon purchases and all four pass types. Compared conditional probabilities with the overall purchase probability.

![Conditional Probability](st6_4.png)

### Excel Functions Used

- RAND
- RANDBETWEEN
- CHOOSE
- IF
- COUNTIF
- COUNTIFS
- SUMPRODUCT
- ROUND
- INT
- MOD
- TEXT

---
---

## Session 7 – Conditional Probability & Bayes' Theorem

### Workbook
[Open Excel Workbook](fest_registration.xlsx)

### Task 1 – Reverse Probability Verification
Calculated conditional probabilities and verified Bayes' theorem.

![Task 1](st7_1.png)

### Task 2 – Pass Type and Coupon Analysis
Calculated conditional probabilities and compared coupon purchase ratios using a column chart.

![Task 2](st7_2.png)

### Task 3 – Gate Scanner Analysis
Calculated expected counts and posterior probabilities using Bayes' theorem.

![Task 3](st7_3.png)

### Task 4 – Simulation of 5,000 Entries
Simulated entry passes and compared observed probability with theoretical probability.

![Task 4](st7_4.png)
---

## Session 1 – Introduction to Statistics

### Workbook
[Open Excel Workbook](society_electricity.xlsx)

### Task 1 – Population Dataset
Created a dataset of 600 flats and calculated population mean electricity consumption and the percentage of flats consuming above 250 units.

![Population Dataset](st1_1.png)

### Task 2 – Random Sampling
Generated five random samples of 30 flats each and compared sample statistics with population parameters.

![Random Sampling](st1_2.png)

### Task 3 – Population Estimation
Estimated total electricity consumption, calculated percentage error and distinguished descriptive statistics from inferential statistics.

![Population Estimation](st1_3.png)

### Task 4 – Sample Means vs Population Mean
Created a combination chart comparing five sample means against the population mean.

![Sample Means vs Population Mean](st1_4.png)
---

## Session 8 – Probability Distributions (Discrete)

### Workbook
[Open Excel Workbook](kirana_stats.xlsx)

### Task 1 – Bernoulli Distribution
Generated 200 store bills, calculated the share of UPI payments and verified the Bernoulli mean and variance against actual statistics.

![Bernoulli Distribution](st8_1.png)

### Task 2 – Binomial Distribution
Calculated individual and cumulative probabilities for 10 bills and visualized the binomial probability distribution.

![Binomial Distribution](st8_2.png)

### Task 3 – Poisson Distribution
Simulated customer arrivals over 120 days and compared observed relative frequencies with theoretical Poisson probabilities using a clustered column chart.

![Poisson Distribution](st8_3.png)

### Task 4 – Staffing Decision
Determined the minimum customer capacity required to cover 95% of evenings and compared theoretical and observed probabilities of receiving more than 10 customers.

![Staffing Decision](st8_4.png)
