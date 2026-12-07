# Bank Customer Churn Analysis | Microsoft Excel

## Introduction

This project analyzes **10,000 bank customer records** to understand customer retention and churn patterns. The workbook summarizes overall churn performance and compares customer segments by geography, gender, age group, tenure, number of products, account activity, complaints, satisfaction score, and card type.

The objective is to identify customer groups with higher observed churn rates and turn those findings into practical questions for a bank's customer-retention team. The analysis is descriptive: it highlights patterns in this dataset and does not prove that any individual characteristic causes churn.

## Dataset File

- **Workbook:** `Bank_Churn_Analysis.xlsx`
- **Raw-data sheet:** `Customer_Churn_Records ` (the worksheet name includes a trailing space)
- **Analysis sheet:** `Analysis`
- **Other workbook tabs:** `Dashboard` and `Others`
- **Records:** 10,000 customers
- **Columns:** 20
- **Customer IDs:** 10,000 unique IDs; no duplicate IDs were found in the supplied data
- **Completeness check:** no blank cells were found in the 10,000 raw records across the 20 fields

The supplied workbook does not state the original dataset publisher, source URL, licensing terms, or a reporting date range. Add the original dataset citation and confirm permission to redistribute the data before making the repository public. The workbook also does not explicitly document the currency or units for monetary fields, so this README does not assign a currency symbol.

**Workbook note:** The supplied `Dashboard` and `Others` worksheets contain no populated cell values. The KPI and segment summaries used in this README are present on the `Analysis` sheet. Do not describe the two empty tabs as completed interactive dashboards unless they are populated before publication.

## Questions To Solve

1. What percentage of the 10,000 customers have churned, and what percentage have been retained?
2. How do churn rates differ across France, Germany, and Spain?
3. Is churn distributed differently across gender and the workbook's age groups?
4. How does the number of bank products held relate to observed churn?
5. Do active customers have a lower churn rate than inactive customers?
6. How do churn rates vary by tenure, satisfaction score, card type, and credit-card ownership?
7. How do average account balances compare between churned and retained customers?
8. How strongly is the complaint indicator associated with the churn outcome, and is its timing suitable for predictive analysis?

## Skills and Tools Used

- **Microsoft Excel** — data review, calculations, and analysis
- **Excel Tables and structured references** — organizing and referencing customer records
- **Data Model / PivotTable summaries** — aggregating customer counts and churn rates across segments
- **`GETPIVOTDATA`** — retrieving summary measures from PivotTable/Data Model outputs
- **Excel formulas:** `IF`, `SWITCH`, `CORREL`, `REPT`, `ROUND`, `INT`, `XLOOKUP`, `CONCAT`, `INDEX`, and `MATCH`
- **KPI analysis** — churn rate, retention rate, customer counts, and average measures
- **Segmentation analysis** — comparing churn across customer attributes
- **Data-quality checks** — checking missing values, duplicate IDs, and derived-field consistency
- **Business insight communication** — translating segment comparisons into retention questions and recommendations

## Dataset Contains

The raw-data sheet contains the following 20 fields:

| Column | Description |
|---|---|
| `CustomerId` | Unique customer identifier |
| `Surname` | Customer surname |
| `CreditScore` | Customer credit score |
| `Geography` | Customer's country category (France, Germany, or Spain) |
| `Gender` | Customer gender category |
| `Age` | Customer age |
| `Tenure` | Customer tenure value recorded by the dataset |
| `Balance` | Customer account balance; currency is not documented in the workbook |
| `NumOfProducts` | Number of bank products held by the customer |
| `HasCrCard` | Credit-card indicator (`1` = yes, `0` = no) |
| `IsActiveMember` | Active-member indicator (`1` = yes, `0` = no) |
| `Churned` | Text churn label derived from `Exited` (`Yes` or `No`) |
| `EstimatedSalary` | Estimated customer salary; currency is not documented in the workbook |
| `Exited` | Churn outcome flag (`1` = exited/churned, `0` = retained) |
| `Complained` | Text complaint label derived from `Complain` (`Yes` or `No`) |
| `Complain` | Complaint indicator (`1` = yes, `0` = no) |
| `Satisfaction Score` | Customer satisfaction score recorded on a 1–5 scale |
| `Card Type` | Card category (Diamond, Gold, Platinum, or Silver) |
| `Point Earned` | Customer points earned |
| `age group` | Formula-derived age category |

### Derived fields in the workbook

- **`Churned`:** uses `IF` to convert `Exited = 1` into `Yes` and `Exited = 0` into `No`.
- **`Complained`:** uses `IF` to convert `Complain = 1` into `Yes` and `Complain = 0` into `No`.
- **`age group`:** uses `SWITCH(TRUE, ...)` with these thresholds: `Young` for ages below 35, `Middle-Age` for ages 35–49, `Old` for ages 50–69, and `Very Old` for ages 70 and above.

## KPI Headline

The following headline values are reported in the workbook's `Analysis` sheet and were cross-checked against the raw customer records.

| KPI | Result | Meaning |
|---|---:|---|
| Total customers | **10,000** | Total customer records |
| Retained customers | **7,962** | Customers with `Exited = 0` |
| Retention rate | **79.62%** | Retained customers / total customers |
| Churned customers | **2,038** | Customers with `Exited = 1` |
| Churn rate | **20.38%** | Churned customers / total customers |
| Average satisfaction score | **3.0138 / 5** | Average of `Satisfaction Score` |
| Average tenure | **5.0128** | Average of `Tenure`; unit follows the source field |
| Average age | **38.9218** | Average of `Age` |

## Analysis

The `Customer_Churn_Records` table is the source for the analysis. The workbook derives readable churn, complaint, and age-group fields using Excel formulas. The `Analysis` sheet then presents KPI measures and segment summaries using Excel Data Model / PivotTable-style outputs. `GETPIVOTDATA` formulas retrieve summary measures, while `CORREL` is used on grouped age/churn-rate and credit-score/churn-rate ranges.

The main analytical steps are:

1. Review the raw customer table and its 20 fields.
2. Use the `Exited` field as the churn outcome and convert it to a readable `Churned` label.
3. Create age categories from the age thresholds defined in the workbook.
4. Calculate overall customer, retention, churn, satisfaction, tenure, and age KPIs.
5. Compare customer counts and churn rates across geography, gender, age group, product count, tenure, satisfaction score, card type, complaint status, and active-member status.
6. Compare average account balances for churned and retained customers.
7. Translate the largest segment differences into questions for further investigation and retention testing.

## Every KPI Explained and Insights

### 1. Total Customers — 10,000

This is the number of customer records in the raw-data sheet. All 10,000 `CustomerId` values are unique in the supplied workbook. This is the base population used for the retention and churn calculations.

### 2. Retained Customers — 7,962

These are customers with `Exited = 0`. They represent 79.62% of the dataset. Retention is the larger outcome group in this customer sample.

### 3. Retention Rate — 79.62%

**Calculation:** `Retained Customers / Total Customers`

A 79.62% retention rate means that 7,962 of the 10,000 records are marked as not having exited. This is a dataset-level proportion, not a forecast of future retention.

### 4. Churned Customers — 2,038

These are customers with `Exited = 1`. The workbook's `Churned` formula maps this binary outcome to the text label `Yes`.

### 5. Churn Rate — 20.38%

**Calculation:** `Churned Customers / Total Customers`

The churn rate is 20.38%, meaning 2,038 of the 10,000 customer records are marked as exited. This is the headline outcome for the segmentation analysis.

### 6. Average Satisfaction Score — 3.0138 / 5

This is the average of the `Satisfaction Score` field. The mean is close to 3 on the 1–5 scale. Segment-level churn rates for satisfaction scores 1 through 5 range from approximately 19.64% to 21.80%, so this workbook does not show a large separation in churn rates across those five score categories.

### 7. Average Tenure — 5.0128

This is the average of the `Tenure` field. The workbook does not spell out the unit in a separate data dictionary. The segment churn rates across tenure values 0–10 range from approximately 17.22% to 23.00%, which is a relatively narrow range compared with the differences seen across some other segments.

### 8. Average Age — 38.9218

This is the average of the `Age` field. The age-group segmentation shows a marked difference in observed churn rates, especially for the workbook's `Old` category (ages 50–69).

### 9. Average Balance: Churned vs Retained

| Customer outcome | Average balance |
|---|---:|
| Churned | **91,109.48** |
| Retained | **72,742.75** |

The average balance is higher among churned customers in this dataset. This is a descriptive difference and should not be interpreted as evidence that a higher balance causes churn. Monetary units are not specified in the workbook.

## Segment Analysis and Key Insights

### Churn by Geography

| Geography | Customers | Churned customers | Churn rate |
|---|---:|---:|---:|
| France | 5,014 | 811 | 16.17% |
| Germany | 2,509 | 814 | **32.44%** |
| Spain | 2,477 | 413 | 16.67% |

Germany has the highest observed churn rate at 32.44%, nearly twice the rates shown for France and Spain. Germany and France have similar numbers of churned customers (814 and 811 respectively), even though the Germany customer base is about half the size of France's.

### Churn by Gender

| Gender | Customers | Churned customers | Churn rate |
|---|---:|---:|---:|
| Female | 4,543 | 1,139 | **25.07%** |
| Male | 5,457 | 899 | 16.47% |

The female customer segment has a higher observed churn rate than the male segment in this dataset. This is a reason to investigate customer experience and product fit by segment, not a reason to assume gender itself causes churn.

### Churn by Age Group

| Age group | Age range used in workbook | Customers | Churned customers | Churn rate |
|---|---:|---:|---:|---:|
| Young | Under 35 | 3,679 | 290 | 7.88% |
| Middle-Age | 35–49 | 4,926 | 1,114 | 22.61% |
| Old | 50–69 | 1,244 | 619 | **49.76%** |
| Very Old | 70 and above | 151 | 15 | 9.93% |

The `Old` category has the highest observed churn rate. The `Very Old` category has a much smaller sample (151 customers), so its 9.93% rate should be interpreted cautiously. The age-group boundaries above come from the workbook's `SWITCH` formula.

### Churn by Number of Products

| Products held | Customers | Churned customers | Churn rate |
|---|---:|---:|---:|
| 1 | 5,084 | 1,409 | 27.71% |
| 2 | 4,590 | 349 | 7.60% |
| 3 | 266 | 220 | **82.71%** |
| 4 | 60 | 60 | **100.00%** |

Customers with three or four products show very high churn rates, but those groups are small compared with the one- and two-product groups. The four-product result is based on only 60 customers. These groups should be investigated, but the rates should not be generalized without checking sample size, customer characteristics, and data definitions.

### Churn by Active-Member Status

| Member status | Customers | Churned customers | Churn rate |
|---|---:|---:|---:|
| Inactive | 4,849 | 1,303 | **26.87%** |
| Active | 5,151 | 735 | 14.27% |

Inactive members have a substantially higher observed churn rate than active members. This supports testing engagement and service follow-up strategies, while measuring whether those interventions actually reduce churn.

### Churn by Complaint Status

| Complaint status | Customers | Churned customers | Churn rate |
|---|---:|---:|---:|
| No | 7,956 | 4 | 0.05% |
| Yes | 2,044 | 2,034 | **99.51%** |

The relationship between the complaint flag and churn is unusually strong: 2,034 of 2,044 customers marked as having complained are also marked as churned. This may be a meaningful business signal, but the workbook does not document when a complaint is recorded. Before using `Complain` or `Complained` in a predictive model, verify that the complaint is known before the churn outcome; otherwise, it may create target leakage or reflect a field recorded after the event.

### Churn by Card Type

| Card type | Customers | Churned customers | Churn rate |
|---|---:|---:|---:|
| Diamond | 2,507 | 546 | 21.78% |
| Gold | 2,502 | 482 | 19.26% |
| Platinum | 2,495 | 508 | 20.36% |
| Silver | 2,496 | 502 | 20.11% |

Churn rates across card types are relatively close, ranging from 19.26% to 21.78%. The card type alone does not show a large difference in this analysis.

### Churn by Satisfaction Score

| Satisfaction score | Customers | Churned customers | Churn rate |
|---|---:|---:|---:|
| 1 | 1,932 | 387 | 20.03% |
| 2 | 2,014 | 439 | 21.80% |
| 3 | 2,042 | 401 | 19.64% |
| 4 | 2,008 | 414 | 20.62% |
| 5 | 2,004 | 397 | 19.81% |

The churn rates are fairly similar across satisfaction scores in this dataset. This result should be explored alongside how the satisfaction score is collected and whether it is available for all customer groups.

## Recommendations to Improve

1. **Investigate the Germany segment.** Review product usage, service issues, pricing, customer tenure, and complaint patterns in Germany to understand why its churn rate is higher. Avoid assuming geography itself is the cause.
2. **Prioritize at-risk age groups for research.** The 50–69 age group has a 49.76% churn rate. Examine its product mix, account experience, and service needs before designing any retention intervention.
3. **Improve engagement with inactive members.** Test targeted service check-ins, product education, or relevant engagement campaigns for inactive customers. Compare results with a control group rather than assuming the campaign works.
4. **Review customers with three or four products.** Check whether product complexity, fees, suitability, or data-quality issues explain the high churn rates. Treat the four-product segment cautiously because it contains only 60 customers.
5. **Audit the complaint field and its timing.** Confirm when complaints are logged relative to the churn event. Do not use a post-outcome complaint field in a churn prediction model.
6. **Investigate average balance differences.** Compare balances, customer activity, product holdings, and service experiences for churned and retained customers. The higher average balance among churned customers may help prioritize analysis, but it is not evidence of causation.
7. **Validate the analysis with additional variables and time periods.** The workbook has no transaction history, interaction timeline, or documented observation period. Add these sources before making operational or predictive decisions.
8. **Complete the dashboard tabs.** The supplied `Dashboard` and `Others` sheets are empty. Populate the dashboard with a small set of headline KPIs and clearly labelled segment charts, or remove unused tabs from the final repository.
9. **Document provenance and protect customer information.** Add the source URL and license. Before making the workbook public, confirm redistribution permission and consider removing or masking `CustomerId` and `Surname` from the shared raw-data file.

## Conclusion

This Excel project examines 10,000 bank customer records and reports an overall churn rate of 20.38% and retention rate of 79.62%. The clearest segment differences in the supplied data are higher churn in Germany, among customers aged 50–69, among inactive members, and among customers with three or four products. The complaint indicator is exceptionally closely aligned with churn and needs a timing/data-quality review before it is used for prediction.

The analysis demonstrates practical Excel-based customer segmentation, KPI reporting, PivotTable/Data Model summaries, formula-driven fields, and business interpretation. The findings provide a starting point for deeper investigation and retention experiments; they do not establish causal explanations or guarantee that any proposed intervention will work.

## How to Download and Use the Project

1. Open the GitHub repository that contains this project.
2. Select **Code → Download ZIP** and extract the downloaded folder, or clone the repository using Git.
3. Open `Bank_Churn_Analysis.xlsx` using Microsoft Excel Desktop.
4. Open `Customer_Churn_Records ` to review the source customer records and derived columns.
5. Open `Analysis` to review headline KPIs and segment-level churn summaries.
6. Review the formulas in `Churned`, `Complained`, and `age group` to understand how the workbook derives those fields.
7. If you replace or add source records, preserve the original column names and table structure, then refresh the relevant PivotTables/Data Model outputs and verify that all KPI formulas and summaries update correctly.

A recent version of Microsoft Excel Desktop is recommended because the workbook uses Data Model/PivotTable outputs and formulas such as `SWITCH` and `XLOOKUP`. Other spreadsheet applications may not preserve all workbook functionality.

## About Me

I am a BBA student and aspiring Data Analyst, currently developing practical skills in Excel, SQL, Python, Power BI, and statistics. I enjoy working with real-world datasets, identifying patterns in business problems, and communicating findings through structured analysis and clear reporting. This project demonstrates my Excel-based data analysis, customer segmentation, KPI reporting, and technical documentation skills.

