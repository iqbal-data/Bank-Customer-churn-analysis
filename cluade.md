# 🏦 Bank Customer Churn Analysis Dashboard | Excel

![Tool](https://img.shields.io/badge/Tool-Microsoft%20Excel-217346?logo=microsoftexcel&logoColor=white)
![Skills](https://img.shields.io/badge/Power%20Query%20%7C%20Power%20Pivot%20%7C%20DAX-1f4e79)
![Records](https://img.shields.io/badge/Records-10%2C000%20customers-informational)

> An interactive Excel dashboard that analyzes 10,000 bank customers to show **who is leaving, why they might be leaving, and where to act first**.

<p align="center">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/Churn_Dashboard.png" width="500">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/Churn_Others.png" width="500">
</p>

---

## 📌 Introduction

Winning a new customer costs far more than keeping an existing one. For a bank, every customer who leaves (**churns**) takes their deposits, loans, and future revenue with them. Understanding *who* leaves and *what they have in common* is the first step to keeping them.

This project analyzes **10,000 retail banking customers across France, Germany, and Spain**. I built a two-page interactive Excel dashboard powered by **Power Query, a Power Pivot Data Model, and DAX measures**. It tracks the bank's retention KPIs and breaks churn down by geography, gender, age, credit score, account balance, number of products, tenure, satisfaction, card type, and complaints.

**Why it matters:** The dashboard helps a retention or marketing team find the highest-risk customer groups and prioritize where to spend their retention budget.

---

## 📂 Dataset File

| Item | Details |
|---|---|
| **File** | [`Bank_Churn_Analysis.xlsx`](./Bank_Churn_Analysis.xlsx) |
| **Location** | Included in this repository |

The workbook contains four sheets:

| Sheet | Purpose |
|---|---|
| `Dashboard` | Page 1: headline KPIs, churn by gender, geography, age, credit score, balance, and complaints |
| `Others` | Page 2: churn by number of products, tenure, satisfaction score, and card type |
| `Analysis` | All pivot tables, correlation calculations, and chart sources behind the dashboards |
| `Customer_Churn_Records` | The raw customer-level data (10,000 rows × 20 columns), stored as an Excel Table |

---

## ❓ Question To Solve

**Primary question:** *Which customers are leaving the bank, and what factors are linked to their decision?*

Supporting questions:

- What are the bank's overall retention and churn rates?
- Does churn differ by country, gender, or age group?
- Do customers who hold more products, have higher balances, or are more active stay longer?
- Do satisfaction scores, card type, tenure, or credit score predict who leaves?
- How strongly are customer complaints connected to churn?

---

## 🛠️ Skills Used or Tools Used

**Tool:** Microsoft Excel

**Skills demonstrated:**

- **Power Query** to load and prepare the customer data
- **Power Pivot (Data Model) and DAX measures** for Total Customers, Retained Customers, Retention Rate, Churned Customers, Churn Rate, Average Satisfaction, Average Tenure, and Average Age
- **Pivot Tables** (16 in total) and **Pivot Charts** for segment analysis
- **Slicers** (Gender, Geography, Age Group, Complained) that filter the dashboard interactively
- **Calculated columns** using `IF` and `SWITCH` to create Yes/No churn flags and customer age groups
- **Statistical analysis** with `CORREL` to test relationships between churn and age, credit score, and tenure
- **Lookup and text formulas:** `GETPIVOTDATA`, `XLOOKUP`, `INDEX/MATCH`, `CONCAT`
- **In-cell visuals** built with `REPT` (progress bars and star ratings)
- **Data visualization:** map chart, scatter plots, combo (column + line) charts, bar charts, and doughnut chart
- **Dashboard design and data storytelling** with page navigation

---

## 🗃️ Dataset Contains

**10,000 customer records** with **20 columns**, with no missing values and no duplicate customer IDs.

| Category | Columns |
|---|---|
| **Identifiers** | `CustomerId`, `Surname` |
| **Demographics** | `Geography` (France, Germany, Spain), `Gender`, `Age`, `age group` (calculated) |
| **Financial profile** | `CreditScore`, `Balance`, `EstimatedSalary`, `Point Earned` |
| **Banking relationship** | `Tenure` (years), `NumOfProducts`, `HasCrCard`, `IsActiveMember`, `Card Type` (Diamond, Gold, Platinum, Silver), `Satisfaction Score` (1 to 5) |
| **Complaints** | `Complain` (1/0), `Complained` (Yes/No, calculated) |
| **Outcome** | `Exited` (1 = left, 0 = stayed), `Churned` (Yes/No, calculated) |

**Age groups** (calculated with `SWITCH`): **Young** = under 35, **Middle-Age** = 35 to 49, **Old** = 50 to 69, **Very Old** = 70 and over.

**Data notes**

- **Churn** means the customer exited the bank (`Exited = 1`). **Retained** means they stayed.
- 36.2% of customers have a zero balance.
- The dataset is a single snapshot with no dates, so trends over time and cohort analysis are not possible.
- `Complain` and `Exited` are almost perfectly aligned (see the Complaints insight below), so complaint data should be treated with care.

---

## 📊 KPI Headline
<p align="center">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/Core_KPI.png" alt="Bank Loan KPI Summary" width="850">
</p>

### Core KPIs

| KPI | Value |
|---|---|
| **Total Customers** | **10,000** |
| **Retained Customers** | **7,962** |
| **Retention Rate** | **79.62%** |
| **Churned Customers** | **2,038** |
| **Churn Rate** | **20.38%** |
| **Average Satisfaction Score** | **3.01 / 5** |
| **Average Tenure** | **5.01 years** |
| **Average Age** | **38.92 years** |

### Supporting Churn Metrics

| Metric | Result |
|---|---|
| **Churn by Gender** | Female **25.07%** vs. Male **16.47%** |
| **Churn by Country** | Germany **32.44%**, Spain **16.67%**, France **16.17%** |
| **Churn by Age Group** | Old **49.76%**, Middle-Age **22.61%**, Very Old **9.93%**, Young **7.88%** |
| **Avg Balance: Churned vs. Retained** | **$91,109** vs. **$72,743** |
| **Churn by Complaint** | Complained **99.51%** vs. No complaint **0.05%** |
| **Correlation: Age vs. Churn Rate** | **+49.98%** |
| **Correlation: Credit Score vs. Churn Rate** | **−44.48%** |

*All Are Mentioned In-Detailed Below*

---

## 🔍 Analysis

**Approach and process**

1. **Loaded and prepared the data** with Power Query and stored it as an Excel Table.
2. **Added calculated columns:** Yes/No flags for churn and complaints, and an age group column using `SWITCH`.
3. **Built a Data Model with DAX measures** for the retention and churn KPIs so they respond to every slicer.
4. **Created 16 pivot tables** to break churn down by gender, country, age group, number of products, tenure, satisfaction score, card type, and complaint status.
5. **Tested relationships** with `CORREL` for age, credit score, and tenure against churn rate.
6. **Compared balances** of churned and retained customers.
7. **Designed two dashboard pages** with slicers for Gender, Geography, Age Group, and Complained, plus in-cell progress bars and star ratings for the KPI cards.
8. **Went deeper on drivers.** Checked churn rates by activity status, balance, and credit score band, and combined segments (for example, country and gender) to find the highest-risk groups.

**Dashboard pages**

| Page | What it shows |
|---|---|
| **Dashboard** | KPI cards, churn by gender, country (map and bar), age (scatter and age group), credit score, average balance, and complaints |
| **Others** | Churn by number of products, tenure, satisfaction score, and card type |

---

## 💡 Every KPI Depth Explained and Insights

### 1. Total Customers: 10,000
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/Total_customers.png" alt="Bank Loan KPI Summary" width="180">
</p>

**What it means:** The size of the customer base analyzed.
- The base is split almost evenly by gender (54.6% male, 45.4% female).
- **France holds 50.1%** of customers, with Germany (25.1%) and Spain (24.8%) splitting the rest.

### 2. Retention Rate: 79.62% | Retained Customers: 7,962
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/Retained_customers.png" alt="Bank Loan KPI Summary" width="180">
</p>

**What it means:** The share of customers who stayed with the bank.
- About **4 in 5 customers stay**, which is a decent base but leaves clear room to improve.
- Retained customers are younger on average (**37.4 years**) than churned customers (**44.8 years**).
- For Create Bar Visual Use This Formula Used `REPT("█",ROUND(C4*20,0)) & REPT("░",20-ROUND(C4*20,0))`

### 3. Churn Rate: 20.38% | Churned Customers: 2,038
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/Churned_customers.png" alt="Bank Loan KPI Summary" width="180">
</p>

**What it means:** The share of customers who left. This is the central KPI of the project.
- **1 in 5 customers has left.**
- For Create This Visual Formula Used `REPT("█",ROUND(E4*20,0)) & REPT("░",20-ROUND(E4*20,0))`
- Churn is not spread evenly. A handful of segments account for most of it:
  - **Germany** has 25% of customers but **40% of churners**.
  - **Women** are 45% of customers but **56% of churners**.
  - **Customers aged 40 to 59** are 35% of customers but **63% of churners**.
  - **Inactive members** are 48% of customers but **64% of churners**.

### 4. Average Satisfaction Score: 3.01 out of 5
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/Avg_satisfaction.png" alt="Bank Loan KPI Summary" width="180">
</p>

**What it means:** The average survey rating given by customers.
- A middle-of-the-road score of 3.01 suggests customers are neither delighted nor unhappy.
- For Create This Visual Formula Used `REPT("★", INT(F4)) & IF(F4-INT(F4)>=0.5,"⯨","") & REPT("☆", 5 - INT(F4) - IF(F4-INT(F4)>=0.5,1,0))`
- **Surprisingly, satisfaction does not predict churn.** Churn sits at about 20% for every score from 1 to 5 (19.6% to 21.8%), and customers who rated 5 leave as often as those who rated 1.
- This means the current survey is **not capturing what actually drives people away.**

### 5. Average Tenure: 5.01 years

**What it means:** How long customers have been with the bank.
- Churn is highest in a customer's first two years (about **22 to 23%**) and lowest at 7 years (about **17%**), but it moves between roughly 17% and 23% with no clear trend.
- Tenure alone is not a strong churn signal.

### 6. Average Age: 38.92 years | Churn by Age
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_by%20age.png" alt="Bank Loan KPI Summary" width="250">
</p>

**What it means:** The typical customer is in their late 30s, but the customers who leave are older.
- **Age is one of the strongest churn drivers.** The workbook's age vs. churn rate correlation is **+49.98%**, meaning churn rate rises as age rises.
- By age group: **Old (50 to 69) churn at 49.76%**, versus **22.61% for Middle-Age** and just **7.88% for Young** customers.
- Customers aged **50 to 59 have the highest churn of any age band, at about 56%.**
- *Very Old (70+) churn is low (9.93%) but this group has only 151 customers, so treat it with caution.*
<p align="left">
<img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_by%20age_chart.png" alt="Bank Loan KPI Summary" width="250">
</p>

### 7. Churn by Gender: Female 25.07% | Male 16.47%
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_gender.png" alt="Bank Loan KPI Summary" width="360">
</p>

**What it means:** Women leave at **1.5 times** the rate of men, a gap of **8.6 percentage points**.
- The gap appears in **every country**, so it is not explained by geography alone.
 <p align="left">
<img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_gender_chart.png" alt="Bank Loan KPI Summary" width="200">
</p> 

### 8. Churn by Location: Germany 32.44% | Spain 16.67% | France 16.17%
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_location.png" alt="Bank Loan KPI Summary" width="380">
</p>

**What it means:** German customers churn at **twice** the rate of French and Spanish customers.
- Germany also has the **highest average balance (about $119.7K vs. about $62K in France and Spain)**, so the customers leaving there carry more money.
- **German women are the highest-risk country and gender combination, at 37.6% churn.**
  <p align="center">
<img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_location_chart.png" alt="Bank Loan KPI Summary" width="350">
</p> 

### 9. Average Balance: Churned $91,109 vs. Retained $72,743
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/avg_balanced_churn.png" alt="Bank Loan KPI Summary" width="380">
</p>

**What it means:** Customers who leave hold **25% more money** than those who stay.
- Churned customers held about **$185.7M**, or **24.3% of all balances**, so the financial impact of churn is bigger than the 20.38% headcount suggests.
- Customers with a zero balance churn less (13.8%) than customers with a balance (24.1%).
  <p align="center">
<img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/balanced_churn_chart.png" alt="Bank Loan KPI Summary" width="205">
</p> 

### 10. Churn by Number of Products
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_product.png" alt="Bank Loan KPI Summary" width="380">
</p>

| Products held | Customers | Churn rate |
|---|---|---|
| 1 | 5,084 | 27.71% |
| **2** | **4,590** | **7.60%** |
| 3 | 266 | 82.71% |
| 4 | 60 | 100% |

- **Holding exactly 2 products is the "sweet spot"**, with by far the lowest churn.
- Customers with 3 or more products are only 3.3% of the base, but **86% of them leave**. This may point to a product fit, pricing, or service problem for bundled customers.
  <p align="center">
<img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_product_chart.png" alt="Bank Loan KPI Summary" width="350">
</p> 

### 11. Churn by Activity Status
- **Inactive members churn at 26.87%** versus **14.27% for active members**, almost double.
- Among German customers, inactive members churn at **41%**.

### 12. Churn by Complaints: 99.51% vs. 0.05%
<p align="left">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_complain.png" alt="Bank Loan KPI Summary" width="290">
</p>

- Of the **2,044 customers who complained, 2,034 (99.5%) left**. Of the 7,956 who did not complain, only **4** left.
- **Complaints are the strongest signal in the dataset.**
- ⚠️ **A caution:** A link this close to 100% suggests the complaint may have been recorded *at or after* the customer left. Before using complaints to predict churn, confirm when complaints are logged relative to exit.
  <p align="center">
<img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/churn_complain_chart.png" alt="Bank Loan KPI Summary" width="270">
</p> 

### 13. Credit Score, Card Type, and Salary
<p align="left">
<img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/credit_score_churn_chart.png" alt="Bank Loan KPI Summary" width="270">
</p> 

- **Credit score:** The workbook shows a **−44.48%** correlation between credit score and churn rate. However, this correlates the churn rate for each individual score, and many scores have very few customers. Churn is almost flat across credit score bands (**18.6% to 22.0%**), so credit score is a **weak** churn driver at the customer level.
- **Card type:** Churn is similar across all cards: Diamond 21.78%, Platinum 20.36%, Silver 20.11%, Gold 19.26%.
- **Estimated salary** and **having a credit card** show almost no difference between churned and retained customers.

---

## 🧩 Challenges I Faced
 
- **A misleading correlation:** The credit score vs. churn rate correlation (−44.48%) looked strong, but many scores have very few customers. Checking churn by credit score band showed the real effect is weak.
- **Complaints almost perfectly matched churn:** 99.5% of complainers left, which suggests a timing issue in the data. I flagged it instead of treating complaints as a safe predictor.
- **Small segments:** Groups such as Very Old customers (151) and customers with 4 products (60) can swing the percentages, so I read them with caution.
- **Making KPIs respond to slicers:** I built DAX measures in the Data Model so the retention and churn KPIs update with every filter.

---

## 🎯 Key Insights

1. **One in five customers (20.38%) has left**, and churn is concentrated in specific groups.
2. **Complaints are the clearest warning sign.** 99.5% of customers who complained left, which makes complaint handling the most important retention lever, subject to confirming the timing of the data.
3. **Germany is the biggest hotspot.** Churn is 32.44%, twice the rate in France or Spain, and German customers hold the largest balances.
4. **Women churn more than men** (25.07% vs. 16.47%) in every country.
5. **Older customers leave the most.** Customers aged 50 to 59 churn at about 56%, and the "Old" group at 49.76%.
6. **Two products is the sweet spot.** Churn is 7.6% for 2 products, 27.7% for 1 product, and above 80% for 3 or more.
7. **Inactive members are at high risk,** churning at nearly double the rate of active members.
8. **Churn costs more than its headcount.** Churned customers hold higher balances and took about **$185.7M (24.3%)** of total balances with them.
9. **Satisfaction scores do not predict churn.** Churn is about 20% at every rating, so the survey is missing the real reasons customers leave.

---

## ✅ Recommendations to Improve

1. **Build a complaint fast-track.** Resolve complaints within a set time, assign an owner, and follow up after resolution. First, confirm when complaints are logged relative to exit, to make sure they can be used as an early warning.
2. **Launch a Germany retention program.** Investigate local competition, fees, and service quality, and give high-balance German customers a dedicated relationship manager or loyalty offer.
3. **Re-engage inactive members.** Use reminders, rewards for account activity, and personalized offers to turn inactive customers into active ones.
4. **Create offers for the 40 to 59 age group,** such as retirement planning, savings, and wealth products, with proactive outreach for customers aged 50 to 59.
5. **Investigate why women churn more.** Review product fit, service experience, and channel preferences, and fix root causes instead of simply targeting by gender.
6. **Guide customers toward a 2-product relationship.** Encourage single-product customers to add a second product, and review pricing and service for customers with 3 or more products.
7. **Protect high-balance customers.** Set up alerts when a high-balance customer's activity or balance drops, and prioritize them for personal outreach.

---

## 🏁 Conclusion

The bank keeps about **80% of its customers**, but the **20.38% who leave are not random**. They are more likely to be **older, female, based in Germany, inactive, holding a single product, or holding 3 or more products**, and they take **more money** with them than the customers who stay. Complaints stand out as the strongest signal, while satisfaction score, card type, and credit score barely separate leavers from stayers.

By targeting the high-risk groups (German customers, ages 50 to 59, inactive members, and complainants) and rethinking how satisfaction is measured, the bank can focus its retention spending where it will have the biggest effect. The interactive dashboard makes it easy to monitor these segments as new data arrives.

---

## ⬇️ How to Download and Use Project

### Requirements
- **Microsoft Excel for desktop** (Excel 2016 or later, or Microsoft 365). **Excel for Windows is recommended**, because the Data Model, Power Pivot, and map chart features work best there.
- ⚠️ Excel Online, Google Sheets, and LibreOffice may not display the map chart, slicers, or Data Model measures correctly.

### Steps
1. **Download the project**
2. **Open** `Bank_Churn_Analysis.xlsx` in Excel. If prompted, click **Enable Editing**.
3. **Explore the dashboards**
   - Start on the **Dashboard** sheet for the headline KPIs and churn by gender, country, age, credit score, balance, and complaints.
   - Open the **Others** sheet for churn by products, tenure, satisfaction, and card type.
4. **Filter interactively.** Use the **Gender, Geography, Age Group, and Complained** slicers to explore segments. Hold `Ctrl` to select multiple values, and click the clear-filter icon to reset.
5. **Inspect the logic.**
   - **`Analysis` sheet:** pivot tables, correlation formulas, and chart sources.
   - **`Customer_Churn_Records` sheet:** the raw data and calculated columns.
   - **Power Pivot:** go to **Data → Manage Data Model** to see the DAX measures.
6. **Refresh with new data.** Update the raw data table, then go to **Data → Refresh All**.

### Repository structure
```
├── images/                    # Dashboard screenshots
├── Bank_Churn_Analysis.xlsx   # Dataset, data model, pivot tables, and dashboards
└── README.md                  # Project documentation
```

---

## 👋 About Me

Hi, I'm **Iqbal Danish**, an aspiring **Data Analyst** passionate about turning raw data into clear, decision-ready insights.

- 🎓 **Background:** Currently pursuing a Bachelor of Business Administration (BBA)
- 🛠️ **Skills:** Excel, Statistics, Power BI, Python, SQL, and Interactive Dashboard Creation
- 💼 **Interests:** Data Analytics, Business Intelligence, Data Storytelling, and Retail/E-commerce Operations
- 🎯 **Currently:** Looking for a **Data Analyst** role.

**Let's connect**

- 💼 LinkedIn: _[your-linkedin-url]_
- 🐙 GitHub: _[your-github-url]_
- 📧 Email: _[your-email]_

⭐ *If you found this project helpful, please consider giving the repository a star!*
