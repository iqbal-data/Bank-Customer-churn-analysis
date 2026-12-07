# 🏦 Bank Customer Churn Analysis | Excel Dashboard

<p>
  <img src="https://img.shields.io/badge/Tool-Microsoft%20Excel-217346?style=flat-square&labelColor=555555" />
  <img src="https://img.shields.io/badge/Focus-Customer%20Churn%20%26%20Retention-2563EB?style=flat-square&labelColor=555555" />
  <img src="https://img.shields.io/badge/Records-10%2C000%20customers-0EA5E9?style=flat-square&labelColor=555555" />
</p>

> An end-to-end Excel analysis of 10,000 bank customers to find **who is leaving, why, and what the bank can do about it**.
<p align="center">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/Churn_Dashboard.png" width="500">
  <img src="https://github.com/iqbal-data/Bank-Customer-churn-analysis/blob/main/Images/Churn_Others.png" width="500">
</p>

---

## 📌 Introduction

Customer churn is expensive: winning a new customer costs far more than keeping an existing one. This project analyses a retail-bank customer dataset to measure churn, break it down by demographics, products, and behaviour, and turn the results into practical retention actions.

The analysis is built entirely in **Microsoft Excel** and ends in an interactive dashboard with KPI cards, charts, and slicers.

---

## 📂 Dataset File

- **File:** `Customer_Churn_Records` sheet inside [`bank_churn_Analysiss.xlsx`](./bank_churn_Analysiss.xlsx)
- **Size:** 10,000 rows × 20 columns
- **Quality check:** no missing values and no duplicate rows
- **Source:** *(add the link here, e.g. Kaggle "Bank Customer Churn" dataset)*

---

## ❓ Questions To Solve

1. What percentage of customers churn, and how many are retained?
2. Which customer groups (age, gender, country) churn the most?
3. Do product count, balance, tenure, satisfaction, or card type influence churn?
4. What role do complaints play in customer exit?
5. What should the bank do to reduce churn?

---

## 🛠️ Skills & Tools Used

| Category | Details |
|---|---|
| **Tool** | Microsoft Excel |
| **Data Modelling** | Excel Data Model with calculated measures (Churn Rate, Total Customers) |
| **Analysis** | PivotTables, calculated fields, age-group segmentation |
| **Statistics** | Correlation (`CORREL`) |
| **GETPIVOTDATA** | retrieving summary measures from PivotTable/Data Model outputs |
| **Excel formulas:** | `IF`, `SWITCH`, `CORREL`, `REPT`, `ROUND`, `INT`, `XLOOKUP`, `CONCAT`, `INDEX`,`GETPIVOTDATA`, `INDEX/MATCH`, `XLOOKUP` and `MATCH` |
| **Visualisation** | PivotCharts, KPI cards, slicers, interactive dashboard |
| **Skills** | Data cleaning, KPI design, segmentation, insight storytelling |

---

## 🗃️ Dataset Contains

| Column | Description |
|---|---|
| `CustomerId`, `Surname` | Customer identifiers |
| `CreditScore` | Customer credit score |
| `Geography` | Country: France, Germany, Spain |
| `Gender` | Male / Female |
| `Age` | Customer age (18–92) |
| `Tenure` | Years with the bank (0–10) |
| `Balance` | Account balance |
| `NumOfProducts` | Number of bank products held (1–4) |
| `HasCrCard` | Has a credit card (1/0) |
| `IsActiveMember` | Active member (1/0) |
| `EstimatedSalary` | Estimated annual salary |
| `Exited` / `Churned` | Churn flag as 1/0 and Yes/No (**target**) |
| `Complain` / `Complained` | Complaint flag as 1/0 and Yes/No |
| `Satisfaction Score` | Customer rating, 1–5 |
| `Card Type` | Diamond, Gold, Platinum, Silver |
| `Point Earned` | Reward points earned |
| `age group` | Derived band: Young (18–34), Middle-Age (35–49), Old (50–69), Very Old (70+) |

---

## 📊 KPI Headline

| KPI | Value |
|---|---|
| **Total Customers** | 10,000 |
| **Retained Customers** | 7,962 |
| **Retention Rate** | 79.62% |
| **Churned Customers** | 2,038 |
| **Churn Rate** | **20.38%** |
| **Avg Satisfaction Score** | 3.01 / 5 |
| **Avg Tenure** | 5.01 years |
| **Avg Age** | 38.9 years |

---

## 🔍 Analysis

1. **Data preparation:** checked for nulls and duplicates, created the `age group` column, and loaded the data as an Excel Table / Data Model.
2. **KPI build:** calculated totals, retention, churn rate, and averages with measures and formulas.
3. **Segmentation:** built PivotTables for churn by age, age group, country, gender, products, tenure, satisfaction, card type, complaints, and activity status.
4. **Correlation:** tested how strongly age and tenure move with churn rate.
5. **Dashboard:** combined KPI cards, charts, and slicers so stakeholders can filter and explore.

---

## 📈 Every KPI in Depth & Insights

### 1. Churn & Retention Rate
- **20.38%** of customers left, which is roughly **1 in 5**.
- Retention sits at 79.62%, so there is a lot of room for improvement.

### 2. Churn by Age
| Age Group | Range | Churn Rate |
|---|---|---|
| Young | 18–34 | 7.9% |
| Middle-Age | 35–49 | 22.6% |
| **Old** | **50–69** | **49.8%** |
| Very Old | 70+ | 9.9% |

- Churn climbs steeply with age, peaking among customers aged **50–69**, where **about half leave**.
- Age and age-level churn rate show a correlation of **0.50**, a moderate positive relationship.
- Customers 70+ churn much less, though this group is small (151 customers).

### 3. Churn by Geography
| Country | Customers | Churned | Churn Rate |
|---|---|---|---|
| **Germany** | 2,509 | 814 | **32.4%** |
| Spain | 2,477 | 413 | 16.7% |
| France | 5,014 | 811 | 16.2% |

- Germany churns about **twice as fast** as France and Spain.
- Germany has only a quarter of customers but accounts for **~40% of all churn** (814 of 2,038).
- German customers also hold much higher average balances (~€119.7K vs ~€62K elsewhere), so those losses carry more value.

### 4. Churn by Gender
- **Female: 25.1%** vs **Male: 16.5%**
- Women churn about **1.5×** more than men.

### 5. Average Balance: Churned vs Retained
- Churned customers: **91,109**
- Retained customers: **72,743**
- Departing customers hold **~25% higher balances**, meaning the bank loses more money per churned customer.

### 6. Churn by Number of Products
| Products | Customers | Churn Rate |
|---|---|---|
| 1 | 5,084 | 27.7% |
| **2** | 4,590 | **7.6%** |
| 3 | 266 | 82.7% |
| 4 | 60 | 100% |

- **Two products is the sweet spot**, with the lowest churn of any group.
- Customers with 3–4 products almost always leave. This is a small group (326 customers), but it points to a product, pricing, or service problem worth investigating.

### 7. Churn by Tenure
- Churn is fairly flat across tenure (about 17–23% for every year from 0 to 10).
- Tenure is **not a strong driver** of churn, so loyalty length alone does not protect against exit.

### 8. Churn by Satisfaction Score
- Churn is about **20% at every score from 1 to 5**.
- The satisfaction score **does not predict churn** here, which suggests the survey may not be capturing what actually drives people away.

### 9. Churn by Card Type
- Diamond 21.8%, Platinum 20.4%, Silver 20.1%, Gold 19.3%.
- Card type has **little influence** on churn.

### 10. Churn by Complaints
| Complained? | Customers | Churn Rate |
|---|---|---|
| No | 7,956 | 0.05% |
| Yes | 2,044 | 99.5% |

- Almost every customer who complained left, and almost nobody who didn't complain did.

> ⚠️ **Analyst note:** A relationship this perfect (2,034 of 2,044 complainers churned) is unusual in real banking data. It may mean the complaint flag was recorded *after* the customer decided to leave (data leakage). So it is better read as a **warning signal or outcome marker** than as a pure cause. Treat it with caution if you build a predictive model on this data.

### 11. Churn by Activity Status
- Inactive members: **26.9%** churn vs active members: **14.3%**
- Inactive customers are almost **twice as likely** to leave.

---

## 💡 Key Insights

1. **Overall churn is 20.4%**, about 2,038 customers lost.
2. **Age is the strongest demographic driver:** half of customers aged 50–69 leave.
3. **Germany is the problem market:** 32.4% churn and ~40% of all lost customers.
4. **Women churn more than men** (25.1% vs 16.5%).
5. **Customers with two products are the most loyal** (7.6% churn), while 3–4 product holders almost always leave.
6. **Higher-balance customers are leaving,** so the financial impact is larger than the headline rate suggests.
7. **Inactive members churn nearly twice as much** as active ones.
8. **Complaints align almost perfectly with churn,** pointing to weak complaint resolution (or a data-timing issue).
9. **Tenure, satisfaction score, and card type have little effect.**

---

## ✅ Recommendations to Improve

1. **Run a 50–69 age retention programme:** dedicated relationship managers, senior-friendly digital and branch support, and tailored offers.
2. **Launch a Germany deep-dive:** investigate pricing, competitor offers, and service quality, then run a targeted win-back campaign.
3. **Cross-sell the second product:** nudge single-product customers toward a second product (e.g. savings, card, or insurance), since two-product customers churn least.
4. **Review the 3–4 product bundles:** audit fees, complexity, and service for these customers to find out why almost all of them leave.
5. **Fix complaint handling:** set a fast-response SLA, escalate every complaint, and follow up after resolution.
6. **Re-activate inactive members:** trigger alerts, rewards, or outreach when customers stop using their accounts.
7. **Protect high-balance customers:** create an early-warning list of high-balance customers with risk factors (age 50+, Germany, inactive, complaint raised).
8. **Rethink the satisfaction survey:** use more specific questions and measure at key moments, because the current score does not predict churn.
9. **Look into female customer needs:** gather feedback to understand the higher churn and adapt products or communication.

---

## 🏁 Conclusion

The bank loses **about 1 in 5 customers**, but churn is far from random. It concentrates among **older customers (50–69), customers in Germany, women, inactive members, single-product customers, and people who raise complaints.** Meanwhile, tenure, satisfaction score, and card type barely matter.

Focusing retention effort on the high-risk groups above, especially for high-balance customers, can protect meaningful revenue. A natural next step is a **predictive churn model** (logistic regression or a tree-based model) that scores each customer's risk, taking care over the complaint variable noted above.

---

## ⬇️ How to Download and Use the Project

1. **Clone or download the repository**
   ```bash
   git clone https://github.com/<your-username>/<your-repo-name>.git
   ```
   Or click **Code → Download ZIP** on GitHub and extract it.
2. **Open the workbook** `bank_churn_Analysiss.xlsx` in **Microsoft Excel** (2016 or later recommended; Microsoft 365 for best results).
3. **Enable editing** if Excel opens the file in Protected View.
4. **Explore the sheets:**
   - `Dashboard`: the interactive summary with slicers
   - `Analysis`: KPIs and PivotTables behind each chart
   - `Customer_Churn_Records`: the raw dataset
5. **Refresh the data (optional):** after changing the raw data, go to **Data → Refresh All**.

> 💡 Some features (Data Model measures, slicers, `XLOOKUP`) need desktop Excel and may not display correctly in Google Sheets or older Excel versions.

---

## 👤 About Me

Hi, I'm **[Your Name]**, an aspiring **Data Analyst** who enjoys turning raw data into clear, decision-ready insights. I work with **Excel, SQL, Python, and Power BI** *(edit to match your skills)* and love building dashboards that tell a story.

- 📧 Email: [your.email@example.com]
- 💼 LinkedIn: [linkedin.com/in/your-profile]
- 🌐 Portfolio: [your-portfolio-link]
- 🐙 GitHub: [github.com/your-username]

⭐ *If you found this project useful, please consider giving it a star!*
