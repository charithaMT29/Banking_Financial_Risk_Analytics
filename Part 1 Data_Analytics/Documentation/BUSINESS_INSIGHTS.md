# Business Insights – Banking Risk Analysis

**Data source:** `Banking_Risk_Analysis_Cleaned.xlsx` (cleaned data)
**Reporting date:** 31-12-2025
**Scope:** 500 customers · 700 loan applications · 3,000 repayment records · 20 branches in 10 cities

> "Due" repayments are instalments whose due date is on or before the reporting date: 2,546 of the 3,000 records. The other 454 are **Pending**, meaning they fall due after the reporting date. Payment-behaviour rates below use only due repayments, so future instalments do not distort them.

---

## 1. Executive Summary

| KPI | Value |
|---|---|
| Total loan applications | 700 |
| Total amount applied for | ₹93.64 Cr |
| Average loan size | ₹13.38 L |
| Approval rate | 67.7% (474 approved / 106 rejected / 120 pending) |
| Collection rate on due instalments | **91.9%** |
| Shortfall on due instalments | ₹58.4 L |
| Due instalments paid on time | 77.7% |
| Due instalments late / missed / partial | 12.5% / 7.7% / 2.2% |
| Loans with at least 1 missed EMI | 106 of 474 (22.4%) |
| Loans with 2 or more missed EMIs | 45 (9.5%) |

**Headline:** Repayment performance is broadly healthy, with over 9 of every 10 rupees due collected. The main risk is in **credit approval**. Approval decisions show no link to the customer's ability to repay: 30 approved loans have an EMI larger than the customer's monthly income.

---

## 2. Key Insights

### 2.1 Approval decisions ignore affordability
EMI-to-income ratio (EMI ÷ Monthly_Income) is the standard affordability test. In this data, approval rates are almost identical at every ratio level:

| EMI-to-income ratio | Approved | Rejected |
|---|---|---|
| ≤ 30% | 67.5% | 15.0% |
| 30–50% | 67.1% | 15.5% |
| 50–100% | 69.2% | 14.4% |
| > 100% | 65.2% | 17.4% |

- **169 approved loans (36%)** have an EMI above 50% of monthly income.
- **30 approved loans (₹3.34 Cr)** have an EMI larger than the customer's entire monthly income.

**Implication:** Either the approval process does not use income, or income data is not captured correctly at application. Either way, this is the biggest control gap in the data.

### 2.2 Overdue risk is concentrated in a small group of loans
- Of the 3,000 repayment records, 92 are in the **Critical** risk category (more than 60 days overdue). Together they carry **₹22.4 L** outstanding.
- 45 loans have missed 2 or more EMIs. These are the most likely future defaults and should be the first list handed to collections.
- Missed instalments make up only 7.7% of due records but hold **₹52 L** outstanding, which is most of the total shortfall.

### 2.3 Vehicle and Personal loans carry more risk than Home loans
| Loan type | Due instalments | Problem rate (late + missed + partial) | Missed rate |
|---|---|---|---|
| Home | 456 | **17.1%** | 3.3% |
| Personal | 1,137 | 23.0% | 8.3% |
| Vehicle | 953 | **24.0%** | **9.2%** |

Home loans have a missed rate roughly a third of the other two types, although they are the largest loans (₹53.8 Cr of the ₹93.6 Cr book). Personal loans have the highest rejection rate (18.6%). This suggests underwriting is already somewhat stricter for them, but not strict enough.

### 2.4 Self-employed borrowers are the riskiest segment
| Employment type | Problem rate | Missed rate |
|---|---|---|
| Salaried | 20.3% | 6.8% |
| Business Owner | 21.8% | 6.7% |
| Retired | 22.0% | 6.9% |
| **Self-Employed** | **27.8%** | **11.3%** |

Self-employed customers miss EMIs at about 1.7× the rate of salaried customers. Even so, they are approved more often (71.3%) than salaried applicants (65.0%). Approval policy currently runs opposite to the risk.

### 2.5 Branch performance varies more than 2×
| Best branches | Problem rate | Worst branches | Problem rate |
|---|---|---|---|
| Hyderabad Riverside | 12.5% | Lucknow Central | **31.3%** |
| Bengaluru Riverside | 12.6% | Mumbai Riverside | 28.8% |
| Kolkata Riverside | 13.6% | Chennai Central | 28.7% |

By region, **North** has the highest problem rate (24.5%) and the largest outstanding amount (₹22.8 L). **South** performs best (19.8%).

### 2.6 Younger borrowers are slightly riskier
The problem rate falls steadily with age, from 24.2% for ages 18–30 to 21.2% for ages 60 and over. The effect is mild and should be used as a supporting factor only, not a decision rule.

### 2.7 The business is growing
Applications rose from 192 (2023) to 205 (2024) to **303 (2025)**, a 48% increase year on year. Faster growth with weak affordability checks (see 2.1) increases future credit risk.

### 2.8 Data quality is itself a risk
The raw file needed **481 corrections**. These included duplicate customers, IDs that broke links between tables, loan amounts of 0 or negative values, incomes of ₹99,99,999, and dates in 3 formats. Errors like these at the source can lead to wrong approvals and wrong collection calls.

---

## 3. Recommendations

| # | Recommendation | Addresses | Priority |
|---|---|---|---|
| 1 | Add a hard EMI-to-income limit (e.g. ≤ 50%) to approval, with manual review above 40% | 2.1 | High |
| 2 | Start early collections on the 45 loans with 2+ missed EMIs and the 92 Critical instalments | 2.2 | High |
| 3 | Require 12–24 months of bank statements and ITR for self-employed applicants, or apply a pricing premium | 2.4 | High |
| 4 | Review underwriting and collection practices at Lucknow Central, Mumbai Riverside and Chennai Central, using the Riverside branches in Hyderabad, Bengaluru and Kolkata as benchmarks | 2.5 | Medium |
| 5 | Tighten Vehicle and Personal loan criteria, e.g. require a higher down payment for Vehicle loans | 2.3 | Medium |
| 6 | Add validation at data entry: ID formats, dropdowns for categories, date pickers, and range checks on age and income | 2.8 | Medium |
| 7 | Track these KPIs monthly: collection rate on due instalments, missed rate, Critical count, and approval rate by EMI-to-income band | All | Ongoing |

---

## 4. Caveats
- The workbook's Repayment Analysis sheet shows a **78.1%** collection rate. That figure divides by all amounts due, including the 454 Pending instalments that are not yet due. The **91.9%** figure above uses only due instalments and is the better measure of performance.
- Some missing or invalid values were imputed during cleaning: Age (median 43) and Monthly_Income (median ₹58,000) for about 35 customers. These customers' EMI-to-income ratios are approximate.
- Repayment data covers only July–December 2025, about six months. Long-term default rates cannot yet be measured.
- 8 repayments are marked as paid but have no payment date. Their risk category is "Review Date".
