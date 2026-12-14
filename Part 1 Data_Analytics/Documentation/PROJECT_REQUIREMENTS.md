# Project Requirements – Banking Risk Analysis

## 1. Background
The bank's lending data is spread across four tables: customers, loan applications, repayments and branches. It has quality problems, including duplicates, inconsistent text, mixed date formats, missing and impossible values, and broken links between tables. Management needs clean, trustworthy data and a view of credit and repayment risk.

## 2. Objectives
1. Clean and standardise all four tables without losing any traceability back to the raw data.
2. Validate data quality and the links between tables using formula-based checks.
3. Measure loan portfolio and repayment performance.
4. Classify repayment risk and identify high-risk segments, branches and loans.
5. Turn the findings into business recommendations.

## 3. Scope
| In scope | Out of scope |
|---|---|
| Customer, Loan, Repayment and Branch data | Credit bureau / external data |
| Data cleaning, validation and descriptive analysis | Predictive default modelling (ML) |
| Excel workbook, change log and documentation | Live database or dashboard deployment |

## 4. Stakeholders
| Role | Interest |
|---|---|
| Credit Risk Manager | Approval quality, risk segments |
| Collections Team | Overdue and critical accounts |
| Branch / Regional Heads | Branch performance |
| Data / MIS Team | Data quality rules |

## 5. Data Requirements

| Table | Primary key | Foreign keys | Expected rows |
|---|---|---|---|
| Customer_Details | Customer_ID | Branch_ID → Branch | 500 |
| Loan_Applications | Loan_ID | Customer_ID → Customer, Branch_ID → Branch | 700 |
| Repayment_History | Repayment_ID | Loan_ID → Loan | 3,000 |
| Branch_Details | Branch_ID | – | 20 |

## 6. Functional Requirements – Data Cleaning

| ID | Requirement |
|---|---|
| FR-01 | Keep the raw sheets unchanged. All cleaning happens in separate sheets. |
| FR-02 | Remove duplicate records. When duplicates differ, keep the most complete copy. |
| FR-03 | IDs must follow fixed formats with no spaces: `C####`, `L####`, `R#####`, `B##`. |
| FR-04 | Categorical fields must use only allowed values (Section 7). |
| FR-05 | All dates must be real Excel dates displayed as `dd-mm-yyyy`. |
| FR-06 | Missing values are filled by rule: lookup from a related table first, then calculation from related fields, then median for numbers, then a label for text. |
| FR-07 | Invalid values (out of range, negative, placeholders, decimal shifts) are corrected using the same order as FR-06. |
| FR-08 | A value that cannot be reliably determined (e.g. Payment_Date) stays blank and is flagged. |
| FR-09 | Every change is recorded in a Change Log: sheet, ID, column, original value, corrected value, issue, action. |
| FR-10 | Each cleaning sheet includes an issue log and before/after validation checks. |

## 7. Business Rules

| Field | Rule |
|---|---|
| Age | 18–100 |
| Monthly_Income | > 0 and < ₹10,00,000 |
| Employment_Type | Salaried, Self-Employed, Business Owner, Retired, Not Specified |
| City | Must equal the city of the customer's branch |
| Loan_Type | Personal, Vehicle, Home |
| Loan_Status | Approved, Rejected, Pending |
| Loan_Amount, Interest_Rate, Tenure | > 0 |
| EMI_Amount | Must equal `PMT(rate/1200, tenure, amount)` within ₹1 |
| Loan Branch_ID | Must equal the customer's Branch_ID |
| Amount_Due | Must equal the loan's EMI_Amount |
| Amount_Paid | ≥ 0 |
| Payment_Status | Paid (on or before due date) · Late (full payment after due date) · Partial · Missed (₹0 paid, past due) · Pending (due after the reporting date) |
| Reporting Date | 31-12-2025 (editable input) |

## 8. Functional Requirements – Analysis

| ID | Requirement |
|---|---|
| AR-01 | Loan KPIs: total count, total/average/highest amount, highest loan ID, approved/rejected/pending counts, approval rate, customers with multiple loans |
| AR-02 | Loan breakdown by type: count, total amount, average interest rate |
| AR-03 | Repayment KPIs: total due, paid, outstanding, collection %, count by status, outstanding overdue amount |
| AR-04 | Per repayment: Outstanding Amount, Overdue Days, Late Payment Flag, Risk Category |
| AR-05 | Risk categories: Low (0 days), Medium (1–30), High (31–60), Critical (over 60), Review Date (paid but no payment date) |
| AR-06 | Segment risk by loan type, employment type, region, branch, age band and EMI-to-income ratio |
| AR-07 | Document insights and recommendations in `BUSINESS_INSIGHTS.md` |

## 9. Non-Functional Requirements
- **Dynamic:** checks and KPIs use formulas, not typed-in values. Changing the reporting date updates the results.
- **Compatible:** use only Excel-2007-era functions; no XLOOKUP, FILTER or UNIQUE.
- **Zero formula errors** in the final workbook.
- **Readable:** consistent font, styled headers, frozen header rows, proper number and date formats.
- **Auditable:** every cleaned value can be traced through the Change Log.

## 10. Deliverables
1. `Banking_Risk_Analysis_Cleaned.xlsx`
2. `README.md`
3. `PROJECT_REQUIREMENTS.md`
4. `BUSINESS_INSIGHTS.md`

## 11. Acceptance Criteria
- [x] Row counts: 500 / 700 / 3,000 / 20
- [x] 0 duplicate IDs in every table
- [x] 0 blank required fields (except the 8 flagged Payment_Dates)
- [x] 0 values outside the business rules
- [x] 0 dates stored as text
- [x] 0 EMI mismatches
- [x] 0 broken links in all 4 relationship checks
- [x] All validation checks show PASS
- [x] 0 formula errors

## 12. Assumptions & Constraints
- The reporting date is set to 31-12-2025, the snapshot date of the data. The last payment was recorded on 31-12-2025, and Pending dues start on 01-01-2026.
- Median imputation of Age and Income is acceptable for the small number of affected records (under 7%).
- Missing names and employment types are labelled rather than guessed.
- Repayment history covers only July–December 2025.
