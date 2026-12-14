# Phase 1 – Generative-AI Prompt & Data Dictionary (Q1)

## 1. Prompt used to design the datasets
```
Act as a data architect for a mid-sized Indian bank. Design FOUR fictional (synthetic) datasets for a
loan-risk analytics project: Customer_Details (500), Loan_Applications (700), Repayment_History (3000),
Branch_Details (20). For each give: field name, data type, allowed values/ranges, and relationships.
Rules: (1) all names, IDs and amounts must be invented - no real people, accounts or bank data;
(2) IDs must be unique and fixed-width (C0001, L0001, R00001, B01); (3) every Loan.Customer_ID must exist in
Customer_Details, every Repayment.Loan_ID in Loan_Applications, every Branch_ID in Branch_Details;
(4) amounts in INR with realistic ranges per loan type (Personal / Home / Vehicle); (5) EMI must follow the
standard EMI formula; (6) repayments only exist for Approved loans; (7) suggest a controlled list of
data-quality problems to inject (missing values, duplicates, mixed date formats, inconsistent labels,
unusual numbers) and where each could distort reporting.
Return a data dictionary table and a Python generation plan.
```
The AI output was inspected and adjusted by hand (value ranges, behaviour profiles, the as-of date) before coding.

## 2. Data dictionary
**Customer_Details** (PK `Customer_ID`, FK `Branch_ID`)

| Field | Type | Allowed values / rule |
|---|---|---|
| Customer_ID | Text | `C0001`–`C0500`, unique |
| Customer_Name | Text | Synthetic first + last name |
| Age | Integer | 18–75 |
| Employment_Type | Text | Salaried, Self-Employed, Business Owner, Retired |
| Monthly_Income | Integer (INR) | Salaried 18k–250k, Self-Employed 20k–300k, Business 40k–450k, Retired 12k–90k |
| City | Text | Hyderabad, Bengaluru, Chennai, Mumbai, Pune, Ahmedabad, Delhi, Jaipur, Lucknow, Kolkata |
| Branch_ID | Text (FK) | A branch located in the customer's city |

**Loan_Applications** (PK `Loan_ID`, FK `Customer_ID`, `Branch_ID`)

| Field | Type | Allowed values / rule |
|---|---|---|
| Loan_ID | Text | `L0001`–`L0700`, unique, numbered in application-date order |
| Customer_ID | Text (FK) | Must exist in Customer_Details (a customer can have 0, 1 or many loans) |
| Loan_Type | Text | Personal (50k–15 lakh), Vehicle (3–25 lakh), Home (15 lakh–1.5 crore) |
| Loan_Amount | Integer (INR) | Within the product range above |
| Interest_Rate | Decimal (% p.a.) | Personal 10.5–16, Vehicle 8.5–12, Home 8–9.75 |
| Loan_Tenure_Months | Integer | Personal 12–60, Vehicle 24–84, Home 120–300 |
| EMI_Amount | Decimal | `P·r / (1-(1+r)^-n)`, r = rate/12 |
| Application_Date | Date | 2023-01 to 2025-12 |
| Loan_Status | Text | Approved (~70%), Rejected (~15%), Pending (~15%) |
| Branch_ID | Text (FK) | The customer's home branch |

**Repayment_History** (PK `Repayment_ID`, FK `Loan_ID`) – rolling extract of recent EMIs of **Approved** loans only

| Field | Type | Allowed values / rule |
|---|---|---|
| Repayment_ID | Text | `R00001`…, unique |
| Loan_ID | Text (FK) | Approved loan |
| Due_Date | Date | Monthly, one EMI per month, up to Jan-2026 (next month = "Pending") |
| Payment_Date | Date | Blank when unpaid |
| Amount_Due | Decimal | = the loan's EMI_Amount |
| Amount_Paid | Decimal | 0, partial (30–90% of EMI) or full EMI |
| Payment_Status | Text | Source labels: Paid, Late, Partial, Missed, Pending |

**Branch_Details** (PK `Branch_ID`): `Branch_ID` (`B01`–`B20`), `Branch_Name` (fictional "<City> Central/Riverside"), `City`, `Region` (North/South/East/West).

## 3. Keeping the data fictional
* Names are random combinations of common first/last names → they do not refer to real people; no phone, PAN, Aadhaar, account numbers or addresses exist.
* Branch names are invented; amounts, dates and behaviours come from a seeded random generator.
* No API keys or credentials are used or stored (see `.gitignore`).

## 4. Keeping IDs unique & linkable
* IDs are generated from a running counter (`C%04d`, `L%04d`, `R%05d`, `B%02d`) – never random – so they cannot collide.
* Children are built **from** parents (loans pick existing customers, repayments pick approved loans, branches come from the customer's city), so every foreign key is valid by construction.
* `validate_clean()` in the generator asserts uniqueness and referential integrity **before** any issues are injected; the injected issues are the only things that break these rules.
