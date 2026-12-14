# Phase 2 – Data-Cleaning Log, Rules & Excel Steps (Q4–Q8)

Source: `Excel/Banking_Risk_Analysis_Raw.xlsx` → Result: `Excel/Banking_Risk_Analysis_Final.xlsx`
(same workbook structure; the cleaning is reproducible with `Python/build_final_workbook.py`; every calculated column is a live Excel formula).
The full counts are also inside the final workbook on the **Cleaning_Log** sheet, with live integrity checks that must show 0.

| Row counts | Raw | Final |
|---|---|---|
| Customer_Details | 512 | 500 |
| Loan_Applications | 704 | 700 |
| Repayment_History | 3,005 | 3,000 |
| Branch_Details | 20 | 20 |

## Cleaning steps and the Excel way to do each
| Problem | Treatment | Excel equivalent |
|---|---|---|
| Duplicate Customer_ID (12) | One row per ID, most complete values kept | Data ▸ Remove Duplicates (sort so the fullest row is first) |
| Duplicate Loan_ID (4) / Repayment_ID (5) | Exact duplicates removed | Data ▸ Remove Duplicates |
| ID typos (`c0012`, ` C0012`, `C0O12`, `l0050 `) | Standardised to UPPER, no spaces, letter O → 0 | `=SUBSTITUTE(UPPER(TRIM(A2)),"O","0")` on the digit part |
| City / Employment spelling variants | Mapped to 10 cities / 4 types | `PROPER(TRIM())`, then Find & Replace (`Bangalore`→`Bengaluru`, `Hyd`→`Hyderabad`…) |
| Text dates in 3 formats (Loan 40, Due 25, Payment 25) | Converted to real dates (slash dates read as dd/mm/yyyy) | `DATEVALUE()` / Text to Columns ▸ Date (DMY) |
| Status labels (`apprvd`, `Declined`, `In Review`…) | Approved / Rejected / Pending | Find & Replace or `VLOOKUP` to a mapping table |
| Invalid Age (0, 5, 150, 999, –3) | Cleared (not guessed) → `Age_Group = Unknown` | Filter Age <18 or >75 → clear |
| Missing Age (10) | Left blank → `Unknown` | – |
| Unusual income (≤0 or >10 lakh) and missing income (19 total) | Median income of same Employment_Type (flagged in `Data_Note`) | `MEDIAN(IF(...))` or PivotTable median |
| Missing City (8) | Looked up from the customer's branch | `INDEX/MATCH` on Branch_Details |
| Missing Employment (9) / Name (5) | `Unknown` / `Name Not Provided` | Find blanks (Go To Special) |
| Unusual Loan_Amount (5: negative, 0, ×100) | Recovered from EMI, rate, tenure | `=ROUND(PV(rate/12,n,-EMI),-4)` |
| Missing Interest_Rate (8) | Back-solved from EMI | `=RATE(n,-EMI,P)*12` |
| Missing loan Branch_ID (6) | Customer's home branch | `INDEX/MATCH` |
| Amount_Due ≠ EMI (3, ×10) | Reset to loan EMI | `INDEX/MATCH` on Loan_Applications |
| Negative Amount_Paid (3) | Sign corrected (`ABS`) | `=ABS()` |
| Missing Amount_Paid with a payment date (6) | Assumed the full EMI was paid | `IF(F2="",E2,F2)` |
| Missing Payment_Date but money paid (8) | Assumed paid on the due date (overdue days 0) | `IF(D2="",C2,D2)` |
| Payment_Status spelling/blank (115) | Label replaced by a rule-based formula (below); the rule reproduces the source label in 100% of cases where a label existed | – |

## Calculated columns (all formulas)
**Customer_Details:** `Age_Group`, `Income_Segment` (thresholds in Assumptions), `Loan_Applications_Count`, `Multiple_Loans_Flag`
**Loan_Applications:** `Loan_Category`, `Application_Month`, `Customer_Loan_Count`, `Multiple_Loans_Flag`, `Repayment_Records`, `Total_Amount_Due`, `Total_Amount_Paid`, `Outstanding_Amount`, `Max_Overdue_Days`, `Overdue_Flag`, `Loan_Risk_Category`
**Repayment_History:** `Payment_Status`, `Overdue_Days`, `Outstanding_Amount`, `Late_Payment_Flag`, `Missed_Payment_Flag`, `Risk_Category`, `Risk_Rank` (VLOOKUP), `Needs_Review`, `Due_Month`
**Branch_Details:** `Customer_Count`, `Approved_Loan_Count`
Calculated-column headers are **light blue**; original columns are navy. The reporting date (31-Dec-2025) and thresholds live on the **Assumptions** sheet.

## Rules (documented conditions)
* **Payment_Status** – *Pending*: due date after reporting date · *Paid*: paid ≥ due · *Partially Paid*: 0 < paid < due · *Overdue*: nothing paid and due on/before reporting date.
* **Overdue_Days** – 0 if not yet due; if fully paid: Payment_Date – Due_Date (min 0); **if unpaid or part-paid: reporting date – Due_Date** (unpaid records keep ageing until the reporting date).
* **Outstanding_Amount** – Amount_Due – Amount_Paid for EMIs already due; not-yet-due EMIs are 0. Repayment_History is a rolling extract, so this is *unpaid EMIs in the extract*, not the full remaining loan balance.
* **Risk_Category** (IF/AND) – 0 days Low · 1–30 Medium · 31–60 High · >60 Critical. `Needs_Review` (IF/OR) = High or Critical.
* **Loan_Risk_Category** – uses the loan's *current* `Max_Overdue_Days` over its **unpaid** EMIs only (so a loan that paid late but is now up to date is not penalised). Non-approved loans = "Not Applicable".
* Conditional formatting: risk categories and payment status are colour-coded.

## Limitations of the simplified risk rules
Based only on overdue days (ignores amount, income, history); hard cut-offs (30 vs 31 days); a flag is **not** a credit score, default prediction or regulatory (NPA) class; late-but-paid EMIs still show Medium/High at EMI level; thresholds are training rules.

## Relationship checks (all pass – see Cleaning_Log)
Loans→Customers 0 orphans · Repayments→Loans 0 · Loans→Branches 0 · Customers→Branches 0 · duplicate IDs 0 · approved loans without repayment rows 0.
