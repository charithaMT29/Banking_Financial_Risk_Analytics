# Phase 3 – Power BI Build Guide (Q9–Q13)

Use **`Excel/Banking_Risk_Analysis_Final.xlsx`** only (do not regenerate data). Close the file in Excel before refreshing Power BI.
Save the report as `PowerBI/Banking_Risk_Dashboard.pbix`.

## Step 1 – Import
1. Power BI Desktop ▸ **Get data ▸ Excel workbook** ▸ select the final file.
2. Tick the four tables **`tblCustomers`, `tblLoans`, `tblRepayments`, `tblBranches`** (or the sheets `Customer_Details`, `Loan_Applications`, `Repayment_History`, `Branch_Details`). Do not tick `Summary`, `Assumptions`, `Cleaning_Log`.
3. **Transform data** and rename the queries to `Customer_Details`, `Loan_Applications`, `Repayment_History`, `Branch_Details`. Check data types:

| Table | Set to **Date** | Set to **Whole number** | Set to **Decimal / Fixed decimal** |
|---|---|---|---|
| Customer_Details | – | Age, Monthly_Income, Loan_Applications_Count | – |
| Loan_Applications | Application_Date, Application_Month | Loan_Amount, Loan_Tenure_Months, Customer_Loan_Count, Repayment_Records, Max_Overdue_Days, Overdue_Flag | Interest_Rate, EMI_Amount, Total_Amount_Due, Total_Amount_Paid, Outstanding_Amount |
| Repayment_History | Due_Date, Payment_Date, Due_Month | Overdue_Days, Risk_Rank, Late_Payment_Flag, Missed_Payment_Flag | Amount_Due, Amount_Paid, Outstanding_Amount |
| Branch_Details | – | Customer_Count, Approved_Loan_Count | – |

4. **Close & Apply.**

## Step 2 – Model (Q9)
Model view ▸ create these relationships (drag the key column):

| From (one side) | To (many side) | Cardinality | Filter direction | Active |
|---|---|---|---|---|
| Customer_Details[Customer_ID] | Loan_Applications[Customer_ID] | One-to-many | Single | **Yes** |
| Loan_Applications[Loan_ID] | Repayment_History[Loan_ID] | One-to-many | Single | **Yes** |
| Branch_Details[Branch_ID] | Loan_Applications[Branch_ID] | One-to-many | Single | **Yes** |
| Branch_Details[Branch_ID] | Customer_Details[Branch_ID] | One-to-many | Single | **No (inactive)** |

* **Keys:** Customer_ID, Loan_ID, Repayment_ID, Branch_ID are unique in their own tables (primary keys); the same fields in other tables are foreign keys.
* **Why the 4th relationship is inactive:** Branch→Loans and Branch→Customers→Loans would give two filter paths from Branch to Loans (ambiguous, double filtering). Branch slicers therefore filter loans through the loan's own `Branch_ID`. Customer attributes (City, Employment_Type, Income_Segment, Age_Group) filter Loans and Repayments through the customer relationship.
* **Avoid double counting:** never put a customer-level measure (e.g. income) on a loan-level visual; count customers with `DISTINCTCOUNT`; only Repayment_History rows carry money-due/paid, and loan-level `Outstanding_Amount` is a roll-up of those same rows – **do not add both** in one measure.
* No separate date table is needed: use the first-of-month columns `Application_Month` and `Due_Month` on trend axes (a Date table linked to both Loans and Repayments would create another ambiguous path).
* Sort columns: sort `Repayment_History[Risk_Category]` by `Risk_Rank`.
  Add a calculated column in Loan_Applications:
  `Loan Risk Rank = SWITCH(Loan_Applications[Loan_Risk_Category],"Low Risk",1,"Medium Risk",2,"High Risk",3,"Critical Risk",4,0)` and sort `Loan_Risk_Category` by it.
* Hide helper columns not meant for report authors if you like (Customer_Loan_Count, etc.).

## Step 3 – DAX measures (Q10)
Create a table **`_Measures`** (Home ▸ Enter data, empty) and add:

```DAX
Total Customers          = DISTINCTCOUNT(Customer_Details[Customer_ID])
Total Applications       = COUNTROWS(Loan_Applications)
Total Loans              = CALCULATE(COUNTROWS(Loan_Applications), Loan_Applications[Loan_Status] = "Approved")
Total Loan Amount        = CALCULATE(SUM(Loan_Applications[Loan_Amount]), Loan_Applications[Loan_Status] = "Approved")
Average Loan Amount      = DIVIDE([Total Loan Amount], [Total Loans])
Total Amount Due         = CALCULATE(SUM(Repayment_History[Amount_Due]), Repayment_History[Payment_Status] <> "Pending")
Total Repayments Received= SUM(Repayment_History[Amount_Paid])
Total Outstanding Amount = SUM(Repayment_History[Outstanding_Amount])
Collection Rate          = DIVIDE([Total Repayments Received], [Total Amount Due])
Overdue Accounts         = CALCULATE(COUNTROWS(Loan_Applications), Loan_Applications[Overdue_Flag] = 1)
Overdue Account %        = DIVIDE([Overdue Accounts], [Total Loans])
High-Risk Accounts       = CALCULATE(COUNTROWS(Loan_Applications), Loan_Applications[Loan_Risk_Category] IN {"High Risk","Critical Risk"})
Critical Accounts        = CALCULATE(COUNTROWS(Loan_Applications), Loan_Applications[Loan_Risk_Category] = "Critical Risk")
Late Payments            = SUM(Repayment_History[Late_Payment_Flag])
Missed Payments          = SUM(Repayment_History[Missed_Payment_Flag])
Outstanding % of Loan Amt= DIVIDE([Total Outstanding Amount], [Total Loan Amount])
```
Set formats: counts `#,0`, amounts `#,0`, percentages `0.0%`.

| KPI | Meaning |
|---|---|
| Total Customers | Unique customers in the bank's customer base |
| Total Loans | Approved loans (the live portfolio) |
| Total Loan Amount / Average | Sum / mean sanctioned amount of approved loans |
| Total Repayments Received | Cash collected on EMIs |
| Total Outstanding Amount | EMIs that are due but unpaid (rule in `Assumptions`) |
| Collection Rate | Received ÷ due (EMIs already due) |
| Overdue Accounts / % | Approved loans with an unpaid or part-paid EMI / share of approved loans |
| High-Risk Accounts | Approved loans flagged High or Critical (31+ overdue days) by the simplified rule |

### ✅ Check your numbers (they must match Excel's Summary sheet)
Total Customers **500** · Total Loans **474** · Total Loan Amount **675,450,000** · Average **1,425,000** · Repayments Received **65,917,375.42** · Total Outstanding **5,842,539.15** · Overdue Accounts **124 (26.2%)** · High-Risk Accounts **86** (18 High + 68 Critical) · Collection Rate **91.9%**.

## Step 4 – Report pages (Q11, Q12)
Theme: navy/blue with red-amber-green only for risk. Give every visual a title and data labels; sync slicers across pages (View ▸ Sync slicers).

**Page 1 – Executive Financial Overview**
* 8 KPI cards: Total Customers, Total Loans, Total Loan Amount, Total Outstanding, Repayments Received, Average Loan Amount, Overdue Account %, High-Risk Accounts.
* Line chart: `Application_Month` → Total Loans (and Total Loan Amount on a second axis).
* Donut: Total Loan Amount by `Loan_Type`.
* Clustered column: Total Loans by `Branch_Details[Region]`.
* Slicers: Loan_Type, Region, City, Application year.

**Page 2 – Loan Portfolio Analysis**
* Clustered column: Total Loans and Total Loan Amount by `Loan_Category`.
* Clustered bar (Top-N or all 20): Total Loan Amount vs Total Outstanding Amount by `Branch_Name`.
* Column: Total Outstanding Amount by `Customer_Details[Income_Segment]` (customer segment); second column by `Employment_Type` or `Age_Group` if you want more segments.
* Bar / filled map: Total Outstanding Amount by `Customer_Details[City]`.
* Line: Total Loan Amount by `Application_Month`, legend = Loan_Type.
* Matrix: Loan_Type × Loan_Status (counts) – shows approved / rejected / pending.
* Slicers: Loan_Type, Loan_Status, City, Employment_Type, Application year.

**Page 3 – Repayment and Risk Analysis**
* Line: `Due_Month` → Total Amount Due vs Total Repayments Received (use only months up to Dec-2025; filter out the Pending month or let the visual show it).
* Stacked column: Total Outstanding Amount by `Loan_Category`, legend = `Repayment_History[Payment_Status]` (Overdue, Partially Paid).
* Column: Overdue Accounts by Loan_Category + Collection Rate (repayment performance by category).
* Matrix: rows `Branch_Name`, columns `Loan_Risk_Category`, values = count of loans (conditional-format: red scale).
* 100% stacked bar: `Loan_Risk_Category` by Loan_Type.
* Cards: Late Payments, Missed Payments, High-Risk Accounts.
* Slicers: Loan_Risk_Category (exclude "Not Applicable"), Branch, City, Loan_Type, Due_Month.

## Step 5 – Management insights (Q13)
Write ≥5 insights **from your own visuals**. Starting points (verified from the workbook – confirm in the report):
1. **Overdue is broad but concentrated by severity:** 124 of 474 approved loans (26%) have an unpaid/part-paid EMI; the 68 *Critical* accounts hold ≈76% of the outstanding amount – recovery effort should start there.
2. **Personal and Vehicle loans drive outstanding amounts:** Personal + Vehicle are ≈41% of loan value but ≈83% of outstanding (≈2.46M and ≈2.38M); Home loans are ≈59% of value but ≈17% of outstanding, with the lowest overdue share (19%).
3. **Branch concentration:** Jaipur Central alone carries ≈17% of the outstanding amount; Chennai Central (41%) and Lucknow Central (38%) have the highest overdue-account shares → priority branches for a file-level review.
4. **Collections are weakening for recent EMIs:** monthly collection rate falls from ≈97% (Jul-25) to ≈86% (Dec-25). *Caution:* part of this is recent EMIs not yet caught up, so compare with ageing before concluding.
5. **Customer segments:** self-employed borrowers show a higher overdue share (≈35%) than salaried (≈23%); High-Income customers hold the largest outstanding amount in absolute terms because they hold the largest loans.
6. **Repeat borrowers:** 170 customers have more than one application – check exposure and overdue status per customer.

Recommended follow-up: ageing-bucket review of the 68 critical loans; branch-level collection audit (Jaipur Central, Chennai Central, Lucknow Central); add income-to-EMI ratio and a numerical score (optional challenge).
**Wording rule:** say "flagged for review" – *never* that a flag or a correlation proves a customer will default. State limitations: synthetic data, simplified overdue-day rule, rolling repayment extract, outstanding = unpaid EMIs only.

## Step 6 – Before moving on to GitHub
Take page screenshots into `Documentation/Screenshots/`, save the `.pbix` in `PowerBI/`, and keep both Excel files in `Excel/`.
