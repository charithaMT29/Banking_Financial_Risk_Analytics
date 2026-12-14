# Part 1 Integration and Data Contract

Part 2 is built around the exact workbook supplied in Part 1: `Banking_Risk_Analysis_Final.xlsx`.

## Required original sheets

| Sheet | Key fields used |
|---|---|
| Customer_Details | Customer_ID, Age, Employment_Type, Monthly_Income, City, Branch_ID |
| Loan_Applications | Loan_ID, Customer_ID, Loan_Type, Loan_Amount, Application_Date, Loan_Status, Branch_ID |
| Repayment_History | Repayment_ID, Loan_ID, Due_Date, Amount_Due, Amount_Paid, Payment_Status |
| Branch_Details | Branch_ID, Branch_Name, City, Region |

Part 2 prefers the four cleaned worksheets from Part 1 and selects only the analysis columns. This avoids accidentally reading the validation-check columns placed to the right of the data tables. If a cleaned sheet is missing, the validator falls back to the matching raw sheet and raises a warning.

## Important Part 1 workbook naming detail

The cleaned repayment sheet in the supplied workbook is named `Repayment History Cleaning` (without a trailing space). Part 2 uses this exact name. This corrects the sheet-name mismatch in the reference Part 2 project.

## Reconciliation checks

For the supplied Part 1 workbook, Python analysis must reconcile to:

| Measure | Expected |
|---|---:|
| Customers | 500 |
| Applications | 700 |
| Approved loans | 474 |
| Approved loan amount | ₹675,450,000 |
| Average approved loan | ₹1,425,000 |
| Repayments received on due records | ₹65,917,375.42 |
| Due instalment amount | ₹71,759,914.57 |
| Outstanding instalment amount | ₹5,842,539.15 |
| Collection rate | 91.9% |
| Approved loans with outstanding due instalments | 124 (26.2%) |

The branch and loan-category summary totals both reconcile to the approved-loan KPIs.

## Reporting date and interpretation

The Part 1 business analysis uses 31-Dec-2025 as its reporting date. Part 2 excludes instalments with a due date after that date from collection-rate calculations. Outstanding amount means unpaid EMI instalments in the repayment extract; it is not the remaining principal balance on the loan.
