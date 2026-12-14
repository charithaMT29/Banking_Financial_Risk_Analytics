"""
build_final_workbook.py
Phase 2 - cleans Banking_Risk_Analysis_Raw.xlsx and saves Banking_Risk_Analysis_Final.xlsx.

* Cleaning steps are scripted so they are reproducible; each one has an Excel equivalent
  (TRIM/UPPER/PROPER, Remove Duplicates, DATEVALUE, VLOOKUP/INDEX-MATCH, Find&Replace) - see Documentation/Data_Cleaning_Log.md
* Every calculated column / summary figure is a live Excel FORMULA (not a pasted value).
Run:  python build_final_workbook.py   (then open the file once in Excel so values refresh)
"""
import os, re, datetime as dt
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule

HERE = os.path.dirname(os.path.abspath(__file__))
RAW = os.path.join(HERE, "..", "Excel", "Banking_Risk_Analysis_Raw.xlsx")
FINAL = os.path.join(HERE, "..", "Excel", "Banking_Risk_Analysis_Final.xlsx")
ASOF = dt.datetime(2025, 12, 31)
AMT_MAX = {"Personal": 1_500_000, "Vehicle": 2_500_000, "Home": 15_000_000}
LOG = []   # (sheet, issue, rows affected, treatment)

def log(sheet, issue, n, fix): LOG.append((sheet, issue, int(n), fix))

# ------------------------------------------------------------------ helpers
def norm_id(x):
    if pd.isna(x): return np.nan
    s = str(x).strip().upper().replace(" ", "")
    return s[0] + s[1:].replace("O", "0") if s else np.nan

def parse_date(x):
    if pd.isna(x): return pd.NaT
    if isinstance(x, (dt.datetime, pd.Timestamp)): return pd.Timestamp(x)
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%b %d, %Y", "%Y.%m.%d"):
        try: return pd.Timestamp(dt.datetime.strptime(str(x).strip(), f))
        except ValueError: pass
    return pd.NaT

def implied_rate(p, n, e):                      # annual % from EMI (Excel: =RATE(n,-EMI,P)*12)
    lo, hi = 1e-7, 0.05
    for _ in range(80):
        r = (lo + hi) / 2
        if p * r / (1 - (1 + r) ** -n) > e: hi = r
        else: lo = r
    return round(r * 1200, 2)

def implied_principal(rate, n, e):              # Excel: =PV(rate/12,n,-EMI)
    r = rate / 1200
    return e * (1 - (1 + r) ** -n) / r

CITY = {"hyd": "Hyderabad", "bangalore": "Bengaluru", "bombay": "Mumbai", "new delhi": "Delhi"}
def clean_city(x):
    if pd.isna(x): return np.nan
    s = re.sub(r"\s+", " ", str(x).strip()).lower()
    return CITY.get(s, s.title())
def clean_emp(x):
    if pd.isna(x): return np.nan
    s = re.sub(r"[\s\-]+", " ", str(x).strip().lower())
    return {"salaried": "Salaried", "self employed": "Self-Employed", "business owner": "Business Owner", "retired": "Retired"}[s]

# ------------------------------------------------------------------ cleaning
def clean_all():
    raw = pd.read_excel(RAW, sheet_name=None)
    c, l, r, b = (raw[k].copy() for k in ("Customer_Details", "Loan_Applications", "Repayment_History", "Branch_Details"))

    # ---- Branch
    n = (b.Branch_Name != b.Branch_Name.str.strip()).sum()
    b["Branch_Name"] = b.Branch_Name.str.strip(); b["Branch_ID"] = b.Branch_ID.map(norm_id)
    log("Branch_Details", "Trailing spaces in Branch_Name", n, "TRIM applied")
    bcity = b.set_index("Branch_ID").City.to_dict()

    # ---- Customers
    n = (c.Customer_ID.astype(str) != c.Customer_ID.astype(str).str.strip().str.upper()).sum()
    c["Customer_ID"] = c.Customer_ID.map(norm_id)
    log("Customer_Details", "Customer_ID with wrong case / stray spaces", n, "TRIM + UPPER -> standard C0000 format")
    n0 = c.City.map(clean_city).ne(c.City).sum() - c.City.isna().sum()
    c["City"] = c.City.map(clean_city); log("Customer_Details", "Inconsistent City labels (case, spaces, Hyd/Bangalore/Bombay/New Delhi)", n0, "Standardised to 10 official city names")
    n0 = c.Employment_Type.map(clean_emp).ne(c.Employment_Type).sum() - c.Employment_Type.isna().sum()
    c["Employment_Type"] = c.Employment_Type.map(clean_emp); log("Customer_Details", "Inconsistent Employment_Type labels", n0, "Standardised to Salaried / Self-Employed / Business Owner / Retired")
    c["Customer_Name"] = c.Customer_Name.map(lambda x: re.sub(r"\s+", " ", str(x).strip()).title() if pd.notna(x) else np.nan)
    before = len(c)
    c = c.groupby("Customer_ID", sort=True, as_index=False).first()      # keeps first non-blank value per column
    log("Customer_Details", "Duplicate Customer_ID rows", before - len(c), "Merged into one row per ID, keeping the most complete values (Remove Duplicates)")
    c["Data_Note"] = ""
    def note(mask, text):
        c.loc[mask, "Data_Note"] = (c.loc[mask, "Data_Note"] + text + "; ")
    c["Age"] = pd.to_numeric(c.Age, errors="coerce")
    bad = c.Age.notna() & ((c.Age < 18) | (c.Age > 75)); log("Customer_Details", "Invalid Age (<18 or >75)", bad.sum(), "Cleared to blank (not guessed); Age_Group = 'Unknown'")
    c.loc[bad, "Age"] = np.nan; note(bad, "Age invalid - cleared")
    miss = c.Age.isna() & ~bad; log("Customer_Details", "Missing Age", miss.sum(), "Left blank; Age_Group = 'Unknown'"); note(miss, "Age missing")
    c["Monthly_Income"] = pd.to_numeric(c.Monthly_Income, errors="coerce")
    out = c.Monthly_Income.notna() & ((c.Monthly_Income <= 0) | (c.Monthly_Income > 1_000_000))
    log("Customer_Details", "Unusual Monthly_Income (<=0 or >10 lakh)", out.sum(), "Treated as invalid; replaced with median income of same Employment_Type")
    c.loc[out, "Monthly_Income"] = np.nan
    med = c.groupby("Employment_Type").Monthly_Income.median(); overall = c.Monthly_Income.median()
    miss_i = c.Monthly_Income.isna()
    log("Customer_Details", "Missing Monthly_Income (incl. cleared outliers)", miss_i.sum(), "Imputed with median income of same Employment_Type (flagged in Data_Note)")
    c.loc[miss_i, "Monthly_Income"] = c.loc[miss_i, "Employment_Type"].map(med).fillna(overall)
    note(out, "Income outlier - imputed"); note(miss_i & ~out, "Income missing - imputed")
    mc = c.City.isna(); log("Customer_Details", "Missing City", mc.sum(), "Looked up from the customer's Branch_ID in Branch_Details")
    c.loc[mc, "City"] = c.loc[mc, "Branch_ID"].map(bcity); note(mc, "City filled from branch")
    me = c.Employment_Type.isna(); log("Customer_Details", "Missing Employment_Type", me.sum(), "Set to 'Unknown'")
    c.loc[me, "Employment_Type"] = "Unknown"; note(me, "Employment unknown")
    mn = c.Customer_Name.isna(); log("Customer_Details", "Missing Customer_Name", mn.sum(), "Set to 'Name Not Provided'")
    c.loc[mn, "Customer_Name"] = "Name Not Provided"; note(mn, "Name missing")
    c["Data_Note"] = c.Data_Note.str.rstrip("; ")
    c["Age"] = c.Age.astype("Int64"); c["Monthly_Income"] = c.Monthly_Income.round(0).astype(int)
    c = c[["Customer_ID", "Customer_Name", "Age", "Employment_Type", "Monthly_Income", "City", "Branch_ID", "Data_Note"]]
    cb = c.set_index("Customer_ID").Branch_ID.to_dict()

    # ---- Loans
    n = (l.Customer_ID.astype(str) != l.Customer_ID.astype(str).map(norm_id)).sum()
    l["Customer_ID"] = l.Customer_ID.map(norm_id); l["Loan_ID"] = l.Loan_ID.map(norm_id); l["Branch_ID"] = l.Branch_ID.map(norm_id)
    log("Loan_Applications", "Customer_ID with case/space/letter-O typos (e.g. C0O45)", n, "Normalised (TRIM, UPPER, O->0) so every loan joins to a customer")
    before = len(l); l = l.drop_duplicates("Loan_ID").copy(); log("Loan_Applications", "Duplicate Loan_ID rows", before - len(l), "Removed (exact duplicates)")
    lt = l.Loan_Type.astype(str).str.lower().str.replace("loan", "").str.strip()
    log("Loan_Applications", "Inconsistent Loan_Type labels", (lt.map({"personal": "Personal", "home": "Home", "vehicle": "Vehicle", "veh": "Vehicle"}) != l.Loan_Type).sum(), "Standardised to Personal / Home / Vehicle")
    l["Loan_Type"] = lt.map({"personal": "Personal", "home": "Home", "vehicle": "Vehicle", "veh": "Vehicle"})
    sm = {"approved": "Approved", "apprvd": "Approved", "rejected": "Rejected", "declined": "Rejected", "pending": "Pending", "in review": "Pending"}
    ls = l.Loan_Status.astype(str).str.strip().str.lower().map(sm)
    log("Loan_Applications", "Inconsistent Loan_Status labels", (ls != l.Loan_Status).sum(), "Standardised to Approved / Rejected / Pending")
    l["Loan_Status"] = ls
    txt = l.Application_Date.map(lambda x: isinstance(x, str)).sum()
    l["Application_Date"] = l.Application_Date.map(parse_date); log("Loan_Applications", "Application_Date stored as text in mixed formats", txt, "Converted to true dates (dd/mm/yyyy assumed for slash dates)")
    for col in ("Loan_Amount", "Interest_Rate", "Loan_Tenure_Months", "EMI_Amount"): l[col] = pd.to_numeric(l[col], errors="coerce")
    badamt = (l.Loan_Amount <= 0) | (l.Loan_Amount > l.Loan_Type.map(AMT_MAX))
    log("Loan_Applications", "Unusual Loan_Amount (<=0 or above product maximum)", badamt.sum(), "Recovered from EMI, rate and tenure (Excel: =PV(rate/12, n, -EMI)), rounded to nearest 10,000")
    l.loc[badamt, "Loan_Amount"] = [round(implied_principal(r_, n_, e_) / 10000) * 10000 for r_, n_, e_ in zip(l.loc[badamt, "Interest_Rate"], l.loc[badamt, "Loan_Tenure_Months"], l.loc[badamt, "EMI_Amount"])]
    mr = l.Interest_Rate.isna(); log("Loan_Applications", "Missing Interest_Rate", mr.sum(), "Back-solved from EMI, amount and tenure (Excel: =RATE(n,-EMI,P)*12)")
    l.loc[mr, "Interest_Rate"] = [implied_rate(p, n_, e_) for p, n_, e_ in zip(l.loc[mr, "Loan_Amount"], l.loc[mr, "Loan_Tenure_Months"], l.loc[mr, "EMI_Amount"])]
    mb = l.Branch_ID.isna(); log("Loan_Applications", "Missing Branch_ID", mb.sum(), "Filled from the customer's home branch (lookup on Customer_Details)")
    l.loc[mb, "Branch_ID"] = l.loc[mb, "Customer_ID"].map(cb)
    l["Loan_Amount"] = l.Loan_Amount.astype(int); l["Loan_Tenure_Months"] = l.Loan_Tenure_Months.astype(int)
    l = l.sort_values("Loan_ID").reset_index(drop=True)
    emi_map = l.set_index("Loan_ID").EMI_Amount.to_dict()

    # ---- Repayments
    n = (r.Loan_ID.astype(str) != r.Loan_ID.astype(str).map(norm_id)).sum()
    r["Loan_ID"] = r.Loan_ID.map(norm_id); r["Repayment_ID"] = r.Repayment_ID.map(norm_id)
    log("Repayment_History", "Loan_ID with case/space issues", n, "Normalised so repayments join to loans")
    before = len(r); r = r.drop_duplicates("Repayment_ID").copy(); log("Repayment_History", "Duplicate Repayment_ID rows", before - len(r), "Removed (exact duplicates)")
    for col in ("Due_Date", "Payment_Date"):
        t = r[col].map(lambda x: isinstance(x, str)).sum(); r[col] = r[col].map(parse_date)
        log("Repayment_History", f"{col} stored as text in mixed formats", t, "Converted to true dates")
    for col in ("Amount_Due", "Amount_Paid"): r[col] = pd.to_numeric(r[col], errors="coerce")
    exp = r.Loan_ID.map(emi_map); bad = (r.Amount_Due - exp).abs() > 0.01
    log("Repayment_History", "Amount_Due differs from the loan's EMI (10x errors)", bad.sum(), "Reset to the EMI_Amount of the loan")
    r["Amount_Due"] = exp
    neg = r.Amount_Paid < 0; log("Repayment_History", "Negative Amount_Paid", neg.sum(), "Sign corrected (absolute value)"); r.loc[neg, "Amount_Paid"] = r.Amount_Paid.abs()
    mp = r.Amount_Paid.isna() & r.Payment_Date.notna()
    log("Repayment_History", "Missing Amount_Paid where a Payment_Date exists", mp.sum(), "Assumed full EMI paid (Amount_Due)")
    r.loc[mp, "Amount_Paid"] = r.loc[mp, "Amount_Due"]; r["Amount_Paid"] = r.Amount_Paid.fillna(0.0)
    md = r.Payment_Date.isna() & (r.Amount_Paid > 0)
    log("Repayment_History", "Missing Payment_Date although money was paid", md.sum(), "Assumed paid on the Due_Date (overdue days = 0) - documented assumption")
    r.loc[md, "Payment_Date"] = r.loc[md, "Due_Date"]
    canon = {"Paid", "Late", "Partial", "Missed", "Pending"}
    log("Repayment_History", "Missing or inconsistent Payment_Status labels (e.g. 'paid ', 'Part Paid', 'Not Paid', blank)", (~r.Payment_Status.isin(canon)).sum(), "Source label discarded; Payment_Status is now a formula using documented conditions (see Assumptions)")
    lab = r.Payment_Status.astype(str).str.strip().str.lower().map({"paid": "Paid", "late": "Paid", "paid late": "Paid", "partial": "Partially Paid", "part paid": "Partially Paid",
                                                                    "missed": "Overdue", "not paid": "Overdue", "pending": "Pending", "upcoming": "Pending"})
    d_ = np.where(r.Due_Date > ASOF, "Pending", np.where(r.Amount_Paid >= r.Amount_Due, "Paid", np.where(r.Amount_Paid > 0, "Partially Paid", "Overdue")))
    log("Repayment_History", "Check: source status label disagrees with rule-derived status (where label present)", ((lab != d_) & lab.notna()).sum(), "Expected 0 - confirms the documented status rule reproduces the source system")
    r = r.sort_values("Repayment_ID").reset_index(drop=True)
    r = r[["Repayment_ID", "Loan_ID", "Due_Date", "Payment_Date", "Amount_Due", "Amount_Paid"]]

    # ---- relationship checks (python side, also written as live formulas in the log sheet)
    assert l.Customer_ID.isin(c.Customer_ID).all() and r.Loan_ID.isin(l.Loan_ID).all()
    assert l.Branch_ID.isin(b.Branch_ID).all() and c.Branch_ID.isin(b.Branch_ID).all()
    return c, l, r, b

# ------------------------------------------------------------------ workbook
NAVY = "1F3864"; HDR = Font(name="Arial", bold=True, color="FFFFFF", size=10)
BASE = Font(name="Arial", size=10); BOLD = Font(name="Arial", size=10, bold=True)
CALC_FILL = PatternFill("solid", fgColor="DDEBF7")       # light blue header = calculated column
IN_FILL = PatternFill("solid", fgColor="1F3864"); CALC_HDR = PatternFill("solid", fgColor="2E75B6")
RISK = {"Low Risk": "C6EFCE", "Medium Risk": "FFEB9C", "High Risk": "F8CBAD", "Critical Risk": "FF7C80"}

def write_sheet(wb, name, df, calc_cols, widths, fmts, table):
    ws = wb.create_sheet(name)
    cols = list(df.columns) + [h for h, _ in calc_cols]
    ws.append(cols)
    for row in df.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and np.isnan(v)) or v is pd.NaT or v is pd.NA else (v.to_pydatetime() if isinstance(v, pd.Timestamp) else v) for v in row])
    n = len(df); ncol = len(df.columns)
    for k, (h, f) in enumerate(calc_cols):
        col = ncol + 1 + k
        for i in range(2, n + 2): ws.cell(i, col, f.replace("{r}", str(i)))
    for j, h in enumerate(cols, 1):
        c = ws.cell(1, j); c.font = HDR; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.fill = CALC_HDR if j > ncol else IN_FILL
        ws.column_dimensions[c.column_letter].width = widths.get(h, 15)
    for row in ws.iter_rows(min_row=2, max_row=n + 1):
        for c in row:
            c.font = BASE; f = fmts.get(cols[c.column - 1])
            if f: c.number_format = f
    ws.row_dimensions[1].height = 32; ws.freeze_panes = "B2"
    t = Table(displayName=table, ref=f"A1:{ws.cell(n+1, len(cols)).coordinate}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    ws.add_table(t)
    return ws, n

def risk_cf(ws, rng_ref):
    first = rng_ref.split(":")[0]
    for k, color in RISK.items():
        ws.conditional_formatting.add(rng_ref, FormulaRule(formula=[f'{first}="{k}"'], fill=PatternFill("solid", bgColor=color, fgColor=color)))

def build():
    c, l, r, b = clean_all()
    nC, nL, nR, nB = len(c), len(l), len(r), len(b)
    wb = Workbook(); wb.remove(wb.active)
    DATE = "yyyy-mm-dd"; MONEY = "#,##0.00"; INT = "#,##0"
    # ---- row-range helpers
    CR = lambda col: f"Customer_Details!${col}$2:${col}${nC+1}"
    LR = lambda col: f"Loan_Applications!${col}$2:${col}${nL+1}"
    RR = lambda col: f"Repayment_History!${col}$2:${col}${nR+1}"
    BR = lambda col: f"Branch_Details!${col}$2:${col}${nB+1}"

    # Customer_Details  A ID, B Name, C Age, D Emp, E Income, F City, G Branch, H Note | calc I.. 
    cust_calc = [
        ("Age_Group", '=IF(C{r}="","Unknown",IF(C{r}<30,"Under 30",IF(C{r}<45,"30-44",IF(C{r}<60,"45-59","60+"))))'),
        ("Income_Segment", '=IF(E{r}<Assumptions!$B$5,"Low Income",IF(E{r}<Assumptions!$B$6,"Middle Income","High Income"))'),
        ("Loan_Applications_Count", f'=COUNTIF({LR("B")},A{{r}})'),
        ("Multiple_Loans_Flag", '=IF(K{r}>1,"Yes","No")')]
    ws_c, _ = write_sheet(wb, "Customer_Details", c, cust_calc,
        {"Customer_Name": 22, "Employment_Type": 18, "Data_Note": 34, "Age_Group": 12, "Income_Segment": 16, "Loan_Applications_Count": 14, "Multiple_Loans_Flag": 13, "Monthly_Income": 14},
        {"Monthly_Income": INT}, "tblCustomers")

    # Loan_Applications A ID,B Cust,C Type,D Amt,E Rate,F Tenure,G EMI,H Date,I Status,J Branch | K..
    loan_calc = [
        ("Loan_Category", '=C{r}&" Loan"'),                                                                           # K
        ("Application_Month", '=DATE(YEAR(H{r}),MONTH(H{r}),1)'),                                                     # L
        ("Customer_Loan_Count", f'=COUNTIF({LR("B")},B{{r}})'),                                                       # M
        ("Multiple_Loans_Flag", '=IF(M{r}>1,"Yes","No")'),                                                            # N
        ("Repayment_Records", f'=COUNTIF({RR("B")},A{{r}})'),                                                         # O
        ("Total_Amount_Due", f'=SUMIFS({RR("E")},{RR("B")},A{{r}},{RR("C")},"<="&AsOf_Date)'),                        # P
        ("Total_Amount_Paid", f'=SUMIFS({RR("F")},{RR("B")},A{{r}})'),                                                # Q
        ("Outstanding_Amount", f'=SUMIFS({RR("I")},{RR("B")},A{{r}})'),                                               # R
        ("Max_Overdue_Days", f'=_xlfn.MAXIFS({RR("H")},{RR("B")},A{{r}},{RR("I")},">0")'),                            # S
        ("Overdue_Flag", '=IF(S{r}>0,1,0)'),                                                                          # T
        ("Loan_Risk_Category", '=IF(I{r}<>"Approved","Not Applicable",IF(O{r}=0,"No Repayment Data",IF(S{r}=0,"Low Risk",IF(AND(S{r}>=1,S{r}<=30),"Medium Risk",IF(AND(S{r}>=31,S{r}<=60),"High Risk","Critical Risk")))))')]  # U
    ws_l, _ = write_sheet(wb, "Loan_Applications", l, loan_calc,
        {"Loan_Amount": 14, "EMI_Amount": 12, "Application_Date": 14, "Loan_Category": 15, "Application_Month": 14, "Total_Amount_Due": 14, "Total_Amount_Paid": 14, "Outstanding_Amount": 14, "Loan_Risk_Category": 18, "Customer_Loan_Count": 12, "Repayment_Records": 12, "Max_Overdue_Days": 12},
        {"Loan_Amount": INT, "EMI_Amount": MONEY, "Interest_Rate": "0.00", "Application_Date": DATE, "Application_Month": DATE, "Total_Amount_Due": MONEY, "Total_Amount_Paid": MONEY, "Outstanding_Amount": MONEY}, "tblLoans")
    risk_cf(ws_l, f"U2:U{nL+1}")

    # Repayment_History A ID,B Loan,C Due,D Paid date,E Due amt,F Paid amt | G..
    rep_calc = [
        ("Payment_Status", '=IF(C{r}>AsOf_Date,"Pending",IF(F{r}>=E{r},"Paid",IF(F{r}>0,"Partially Paid","Overdue")))'),   # G
        ("Overdue_Days", '=IF(C{r}>AsOf_Date,0,MAX(0,IF(F{r}>=E{r},D{r},AsOf_Date)-C{r}))'),                              # H
        ("Outstanding_Amount", '=IF(C{r}>AsOf_Date,0,MAX(0,E{r}-F{r}))'),                                                   # I
        ("Late_Payment_Flag", '=IF(AND(G{r}="Paid",D{r}>C{r}),1,0)'),                                                       # J
        ("Missed_Payment_Flag", '=IF(G{r}="Overdue",1,0)'),                                                                 # K
        ("Risk_Category", '=IF(H{r}<=0,"Low Risk",IF(AND(H{r}>=1,H{r}<=30),"Medium Risk",IF(AND(H{r}>=31,H{r}<=60),"High Risk","Critical Risk")))'),  # L
        ("Risk_Rank", '=VLOOKUP(H{r},Risk_Table,3,TRUE)'),                                                                  # M
        ("Needs_Review", '=IF(OR(L{r}="High Risk",L{r}="Critical Risk"),"Review","No Action")'),                           # N
        ("Due_Month", '=DATE(YEAR(C{r}),MONTH(C{r}),1)')]                                                                   # O
    ws_r, _ = write_sheet(wb, "Repayment_History", r, rep_calc,
        {"Due_Date": 12, "Payment_Date": 13, "Amount_Due": 13, "Amount_Paid": 13, "Payment_Status": 15, "Overdue_Days": 10, "Outstanding_Amount": 14, "Risk_Category": 15, "Late_Payment_Flag": 11, "Missed_Payment_Flag": 12, "Risk_Rank": 8, "Needs_Review": 12, "Due_Month": 12},
        {"Due_Date": DATE, "Payment_Date": DATE, "Amount_Due": MONEY, "Amount_Paid": MONEY, "Outstanding_Amount": MONEY, "Due_Month": DATE}, "tblRepayments")
    risk_cf(ws_r, f"L2:L{nR+1}")
    for txt, col in (("Overdue", "FF7C80"), ("Partially Paid", "FFEB9C"), ("Paid", "C6EFCE"), ("Pending", "DDEBF7")):
        ws_r.conditional_formatting.add(f"G2:G{nR+1}", FormulaRule(formula=[f'G2="{txt}"'], fill=PatternFill("solid", bgColor=col, fgColor=col)))

    # Branch_Details A ID,B Name,C City,D Region | E..
    br_calc = [("Customer_Count", f'=COUNTIF({CR("G")},A{{r}})'), ("Approved_Loan_Count", f'=COUNTIFS({LR("J")},A{{r}},{LR("I")},"Approved")')]
    write_sheet(wb, "Branch_Details", b, br_calc, {"Branch_Name": 24, "City": 14, "Customer_Count": 14, "Approved_Loan_Count": 14}, {}, "tblBranches")

    # ---- Assumptions
    wa = wb.create_sheet("Assumptions")
    wa["A1"] = "Assumptions & Rules (blue = editable input; all formulas reference these cells)"; wa["A1"].font = Font(name="Arial", bold=True, size=12)
    rows = [("Reporting (as-of) date", ASOF, DATE, "EMIs due after this date are 'Pending'; unpaid EMIs due on/before it are overdue until this date"),
            ("Low income if monthly income below (INR)", 30000, INT, "Income_Segment rule"),
            ("Middle income if below (INR) - else High", 80000, INT, "Income_Segment rule")]
    wa["A3"], wa["B3"], wa["C3"] = "Parameter", "Value", "Meaning"
    for i, (k, v, f, m) in enumerate(rows, 4):
        wa.cell(i, 1, k); x = wa.cell(i, 2, v); x.number_format = f; x.font = Font(name="Arial", size=10, color="0000FF"); wa.cell(i, 3, m)
    # rows 4,5,6 -> but formulas reference B5/B6 for income and AsOf in B4
    wa["A9"] = "Risk rule table (used by VLOOKUP)"; wa["A9"].font = BOLD
    for j, h in enumerate(["Min_Overdue_Days", "Risk_Category", "Risk_Rank", "Rule"], 1): wa.cell(10, j, h)
    for i, (m, k, rk, t) in enumerate([(0, "Low Risk", 1, "No overdue days"), (1, "Medium Risk", 2, "1-30 overdue days"), (31, "High Risk", 3, "31-60 overdue days"), (61, "Critical Risk", 4, "More than 60 overdue days")], 11):
        for j, v in enumerate((m, k, rk, t), 1):
            x = wa.cell(i, j, v)
            if j == 1: x.font = Font(name="Arial", size=10, color="0000FF")
    notes = ["", "Documented definitions", 
      "Overdue_Days = 0 if EMI not yet due. If fully paid: Payment_Date - Due_Date (never below 0). If unpaid or part-paid: Reporting date - Due_Date (balance stays overdue until the reporting date).",
      "Payment_Status: Pending = due after reporting date | Paid = Amount_Paid >= Amount_Due | Partially Paid = 0 < Amount_Paid < Amount_Due | Overdue = nothing paid and due on/before reporting date.",
      "Outstanding_Amount = Amount_Due - Amount_Paid for EMIs due on/before the reporting date; EMIs not yet due are not counted as outstanding.",
      "Late_Payment_Flag = EMI fully paid after its due date. Missed_Payment_Flag = status Overdue (nothing paid).",
      "Loan_Risk_Category (Loan_Applications) uses the loan's current Max_Overdue_Days across its UNPAID EMIs only; Risk_Category (Repayment_History) uses that EMI's own Overdue_Days.",
      "Repayment_History is a rolling extract of recent EMIs (not every instalment since disbursal), so 'outstanding' = unpaid EMIs inside the extract, not the full remaining loan balance.",
      "", "Limitations of the simplified risk rules",
      "1) Uses only overdue days - ignores amount, income, loan size, history and collateral.  2) Hard cut-offs: 30 vs 31 days are treated very differently.",
      "3) A flag is not a credit score or a default prediction; it only prioritises accounts for review.  4) Late-but-paid EMIs still show Medium/High at EMI level although the money was received.",
      "5) Thresholds are training rules, not regulatory (e.g. RBI NPA) classifications."]
    for i, t in enumerate(notes, 16):
        wa.cell(i, 1, t).font = BOLD if t in ("Documented definitions", "Limitations of the simplified risk rules") else BASE
    for rr in (3, 10):
        for cc in wa[rr]:
            if cc.value: cc.font = HDR; cc.fill = IN_FILL
    wa.column_dimensions["A"].width = 44; wa.column_dimensions["B"].width = 16; wa.column_dimensions["C"].width = 14; wa.column_dimensions["D"].width = 30
    wb.defined_names["AsOf_Date"] = DefinedName("AsOf_Date", attr_text="Assumptions!$B$4")
    wb.defined_names["Risk_Table"] = DefinedName("Risk_Table", attr_text="Assumptions!$A$11:$C$14")
    return wb, (c, l, r, b), (nC, nL, nR, nB), (CR, LR, RR, BR)

def add_summary_and_log(wb, nums, rngs, raw_counts):
    nC, nL, nR, nB = nums; CR, LR, RR, BR = rngs
    ws = wb.create_sheet("Summary")
    ws["A1"] = "Banking & Financial Risk Analytics - Summary Tables (all cells are live formulas)"; ws["A1"].font = Font(name="Arial", bold=True, size=13)
    ws["A2"] = '="Reporting date: "&TEXT(AsOf_Date,"dd-mmm-yyyy")&"   |   Amounts in INR   |   Portfolio = Approved loans"'; ws["A2"].font = Font(name="Arial", italic=True, size=10)
    INT_ = "#,##0"; MON = "#,##0.00"; PCT = "0.0%"
    def hdr(row, labels):
        for j, h in enumerate(labels, 1):
            x = ws.cell(row, j, h); x.font = HDR; x.fill = IN_FILL; x.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
    def title(row, t):
        ws.cell(row, 1, t).font = Font(name="Arial", bold=True, size=11, color=NAVY)
    def kv(row, label, f, fmt=INT_):
        ws.cell(row, 1, label).font = BASE; x = ws.cell(row, 2, f); x.number_format = fmt; x.font = BASE
    r0 = 4; title(r0, "1. Customer & loan portfolio snapshot")
    items = [("Total customers (unique)", f'=COUNTA({CR("A")})', INT_),
             ("Customers with more than one loan application", f'=COUNTIF({CR("K")},">1")', INT_),
             ("Total loan applications", f'=COUNTA({LR("A")})', INT_),
             ("Approved applications", f'=COUNTIF({LR("I")},"Approved")', INT_),
             ("Rejected applications", f'=COUNTIF({LR("I")},"Rejected")', INT_),
             ("Pending applications", f'=COUNTIF({LR("I")},"Pending")', INT_),
             ("Approval rate", '=B8/B7', PCT),
             ("Total approved loan amount", f'=SUMIFS({LR("D")},{LR("I")},"Approved")', INT_),
             ("Average approved loan amount", f'=AVERAGEIFS({LR("D")},{LR("I")},"Approved")', INT_),
             ("Highest-value approved loan amount", f'=_xlfn.MAXIFS({LR("D")},{LR("I")},"Approved")', INT_),
             ("Highest-value approved loan - Loan_ID", f'=INDEX({LR("A")},SUMPRODUCT(MAX(({LR("I")}="Approved")*({LR("D")}=B14)*(ROW({LR("D")})-1))))', "@"),
             ("Total amount of all applications (any status)", f'=SUM({LR("D")})', INT_)]
    for i, (a, f, fm) in enumerate(items, r0 + 1): kv(i, a, f, fm)
    # 2 loan type table
    r = r0 + len(items) + 3; title(r - 1, "2. Loan portfolio by category")
    hdr(r, ["Loan_Type", "Approved", "Rejected", "Pending", "Total applications", "Approved amount", "Avg approved amount", "Outstanding amount"])
    for i, t in enumerate(["Personal", "Home", "Vehicle"], r + 1):
        ws.cell(i, 1, t)
        for j, st in enumerate(["Approved", "Rejected", "Pending"], 2): ws.cell(i, j, f'=COUNTIFS({LR("C")},$A{i},{LR("I")},"{st}")')
        ws.cell(i, 5, f"=SUM(B{i}:D{i})")
        ws.cell(i, 6, f'=SUMIFS({LR("D")},{LR("C")},$A{i},{LR("I")},"Approved")'); ws.cell(i, 7, f"=IFERROR(F{i}/B{i},0)")
        ws.cell(i, 8, f'=SUMIFS({LR("R")},{LR("C")},$A{i},{LR("I")},"Approved")')
    t = r + 4; ws.cell(t, 1, "Total").font = BOLD
    for j in range(2, 9):
        L_ = ws.cell(t, j).column_letter
        ws.cell(t, j, f"=SUM({L_}{r+1}:{L_}{r+3})" if j != 7 else f"=IFERROR(F{t}/B{t},0)").font = BOLD
    for i in range(r + 1, t + 1):
        for j in range(2, 9): ws.cell(i, j).number_format = INT_
    # 3 repayment
    r = t + 3; title(r - 1, "3. Repayment performance (EMIs due on or before the reporting date)")
    rep_items = [("Total amount due", f'=SUMIFS({RR("E")},{RR("C")},"<="&AsOf_Date)', INT_),
                 ("Total amount paid", f'=SUM({RR("F")})', INT_),
                 ("Total outstanding amount (unpaid EMIs)", f'=SUM({RR("I")})', INT_),
                 ("Collection rate (paid / due)", f"=B{r+1}/B{r}", PCT),
                 ("EMI records - Paid", f'=COUNTIF({RR("G")},"Paid")', INT_),
                 ("EMI records - Partially Paid", f'=COUNTIF({RR("G")},"Partially Paid")', INT_),
                 ("EMI records - Overdue (nothing paid)", f'=COUNTIF({RR("G")},"Overdue")', INT_),
                 ("EMI records - Pending (not yet due)", f'=COUNTIF({RR("G")},"Pending")', INT_),
                 ("Late payments (paid after due date)", f'=SUM({RR("J")})', INT_),
                 ("Approved loans with an overdue / part-paid EMI", f'=SUM({LR("T")})', INT_),
                 ("Overdue-account % of approved loans", f"=B{r+9}/B8", PCT)]
    for i, (a, f, fm) in enumerate(rep_items, r): kv(i, a, f, fm)
    # 4 risk
    r = r + 14; title(r - 1, "4. Rule-based risk categories (training rules based on overdue days)")
    hdr(r, ["Risk_Category", "EMI records", "Approved loans (current risk)", "Outstanding amount (loan level)", "% of outstanding"])
    cats = ["Low Risk", "Medium Risk", "High Risk", "Critical Risk"]
    for i, k in enumerate(cats, r + 1):
        ws.cell(i, 1, k); ws.cell(i, 2, f'=COUNTIF({RR("L")},A{i})'); ws.cell(i, 3, f'=COUNTIF({LR("U")},A{i})')
        ws.cell(i, 4, f'=SUMIFS({LR("R")},{LR("U")},A{i})'); ws.cell(i, 5, f"=IFERROR(D{i}/D{r+5},0)")
    ws.cell(r + 5, 1, "Total").font = BOLD
    for j in (2, 3, 4): ws.cell(r + 5, j, f"=SUM({ws.cell(r+1,j).column_letter}{r+1}:{ws.cell(r+4,j).column_letter}{r+4})").font = BOLD
    for i in range(r + 1, r + 6):
        for j in (2, 3, 4): ws.cell(i, j).number_format = INT_
        ws.cell(i, 5).number_format = PCT
    for k, color in RISK.items():
        ws.conditional_formatting.add(f"A{r+1}:A{r+4}", FormulaRule(formula=[f'A{r+1}="{k}"'], fill=PatternFill("solid", bgColor=color, fgColor=color)))
    ws.cell(r + 6, 1, f'="High-risk accounts (High + Critical): "&(C{r+3}+C{r+4})').font = BASE
    # 5 branch
    r = r + 9; title(r - 1, "5. Branch summary")
    hdr(r, ["Branch_ID", "Branch_Name", "City", "Region", "Approved loans", "Approved loan amount", "Outstanding amount", "Overdue accounts", "High + Critical accounts"])
    for k in range(nB):
        i = r + 1 + k; src = k + 2
        for j, col in enumerate("ABCD", 1): ws.cell(i, j, f"=Branch_Details!{col}{src}")
        ws.cell(i, 5, f'=COUNTIFS({LR("J")},$A{i},{LR("I")},"Approved")')
        ws.cell(i, 6, f'=SUMIFS({LR("D")},{LR("J")},$A{i},{LR("I")},"Approved")')
        ws.cell(i, 7, f'=SUMIFS({LR("R")},{LR("J")},$A{i},{LR("I")},"Approved")')
        ws.cell(i, 8, f'=SUMIFS({LR("T")},{LR("J")},$A{i},{LR("I")},"Approved")')
        ws.cell(i, 9, f'=COUNTIFS({LR("J")},$A{i},{LR("U")},"High Risk")+COUNTIFS({LR("J")},$A{i},{LR("U")},"Critical Risk")')
        for j in range(5, 10): ws.cell(i, j).number_format = INT_
    t = r + nB + 1; ws.cell(t, 1, "Total").font = BOLD
    for j in range(5, 10): ws.cell(t, j, f"=SUM({ws.cell(r+1,j).column_letter}{r+1}:{ws.cell(r+nB,j).column_letter}{r+nB})").font = BOLD; ws.cell(t, j).number_format = INT_
    for row in ws.iter_rows(min_row=3, max_row=t):
        for c_ in row:
            if c_.font.name != "Arial": c_.font = Font(name="Arial", size=10, bold=bool(c_.font.bold))
    for col, w in zip("ABCDEFGHI", (50, 20, 18, 22, 20, 20, 22, 18, 22)): ws.column_dimensions[col].width = w
    ws.row_dimensions[r].height = 32
    ws.sheet_view.showGridLines = False

    # ---------------- Cleaning log
    wl = wb.create_sheet("Cleaning_Log")
    wl["A1"] = "Data-cleaning log (what was found in the raw workbook and how it was treated)"; wl["A1"].font = Font(name="Arial", bold=True, size=12)
    wl.append([]); wl.append(["Sheet", "Issue found", "Rows affected", "Treatment applied"])
    for j in range(1, 5): wl.cell(3, j).font = HDR; wl.cell(3, j).fill = IN_FILL
    for row in LOG: wl.append(list(row))
    nlog = len(LOG); rr = 3 + nlog + 3
    wl.cell(rr - 1, 1, "Row counts: raw -> final").font = BOLD
    for i, (nm, a, b_) in enumerate(raw_counts, rr): wl.cell(i, 1, nm); wl.cell(i, 2, f"Raw {a} rows"); wl.cell(i, 3, b_)
    rr = rr + len(raw_counts) + 2
    wl.cell(rr - 1, 1, "Live integrity checks (expected result = 0)").font = BOLD
    checks = [("Loans whose Customer_ID is not in Customer_Details", f'=SUMPRODUCT(--(COUNTIF({CR("A")},{LR("B")})=0))'),
              ("Repayments whose Loan_ID is not in Loan_Applications", f'=SUMPRODUCT(--(COUNTIF({LR("A")},{RR("B")})=0))'),
              ("Loans whose Branch_ID is not in Branch_Details", f'=SUMPRODUCT(--(COUNTIF({BR("A")},{LR("J")})=0))'),
              ("Customers whose Branch_ID is not in Branch_Details", f'=SUMPRODUCT(--(COUNTIF({BR("A")},{CR("G")})=0))'),
              ("Duplicate Customer_ID values", f'=SUMPRODUCT(--(COUNTIF({CR("A")},{CR("A")})>1))'),
              ("Duplicate Loan_ID values", f'=SUMPRODUCT(--(COUNTIF({LR("A")},{LR("A")})>1))'),
              ("Duplicate Repayment_ID values", f'=SUMPRODUCT(--(COUNTIF({RR("A")},{RR("A")})>1))'),
              ("Approved loans with no repayment records", f'=COUNTIF({LR("U")},"No Repayment Data")')]
    for i, (a, f) in enumerate(checks, rr): wl.cell(i, 1, a); wl.cell(i, 3, f)
    for row in wl.iter_rows(min_row=4, max_row=rr + len(checks)):
        for c_ in row:
            if not c_.font.bold: c_.font = BASE
            c_.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCD", (48, 62, 14, 78)): wl.column_dimensions[col].width = w
    wl.sheet_view.showGridLines = False
    return wb

def main():
    wb, data, nums, rngs = build()
    raw = pd.read_excel(RAW, sheet_name=None)
    nm = ["Customer_Details", "Loan_Applications", "Repayment_History", "Branch_Details"]
    raw_counts = [(n, len(raw[n]), f"Final {len(d)} rows") for n, d in zip(nm, data)]
    add_summary_and_log(wb, nums, rngs, raw_counts)
    wb._sheets = [wb[n] for n in nm + ["Assumptions", "Summary", "Cleaning_Log"]]
    wb.active = 4
    wb.save(FINAL); print("Saved", os.path.abspath(FINAL)); print("Cleaned rows:", nums)

if __name__ == "__main__":
    main()
