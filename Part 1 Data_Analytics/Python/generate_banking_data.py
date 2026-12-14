"""
generate_banking_data.py
Phase 1 - builds the RAW synthetic banking workbook (Banking_Risk_Analysis_Raw.xlsx).

All names, IDs and amounts are fictional (randomly generated, no real data).
Run:  python generate_banking_data.py            (defaults: 500 / 700 / 3000 records)
      python generate_banking_data.py --customers 800 --loans 1100 --repayments 4500
Output: ../Excel/Banking_Risk_Analysis_Raw.xlsx  and  ../Documentation/Data_Quality_Issues_Introduced.md
"""
import argparse, os, random, datetime as dt
import numpy as np
import pandas as pd

ASOF = dt.datetime(2025, 12, 31)        # reporting date used across the project
SCHED_END = dt.datetime(2026, 1, 31)    # schedule extends one month past ASOF (gives 'Pending' EMIs)

CITIES = {  # city -> region
    "Hyderabad": "South", "Bengaluru": "South", "Chennai": "South",
    "Mumbai": "West", "Pune": "West", "Ahmedabad": "West",
    "Delhi": "North", "Jaipur": "North", "Lucknow": "North", "Kolkata": "East"}
AREAS = ["Central", "Riverside"]
FIRST = ["Aarav","Vivaan","Aditya","Arjun","Rohan","Karan","Rahul","Vikram","Siddharth","Nikhil","Manoj","Suresh",
         "Anil","Deepak","Harish","Imran","Farhan","Gurpreet","Naveen","Pranav","Ananya","Diya","Isha","Kavya",
         "Meera","Neha","Priya","Riya","Sneha","Shreya","Pooja","Lakshmi","Divya","Anjali","Swati","Nandini",
         "Rekha","Sunita","Farah","Tanvi"]
LAST = ["Sharma","Reddy","Iyer","Nair","Patel","Gupta","Singh","Khan","Das","Mehta","Joshi","Kulkarni","Rao",
        "Menon","Chatterjee","Bose","Verma","Agarwal","Pillai","Naidu","Shetty","Kapoor","Malhotra","Banerjee",
        "Desai","Chopra","Saxena","Mishra","Yadav","Thakur","Bhat","Hegde","Goud","Varma","Sethi","Rathod",
        "Tiwari","Pandey","Jain","Ansari"]

def add_months(d, k):
    m = d.month - 1 + k
    return dt.datetime(d.year + m // 12, m % 12 + 1, min(d.day, 28))

def emi(p, rate, n):
    r = rate / 1200
    return round(p * r / (1 - (1 + r) ** -n), 2)

# ----------------------------------------------------------------------------------------------
def build_clean_data(n_cust, n_loan, n_rep, rng):
    # ---- Branches (20, two per city) ----
    br = []
    for c, reg in CITIES.items():
        for a in AREAS:
            br.append((c, reg, f"{c} {a}"))
    br = br[:20]
    branches = pd.DataFrame([(f"B{i+1:02d}", n, c, r) for i, (c, r, n) in enumerate(br)],
                            columns=["Branch_ID", "Branch_Name", "City", "Region"])
    # ---- Customers ----
    combos = [(f, l) for f in FIRST for l in LAST]
    rng.shuffle(combos)
    emp_types = ["Salaried", "Self-Employed", "Business Owner", "Retired"]
    emp_w = [55, 20, 15, 10]
    prof = {"Salaried": (55000, 0.45, 18000, 250000, 23, 58), "Self-Employed": (60000, 0.5, 20000, 300000, 25, 60),
            "Business Owner": (110000, 0.5, 40000, 450000, 30, 65), "Retired": (30000, 0.4, 12000, 90000, 60, 75)}
    rows = []
    for i in range(n_cust):
        e = rng.choices(emp_types, emp_w)[0]
        mu, sg, lo, hi, a0, a1 = prof[e]
        inc = int(round(min(hi, max(lo, rng.lognormvariate(np.log(mu), sg))) / 500) * 500)
        city = rng.choice(list(CITIES))
        b = rng.choice(branches[branches.City == city].Branch_ID.tolist())
        f, l = combos[i % len(combos)]
        rows.append((f"C{i+1:04d}", f"{f} {l}", rng.randint(a0, a1), e, inc, city, b))
    cust = pd.DataFrame(rows, columns=["Customer_ID", "Customer_Name", "Age", "Employment_Type",
                                       "Monthly_Income", "City", "Branch_ID"])
    # ---- Loans ----
    w = np.random.default_rng(rng.randint(0, 10**6)).exponential(1, n_cust)
    picks = np.random.default_rng(rng.randint(0, 10**6)).choice(n_cust, n_loan, p=w / w.sum())
    spec = {"Personal": ((50000, 1500000), 18, [12, 24, 36, 48, 60], (10.5, 16.0), 10000),
            "Vehicle": ((300000, 2500000), 30, [24, 36, 48, 60, 84], (8.5, 12.0), 10000),
            "Home": ((1500000, 15000000), 90, [120, 180, 240, 300], (8.0, 9.75), 50000)}
    window_start_guess = dt.datetime(2025, 12, 1)   # approved loans must still be running at the latest possible window start
    L = []
    for ci in picks:
        c = cust.iloc[ci]
        t = rng.choices(["Personal", "Vehicle", "Home"], [45, 30, 25])[0]
        if t == "Home" and c.Monthly_Income < 40000:
            t = rng.choice(["Personal", "Vehicle"])
        (amin, amax), mult, tenures, (r0, r1), step = spec[t]
        hi = max(amin + step, min(amax, c.Monthly_Income * mult))
        amt = int(round(rng.uniform(amin, hi) / step) * step)
        ten = rng.choice(tenures)
        rate = round(rng.uniform(r0, r1) * 4) / 4
        status = rng.choices(["Approved", "Rejected", "Pending"], [70, 15, 15])[0]
        while True:
            if status == "Pending":
                d = dt.datetime(2025, 9, 1) + dt.timedelta(days=rng.randint(0, 105))
            else:
                d = dt.datetime(2023, 1, 1) + dt.timedelta(days=rng.randint(0, 1002))
            # approved loans must still be running inside the repayment window
            if status != "Approved" or add_months(d, ten + 1) > window_start_guess:
                break
        L.append((c.Customer_ID, t, amt, rate, ten, emi(amt, rate, ten), d, status, c.Branch_ID))
    loans = pd.DataFrame(L, columns=["Customer_ID", "Loan_Type", "Loan_Amount", "Interest_Rate",
                                     "Loan_Tenure_Months", "EMI_Amount", "Application_Date", "Loan_Status", "Branch_ID"])
    loans = loans.sort_values("Application_Date", kind="stable").reset_index(drop=True)
    loans.insert(0, "Loan_ID", [f"L{i+1:04d}" for i in range(len(loans))])
    # ---- Repayments ----
    appr = loans[loans.Loan_Status == "Approved"]
    def schedule(row):
        first = add_months(row.Application_Date, 1)
        return [add_months(first, k) for k in range(row.Loan_Tenure_Months)
                if add_months(first, k) <= SCHED_END]
    sched = {r.Loan_ID: schedule(r) for r in appr.itertuples()}
    ws = dt.datetime(2025, 12, 1)
    while True:
        pool = {k: [d for d in v if d >= ws] for k, v in sched.items()}
        if sum(len(v) for v in pool.values()) >= n_rep or ws.year < 2023:
            break
        ws = add_months(ws, -1)
    excess = sum(len(v) for v in pool.values()) - n_rep
    while excess > 0:                                   # trim oldest EMIs of random loans (keep >=1 each)
        k = rng.choice([k for k, v in pool.items() if len(v) > 1])
        pool[k].pop(0); excess -= 1
    # behaviour profiles (branch / loan-type / employment bias -> uneven risk across the bank)
    bmult = {"B05": 2.4, "B12": 2.0, "B17": 2.2}
    tmult = {"Personal": 1.5, "Vehicle": 1.0, "Home": 0.6}
    emp = cust.set_index("Customer_ID").Employment_Type.to_dict()
    R = []
    for r in appr.itertuples():
        pp = 0.07 * bmult.get(r.Branch_ID, 1) * tmult[r.Loan_Type] * (1.3 if emp[r.Customer_ID] == "Self-Employed" else 1)
        x = rng.random()
        prof_ = "poor" if x < pp else ("moderate" if x < pp + 0.2 else "good")
        trouble = ws + dt.timedelta(days=rng.randint(0, max(1, (ASOF - ws).days - 45)))
        for d in pool[r.Loan_ID]:
            if d > ASOF:
                out = "pending"
            elif prof_ == "good":
                out = rng.choices(["ontime", "late"], [88, 12])[0]
            elif prof_ == "moderate":
                out = rng.choices(["ontime", "late", "partial", "missed", "recovered"], [66, 20, 6, 3, 5])[0]
            else:
                out = rng.choices(["missed", "partial", "late", "ontime"], [70, 15, 10, 5])[0] if d >= trouble \
                    else rng.choices(["ontime", "late"], [75, 25])[0]
            paid, pdate, lab = 0.0, None, "Pending"
            if out == "ontime":
                paid, pdate, lab = r.EMI_Amount, d - dt.timedelta(days=rng.randint(0, 3)), "Paid"
            elif out == "late":
                lag = rng.randint(1, 30) if rng.random() < .8 else rng.randint(31, 45)
                paid, pdate, lab = r.EMI_Amount, d + dt.timedelta(days=lag), "Late"
                if pdate > ASOF:
                    paid, pdate, lab = 0.0, None, "Missed"
            elif out == "recovered":               # missed EMI settled long after the due date
                paid, pdate, lab = r.EMI_Amount, d + dt.timedelta(days=rng.randint(46, 150)), "Late"
                if pdate > ASOF:
                    paid, pdate, lab = 0.0, None, "Missed"
            elif out == "partial":
                paid = round(r.EMI_Amount * rng.uniform(.3, .9), 2)
                pdate, lab = min(ASOF, d + dt.timedelta(days=rng.randint(0, 20))), "Partial"
            elif out == "missed":
                lab = "Missed"
            R.append((r.Loan_ID, d, pdate, r.EMI_Amount, paid, lab))
    rep = pd.DataFrame(R, columns=["Loan_ID", "Due_Date", "Payment_Date", "Amount_Due", "Amount_Paid", "Payment_Status"])
    rep = rep.sort_values(["Due_Date", "Loan_ID"], kind="stable").reset_index(drop=True)
    rep.insert(0, "Repayment_ID", [f"R{i+1:05d}" for i in range(len(rep))])
    return cust, loans, rep, branches

# ----------------------------------------------------------------------------------------------
# Controlled data-quality issues
# ----------------------------------------------------------------------------------------------
def inject_issues(cust, loans, rep, branches, rng):
    log = []
    def tag(df):
        df = df.copy(); df["_uid"] = range(len(df)); return df
    cust, loans, rep, branches = map(tag, (cust, loans, rep, branches))
    nxt = {"c": len(cust), "l": len(loans), "r": len(rep)}
    # dates must be 'object' columns so that text dates can be mixed in (pandas would otherwise re-parse them)
    loans["Application_Date"] = loans["Application_Date"].astype(object)
    for col in ("Due_Date", "Payment_Date"): rep[col] = rep[col].astype(object)
    DATE_FMTS = ["%d/%m/%Y", "%b %d, %Y", "%Y.%m.%d"]

    def entry(sheet, uid, col, kind, why, before, after):
        log.append(dict(sheet=sheet, uid=uid, column=col, issue=kind, why=why, before=before, after=after))

    def take(df, n, pool):
        ids = [u for u in pool if u in set(df._uid)][:n]
        for u in ids: pool.remove(u)
        return ids
    def pools(df):
        p = df._uid.tolist(); rng.shuffle(p); return p

    # ---------- Customers ----------
    pc = pools(cust); ix = lambda u: cust.index[cust._uid == u][0]
    for u in pc[:0]: pass
    def pick(pool, n): 
        out = pool[:n]; del pool[:n]; return out
    for u in pick(pc, 10):
        i = ix(u); entry("Customer_Details", u, "Age", "Missing value", "Segment/age analysis would drop or mis-group the customer", cust.at[i, "Age"], ""); cust.at[i, "Age"] = np.nan
    for u in pick(pc, 6):
        i = ix(u); v = rng.choice([0, 5, 15, 150, 999, -3]); entry("Customer_Details", u, "Age", "Invalid age", "Impossible age distorts age-group averages and eligibility checks", cust.at[i, "Age"], v); cust.at[i, "Age"] = v
    for u in pick(pc, 14):
        i = ix(u); entry("Customer_Details", u, "Monthly_Income", "Missing value", "Income segment cannot be assigned; averages are biased", cust.at[i, "Monthly_Income"], ""); cust.at[i, "Monthly_Income"] = np.nan
    for u in pick(pc, 5):
        i = ix(u); v = rng.choice([0, -25000, 5000000, 9999999, 7500000]); entry("Customer_Details", u, "Monthly_Income", "Unusual numeric value", "Extreme/negative income inflates averages and mis-segments customers", cust.at[i, "Monthly_Income"], v); cust.at[i, "Monthly_Income"] = v
    for u in pick(pc, 8):
        i = ix(u); entry("Customer_Details", u, "City", "Missing value", "City-level reports would show a blank location", cust.at[i, "City"], ""); cust.at[i, "City"] = np.nan
    for u in pick(pc, 9):
        i = ix(u); entry("Customer_Details", u, "Employment_Type", "Missing value", "Employment-based analysis loses the record", cust.at[i, "Employment_Type"], ""); cust.at[i, "Employment_Type"] = np.nan
    for u in pick(pc, 5):
        i = ix(u); entry("Customer_Details", u, "Customer_Name", "Missing value", "Customer cannot be identified", cust.at[i, "Customer_Name"], ""); cust.at[i, "Customer_Name"] = np.nan
    var_city = {"Hyderabad": ["hyderabad", "HYDERABAD", "Hyd"], "Bengaluru": ["Bangalore", "bengaluru", "Bengaluru "],
                "Mumbai": ["mumbai", "Bombay"], "Delhi": ["New Delhi", "DELHI"], "Chennai": ["chennai "], "Pune": ["pune", "PUNE"],
                "Kolkata": ["kolkata", "KOLKATA"], "Jaipur": ["jaipur"], "Lucknow": ["LUCKNOW"], "Ahmedabad": ["ahmedabad "]}
    for u in pick(pc, 30):
        i = ix(u); c = cust.at[i, "City"]
        if isinstance(c, str):
            v = rng.choice(var_city[c]); entry("Customer_Details", u, "City", "Inconsistent label", "Same city counted as several cities in visuals", c, v); cust.at[i, "City"] = v
    var_emp = {"Salaried": ["salaried", "SALARIED", "Salaried "], "Self-Employed": ["Self Employed", "self-employed", "SELF EMPLOYED"],
               "Business Owner": ["business owner", "Business  Owner", "BUSINESS OWNER"], "Retired": ["retired", "RETIRED"]}
    for u in pick(pc, 30):
        i = ix(u); e = cust.at[i, "Employment_Type"]
        if isinstance(e, str):
            v = rng.choice(var_emp[e]); entry("Customer_Details", u, "Employment_Type", "Inconsistent label", "Same employment type split into several groups", e, v); cust.at[i, "Employment_Type"] = v
    for u in pick(pc, 6):
        i = ix(u); old = cust.at[i, "Customer_ID"]; v = rng.choice([old.lower(), " " + old, old + " "])
        entry("Customer_Details", u, "Customer_ID", "Inconsistent ID format", "Lookups/relationships fail because the key does not match exactly", old, v); cust.at[i, "Customer_ID"] = v
    dup_src = pick(pc, 12)
    dups = []
    for u in dup_src:
        r = cust.loc[ix(u)].copy(); r["_uid"] = nxt["c"]; nxt["c"] += 1
        r["Customer_ID"] = str(r["Customer_ID"]).strip().upper()
        if rng.random() < .5 and isinstance(r["City"], str): r["City"] = r["City"].lower()
        if rng.random() < .4: r["Monthly_Income"] = np.nan
        dups.append(r)
        entry("Customer_Details", int(r["_uid"]), "Customer_ID", "Duplicate customer record", "Customer, loan and income totals are double counted", "", r["Customer_ID"])
    cust = pd.concat([cust, pd.DataFrame(dups)], ignore_index=True)
    cust["_k"] = [float(i) for i in range(len(cust))]
    cust.loc[len(cust) - len(dups):, "_k"] = [rng.uniform(0, len(cust)) for _ in dups]
    cust = cust.sort_values("_k").drop(columns="_k").reset_index(drop=True)

    # ---------- Branch (light) ----------
    for u in rng.sample(branches._uid.tolist(), 2):
        i = branches.index[branches._uid == u][0]; old = branches.at[i, "Branch_Name"]
        entry("Branch_Details", u, "Branch_Name", "Stray whitespace", "Trailing spaces break text matching", old, old + "  "); branches.at[i, "Branch_Name"] = old + "  "

    # ---------- Loans ----------
    pl = pools(loans); ix = lambda u: loans.index[loans._uid == u][0]
    tv = {"Personal": ["personal loan", "PERSONAL", "Personal Loan"], "Home": ["home", "HOME LOAN", "Home Loan"], "Vehicle": ["Vehicle Loan", "veh", "VEHICLE"]}
    sv = {"Approved": ["approved", "APPROVED", "Apprvd"], "Rejected": ["rejected", "REJECTED", "Declined"], "Pending": ["pending", "PENDING", "In Review"]}
    for u in pick(pl, 30):
        i = ix(u); t = loans.at[i, "Loan_Type"]; v = rng.choice(tv[t]); entry("Loan_Applications", u, "Loan_Type", "Inconsistent label", "Loan categories split into several groups", t, v); loans.at[i, "Loan_Type"] = v
    for u in pick(pl, 45):
        i = ix(u); s = loans.at[i, "Loan_Status"]; v = rng.choice(sv[s]); entry("Loan_Applications", u, "Loan_Status", "Inconsistent label", "Approved/rejected/pending counts understated", s, v); loans.at[i, "Loan_Status"] = v
    for u in pick(pl, 8):
        i = ix(u); entry("Loan_Applications", u, "Interest_Rate", "Missing value", "Interest-based analysis incomplete", loans.at[i, "Interest_Rate"], ""); loans.at[i, "Interest_Rate"] = np.nan
    for u in pick(pl, 6):
        i = ix(u); entry("Loan_Applications", u, "Branch_ID", "Missing value", "Loan cannot be attributed to a branch", loans.at[i, "Branch_ID"], ""); loans.at[i, "Branch_ID"] = np.nan
    for u in pick(pl, 5):
        i = ix(u); old = loans.at[i, "Loan_Amount"]; v = rng.choice([-old, 0, old * 100]); entry("Loan_Applications", u, "Loan_Amount", "Unusual numeric value", "Negative/extreme loan amount distorts totals and averages", old, v); loans.at[i, "Loan_Amount"] = v
    for u in pick(pl, 4):
        i = ix(u); old = loans.at[i, "Customer_ID"]; v = old.replace("0", "O", 1)
        entry("Loan_Applications", u, "Customer_ID", "Inconsistent ID format", "Letter 'O' instead of zero - loan fails to join to customer", old, v); loans.at[i, "Customer_ID"] = v
    for u in pick(pl, 6):
        i = ix(u); old = loans.at[i, "Customer_ID"]; v = rng.choice([old.lower(), " " + old])
        entry("Loan_Applications", u, "Customer_ID", "Inconsistent ID format", "Case/space mismatch breaks relationships", old, v); loans.at[i, "Customer_ID"] = v
    for u in pick(pl, 40):
        i = ix(u); d = loans.at[i, "Application_Date"]; f = rng.choice(DATE_FMTS); v = d.strftime(f)
        entry("Loan_Applications", u, "Application_Date", "Inconsistent date format", "Text dates are ignored by time-series charts / sort wrongly", d.strftime("%Y-%m-%d"), v); loans.at[i, "Application_Date"] = v
    ld = []
    for u in pick(pl, 4):
        r = loans.loc[ix(u)].copy(); r["_uid"] = nxt["l"]; nxt["l"] += 1; ld.append(r)
        entry("Loan_Applications", int(r["_uid"]), "Loan_ID", "Duplicate loan record", "Loan count and amount double counted", "", r["Loan_ID"])
    loans = pd.concat([loans, pd.DataFrame(ld)], ignore_index=True)
    loans["_k"] = [float(i) for i in range(len(loans))]
    loans.loc[len(loans) - len(ld):, "_k"] = [rng.uniform(0, len(loans)) for _ in ld]
    loans = loans.sort_values("_k").drop(columns="_k").reset_index(drop=True)

    # ---------- Repayments ----------
    pr = pools(rep); ix = lambda u: rep.index[rep._uid == u][0]
    rv = {"Paid": ["paid", "PAID", "Paid "], "Late": ["late", "LATE", "Paid Late"], "Partial": ["Part Paid", "partial", "PARTIAL"],
          "Missed": ["Not Paid", "missed", "MISSED"], "Pending": ["pending", "PENDING", "Upcoming"]}
    for u in pick(pr, 100):
        i = ix(u); s = rep.at[i, "Payment_Status"]; v = rng.choice(rv[s]); entry("Repayment_History", u, "Payment_Status", "Inconsistent label", "Status counts split across spellings", s, v); rep.at[i, "Payment_Status"] = v
    for u in pick(pr, 15):
        i = ix(u); entry("Repayment_History", u, "Payment_Status", "Missing value", "Status unknown; must be derived from amounts/dates", rep.at[i, "Payment_Status"], ""); rep.at[i, "Payment_Status"] = np.nan
    paid_rows = [u for u in pr if rep.at[ix(u), "Amount_Paid"] > 0 and rep.at[ix(u), "Amount_Paid"] >= rep.at[ix(u), "Amount_Due"] and pd.notna(rep.at[ix(u), "Payment_Date"])]
    for u in paid_rows[:8]:
        i = ix(u); pr.remove(u); entry("Repayment_History", u, "Payment_Date", "Missing value", "Overdue days cannot be calculated for a paid EMI", rep.at[i, "Payment_Date"].strftime("%Y-%m-%d"), ""); rep.at[i, "Payment_Date"] = pd.NaT
    for u in paid_rows[8:14]:
        i = ix(u); pr.remove(u); entry("Repayment_History", u, "Amount_Paid", "Missing value", "Repayments received understated; EMI looks unpaid", rep.at[i, "Amount_Paid"], ""); rep.at[i, "Amount_Paid"] = np.nan
    for u in paid_rows[14:17]:
        i = ix(u); pr.remove(u); old = rep.at[i, "Amount_Paid"]; entry("Repayment_History", u, "Amount_Paid", "Unusual numeric value", "Negative payment reduces total collections", old, -old); rep.at[i, "Amount_Paid"] = -old
    for u in pick(pr, 3):
        i = ix(u); old = rep.at[i, "Amount_Due"]; entry("Repayment_History", u, "Amount_Due", "Unusual numeric value", "Amount due 10x the EMI inflates outstanding balance", old, old * 10); rep.at[i, "Amount_Due"] = round(old * 10, 2)
    for col, n in (("Due_Date", 25), ("Payment_Date", 30)):
        for u in pick(pr, n):
            i = ix(u); d = rep.at[i, col]
            if pd.isna(d): continue
            v = d.strftime(rng.choice(DATE_FMTS)); entry("Repayment_History", u, col, "Inconsistent date format", "Text dates break overdue-day calculations", d.strftime("%Y-%m-%d"), v); rep.at[i, col] = v
    for u in pick(pr, 5):
        i = ix(u); old = rep.at[i, "Loan_ID"]; v = rng.choice([old.lower(), old + " "]); entry("Repayment_History", u, "Loan_ID", "Inconsistent ID format", "Repayment fails to join to its loan", old, v); rep.at[i, "Loan_ID"] = v
    rd = []
    for u in pick(pr, 5):
        r = rep.loc[ix(u)].copy(); r["_uid"] = nxt["r"]; nxt["r"] += 1; rd.append(r)
        entry("Repayment_History", int(r["_uid"]), "Repayment_ID", "Duplicate repayment record", "Amount due/paid double counted", "", r["Repayment_ID"])
    rep = pd.concat([rep, pd.DataFrame(rd)], ignore_index=True)
    rep["_k"] = [float(i) for i in range(len(rep))]
    rep.loc[len(rep) - len(rd):, "_k"] = [rng.uniform(0, len(rep)) for _ in rd]
    rep = rep.sort_values("_k").drop(columns="_k").reset_index(drop=True)

    # excel row of every logged cell (header = row 1)
    rows = {}
    for name, df in (("Customer_Details", cust), ("Loan_Applications", loans), ("Repayment_History", rep), ("Branch_Details", branches)):
        for pos, u in enumerate(df._uid): rows[(name, int(u))] = pos + 2
    for e in log: e["row"] = rows[(e["sheet"], int(e["uid"]))]
    ids = {}
    for name, df, idc in (("Customer_Details", cust, "Customer_ID"), ("Loan_Applications", loans, "Loan_ID"),
                          ("Repayment_History", rep, "Repayment_ID"), ("Branch_Details", branches, "Branch_ID")):
        for pos, (u, v) in enumerate(zip(df._uid, df[idc])): ids[(name, int(u))] = str(v).strip()
    for e in log: e["record_id"] = ids[(e["sheet"], int(e["uid"]))]
    drop = lambda d: d.drop(columns="_uid")
    return drop(cust), drop(loans), drop(rep), drop(branches), log

# ----------------------------------------------------------------------------------------------
def validate_clean(cust, loans, rep, branches):
    """Pre-export checks on the *clean* data (optional challenge: automated validation)."""
    assert cust.Customer_ID.is_unique and loans.Loan_ID.is_unique and rep.Repayment_ID.is_unique and branches.Branch_ID.is_unique
    assert loans.Customer_ID.isin(cust.Customer_ID).all() and rep.Loan_ID.isin(loans.Loan_ID).all()
    assert loans.Branch_ID.isin(branches.Branch_ID).all() and cust.Branch_ID.isin(branches.Branch_ID).all()
    assert cust.isna().sum().sum() == 0 and loans.isna().sum().sum() == 0

def write_workbook(path, sheets):
    from openpyxl.styles import Font, PatternFill, Alignment
    with pd.ExcelWriter(path, engine="openpyxl", datetime_format="yyyy-mm-dd", date_format="yyyy-mm-dd") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            for c in ws[1]:
                c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F3864")
                c.alignment = Alignment(horizontal="center")
            ws.freeze_panes = "A2"
            for col in ws.columns:
                w = max(len(str(c.value)) if c.value is not None else 0 for c in list(col)[:300])
                ws.column_dimensions[col[0].column_letter].width = min(max(w + 3, 12), 34)

def write_issue_note(path, log, counts):
    df = pd.DataFrame(log)
    summ = df.groupby(["sheet", "column", "issue"]).agg(Count=("uid", "count"), Why=("why", "first")).reset_index()
    with open(path, "w", encoding="utf-8") as f:
        f.write("# Data-Quality Issues Intentionally Introduced (Raw Workbook)\n\n")
        f.write("Generated by `Python/generate_banking_data.py`. Issues were injected on top of "
                f"{counts['c']} / {counts['l']} / {counts['r']} valid customer / loan / repayment records "
                "(extra duplicate rows are added on top of the base volumes).\n\n")
        f.write("## Summary\n\n| Sheet | Column | Issue type | Count | Why it causes incorrect reporting |\n|---|---|---|---|---|\n")
        for r in summ.itertuples(): f.write(f"| {r.sheet} | {r.column} | {r.issue} | {r.Count} | {r.Why} |\n")
        f.write("\n## Location of every issue (Excel row numbers in `Banking_Risk_Analysis_Raw.xlsx`)\n\n")
        f.write("| Sheet | Excel row | Record ID | Column | Issue | Original value | Value in raw file |\n|---|---|---|---|---|---|---|\n")
        for r in sorted(log, key=lambda e: (e["sheet"], e["row"])):
            b = "" if r["before"] is None or (isinstance(r["before"], float) and np.isnan(r["before"])) else r["before"]
            f.write(f"| {r['sheet']} | {r['row']} | {r['record_id']} | {r['column']} | {r['issue']} | {b} | {r['after']} |\n")

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--customers", type=int, default=500); ap.add_argument("--loans", type=int, default=700)
    ap.add_argument("--repayments", type=int, default=3000); ap.add_argument("--seed", type=int, default=42)
    ap.add_argument("--out", default=os.path.join(os.path.dirname(__file__), "..", "Excel", "Banking_Risk_Analysis_Raw.xlsx"))
    a = ap.parse_args()
    rng = random.Random(a.seed); np.random.seed(a.seed)
    cust, loans, rep, br = build_clean_data(a.customers, a.loans, a.repayments, rng)
    validate_clean(cust, loans, rep, br)
    print(f"Clean data OK: {len(cust)} customers, {len(loans)} loans, {len(rep)} repayments, {len(br)} branches")
    cust, loans, rep, br, log = inject_issues(cust, loans, rep, br, rng)
    os.makedirs(os.path.dirname(a.out), exist_ok=True)
    write_workbook(a.out, {"Customer_Details": cust, "Loan_Applications": loans, "Repayment_History": rep, "Branch_Details": br})
    note = os.path.join(os.path.dirname(a.out), "..", "Documentation", "Data_Quality_Issues_Introduced.md")
    os.makedirs(os.path.dirname(note), exist_ok=True)
    write_issue_note(note, log, dict(c=a.customers, l=a.loans, r=a.repayments))
    print(f"Raw rows: customers={len(cust)}, loans={len(loans)}, repayments={len(rep)}, branches={len(br)}; issues logged={len(log)}")
    print("Saved", os.path.abspath(a.out))

if __name__ == "__main__":
    main()
