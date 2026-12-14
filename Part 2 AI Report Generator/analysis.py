import pandas as pd
import numpy as np

AS_OF_DATE = pd.Timestamp("2025-12-31")

def prepare_data(data):
    customers = data["Customer Cleaning"].copy()
    loans = data["Loan Cleaning"].copy()
    repayments = data["Repayment History Cleaning"].copy()
    branches = data["Branch Cleaning"].copy()
    for frame, cols in [
        (loans, ["Loan_Amount", "EMI_Amount"]),
        (repayments, ["Amount_Due", "Amount_Paid", "Outstanding Amount", "Overdue Days"])
    ]:
        for col in cols:
            if col in frame:
                frame[col] = pd.to_numeric(frame[col], errors="coerce").fillna(0)
    loans["Application_Date"] = pd.to_datetime(loans["Application_Date"], errors="coerce")
    repayments["Due_Date"] = pd.to_datetime(repayments["Due_Date"], errors="coerce")
    repayments["Payment_Date"] = pd.to_datetime(repayments["Payment_Date"], errors="coerce")
    return customers, loans, repayments, branches

def _approved_portfolio(data):
    customers, loans, repayments, branches = prepare_data(data)
    approved = loans[loans["Loan_Status"].astype(str).str.strip().str.lower().eq("approved")].copy()
    # Repayment extract contains only approved loans, as defined in Part 1.
    due = repayments[repayments["Due_Date"].le(AS_OF_DATE)].copy()
    return customers, approved, due, branches

def calculate_financial_kpis(data):
    customers, approved, due, branches = _approved_portfolio(data)
    due["Outstanding Amount"] = pd.to_numeric(due["Outstanding Amount"], errors="coerce").fillna(0).clip(lower=0)
    total_due = due["Amount_Due"].sum()
    paid = due["Amount_Paid"].sum()
    outstanding = due["Outstanding Amount"].sum()
    loan_overdue = due.groupby("Loan_ID")["Outstanding Amount"].sum()
    overdue_count = int((loan_overdue > 0.005).sum())
    applications = data["Loan Cleaning"]["Loan_ID"].nunique()
    return {
        "Total Customers": int(customers["Customer_ID"].nunique()),
        "Total Applications": int(applications),
        "Total Loans": int(approved["Loan_ID"].nunique()),
        "Total Loan Amount": round(float(approved["Loan_Amount"].sum()), 2),
        "Average Loan Amount": round(float(approved["Loan_Amount"].mean()), 2) if len(approved) else 0,
        "Repayments Received": round(float(paid), 2),
        "Amount Due": round(float(total_due), 2),
        "Outstanding Amount": round(float(outstanding), 2),
        "Collection Rate": round(float(paid / total_due * 100), 2) if total_due else 0,
        "Overdue Loan Count": overdue_count,
        "Overdue Loan Percentage": round(overdue_count / approved["Loan_ID"].nunique() * 100, 2) if len(approved) else 0,
    }

def _loan_level(data):
    customers, approved, due, branches = _approved_portfolio(data)
    repayment = due.groupby("Loan_ID").agg(
        Repayments_Received=("Amount_Paid", "sum"),
        Outstanding_Amount=("Outstanding Amount", "sum"),
        Repayment_Records=("Repayment_ID", "count"),
        Missed_EMIs=("Payment_Status", lambda s: int(s.astype(str).str.lower().eq("missed").sum())),
        Late_EMIs=("Payment_Status", lambda s: int(s.astype(str).str.lower().eq("late").sum())),
    ).reset_index()
    result = approved.merge(repayment, on="Loan_ID", how="left")
    for c in ["Repayments_Received", "Outstanding_Amount", "Repayment_Records", "Missed_EMIs", "Late_EMIs"]:
        result[c] = result[c].fillna(0)
    result["Overdue_Flag"] = (result["Outstanding_Amount"] > 0.005).astype(int)
    return result, customers, branches, due

def generate_branch_summary(data):
    loan_data, customers, branches, due = _loan_level(data)
    branch = loan_data.merge(branches[["Branch_ID","Branch_Name","City","Region"]], on="Branch_ID", how="left", suffixes=("","_branch"))
    summary = branch.groupby(["Branch_ID","Branch_Name","City","Region"], dropna=False).agg(
        Total_Loans=("Loan_ID","nunique"), Total_Loan_Amount=("Loan_Amount","sum"),
        Repayments_Received=("Repayments_Received","sum"), Outstanding_Amount=("Outstanding_Amount","sum"),
        Overdue_Loans=("Overdue_Flag","sum")
    ).reset_index()
    return summary.round({"Total_Loan_Amount":2,"Repayments_Received":2,"Outstanding_Amount":2})

def generate_loan_category_summary(data):
    loan_data, customers, branches, due = _loan_level(data)
    summary = loan_data.groupby("Loan_Type").agg(
        Total_Loans=("Loan_ID","nunique"), Total_Loan_Amount=("Loan_Amount","sum"),
        Repayments_Received=("Repayments_Received","sum"), Outstanding_Amount=("Outstanding_Amount","sum"),
        Overdue_Loans=("Overdue_Flag","sum")
    ).reset_index()
    return summary.round({"Total_Loan_Amount":2,"Repayments_Received":2,"Outstanding_Amount":2})

def generate_monthly_loan_summary(data):
    customers, loans, repayments, branches = prepare_data(data)
    approved = loans[loans["Loan_Status"].astype(str).str.lower().eq("approved")].copy()
    approved["Month"] = approved["Application_Date"].dt.to_period("M").astype(str)
    return approved.dropna(subset=["Application_Date"]).groupby("Month").agg(
        Total_Loans=("Loan_ID","nunique"), Total_Loan_Amount=("Loan_Amount","sum")
    ).reset_index().sort_values("Month")

def get_risk_summary(data):
    customers, approved, due, branches = _approved_portfolio(data)
    due = due.copy()
    due["Risk Category"] = due["Risk Category"].fillna("Review Required").replace({"Review Date":"Review Required"})
    return due.groupby("Risk Category", dropna=False).agg(
        Repayment_Records=("Repayment_ID","count"),
        Outstanding_Amount=("Outstanding Amount","sum")
    ).reset_index().round({"Outstanding_Amount":2})

def generate_financial_insights(kpis, branch_summary, category_summary, monthly_summary):
    insights=[]
    if not category_summary.empty:
        row=category_summary.loc[category_summary["Total_Loan_Amount"].idxmax()]
        insights.append({"Insight":"Largest Approved Loan Category","Finding":f"{row['Loan_Type']} loans have the largest approved portfolio value at ₹{row['Total_Loan_Amount']:,.2f}."})
    if not branch_summary.empty:
        row=branch_summary.loc[branch_summary["Outstanding_Amount"].idxmax()]
        insights.append({"Insight":"Highest Outstanding Branch","Finding":f"{row['Branch_Name']} has the highest due-but-unpaid instalment balance at ₹{row['Outstanding_Amount']:,.2f}."})
    if not category_summary.empty:
        row=category_summary.loc[category_summary["Overdue_Loans"].idxmax()]
        insights.append({"Insight":"Most Overdue Loans by Category","Finding":f"{row['Loan_Type']} has {int(row['Overdue_Loans'])} approved loans with at least one outstanding instalment."})
    if not monthly_summary.empty:
        row=monthly_summary.loc[monthly_summary["Total_Loans"].idxmax()]
        insights.append({"Insight":"Peak Approved Application Month","Finding":f"{row['Month']} has the highest approved-loan count ({int(row['Total_Loans'])})."})
    insights.append({"Insight":"Collection Performance","Finding":f"The collection rate on instalments due on or before 31-Dec-2025 is {kpis['Collection Rate']:.1f}%. Future-due Pending instalments are excluded."})
    insights.append({"Insight":"Portfolio Overdue Share","Finding":f"{kpis['Overdue Loan Count']} of {kpis['Total Loans']} approved loans ({kpis['Overdue Loan Percentage']:.1f}%) have a positive outstanding balance on due instalments."})
    return insights

def analyze_financial_data(data):
    kpis=calculate_financial_kpis(data)
    branch=generate_branch_summary(data)
    category=generate_loan_category_summary(data)
    monthly=generate_monthly_loan_summary(data)
    risk=get_risk_summary(data)
    insights=generate_financial_insights(kpis,branch,category,monthly)
    return {"kpis":kpis,"branch_summary":branch,"loan_category_summary":category,
            "monthly_loan_summary":monthly,"risk_summary":risk,"financial_insights":insights}
