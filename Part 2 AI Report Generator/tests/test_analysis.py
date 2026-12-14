import pandas as pd
from analysis import analyze_financial_data, calculate_financial_kpis

def sample_data():
    customers = pd.DataFrame([
        {"Customer_ID":"C0001","Customer_Name":"Test One","Age":30,"Employment_Type":"Salaried","Monthly_Income":50000,"City":"Hyderabad","Branch_ID":"B01"},
        {"Customer_ID":"C0002","Customer_Name":"Test Two","Age":40,"Employment_Type":"Self-Employed","Monthly_Income":60000,"City":"Mumbai","Branch_ID":"B02"},
    ])
    loans = pd.DataFrame([
        {"Loan_ID":"L0001","Customer_ID":"C0001","Loan_Type":"Personal","Loan_Amount":100000,"Interest_Rate":12,"Loan_Tenure_Months":24,"EMI_Amount":4700,"Application_Date":"2025-01-01","Loan_Status":"Approved","Branch_ID":"B01"},
        {"Loan_ID":"L0002","Customer_ID":"C0002","Loan_Type":"Vehicle","Loan_Amount":200000,"Interest_Rate":10,"Loan_Tenure_Months":36,"EMI_Amount":6450,"Application_Date":"2025-02-01","Loan_Status":"Rejected","Branch_ID":"B02"},
    ])
    repayments = pd.DataFrame([
        {"Repayment_ID":"R00001","Loan_ID":"L0001","Due_Date":"2025-12-01","Payment_Date":"2025-12-03","Amount_Due":4700,"Amount_Paid":3000,"Payment_Status":"Partial","Outstanding Amount":1700,"Overdue Days":2,"Late Payment Flag":1,"Risk Category":"Low"},
        {"Repayment_ID":"R00002","Loan_ID":"L0001","Due_Date":"2026-01-01","Payment_Date":None,"Amount_Due":4700,"Amount_Paid":0,"Payment_Status":"Pending","Outstanding Amount":4700,"Overdue Days":0,"Late Payment Flag":0,"Risk Category":"Low"},
    ])
    branches = pd.DataFrame([
        {"Branch_ID":"B01","Branch_Name":"Hyderabad Central","City":"Hyderabad","Region":"South"},
        {"Branch_ID":"B02","Branch_Name":"Mumbai Central","City":"Mumbai","Region":"West"},
    ])
    return {
        "Customer Cleaning":customers,
        "Loan Cleaning":loans,
        "Repayment History Cleaning":repayments,
        "Branch Cleaning":branches,
    }

def test_kpis_use_approved_loans_and_due_repayments_only():
    kpis=calculate_financial_kpis(sample_data())
    assert kpis["Total Customers"] == 2
    assert kpis["Total Applications"] == 2
    assert kpis["Total Loans"] == 1
    assert kpis["Total Loan Amount"] == 100000
    assert kpis["Repayments Received"] == 3000
    assert kpis["Amount Due"] == 4700
    assert kpis["Outstanding Amount"] == 1700
    assert kpis["Collection Rate"] == 63.83
    assert kpis["Overdue Loan Count"] == 1

def test_summaries_reconcile_to_kpis():
    result=analyze_financial_data(sample_data())
    cols=["Total_Loans","Total_Loan_Amount","Repayments_Received","Outstanding_Amount","Overdue_Loans"]
    expected=[1,100000,3000,1700,1]
    for key in ["branch_summary","loan_category_summary"]:
        totals=result[key][cols].sum().tolist()
        assert totals == expected

def test_risk_summary_has_expected_columns():
    result=analyze_financial_data(sample_data())
    assert {"Risk Category","Repayment_Records","Outstanding_Amount"}.issubset(result["risk_summary"].columns)

def test_monthly_summary_contains_approved_only():
    result=analyze_financial_data(sample_data())
    assert int(result["monthly_loan_summary"]["Total_Loans"].sum()) == 1
