from io import BytesIO
import pandas as pd
from validation import load_and_validate_workbook

def test_validates_and_loads_part1_style_workbook():
    sheets={
        "Customer_Details":pd.DataFrame([{"Customer_ID":"C0001","Customer_Name":"A B","Age":30,"Employment_Type":"Salaried","Monthly_Income":50000,"City":"Hyderabad","Branch_ID":"B01"}]),
        "Loan_Applications":pd.DataFrame([{"Loan_ID":"L0001","Customer_ID":"C0001","Loan_Type":"Personal","Loan_Amount":100000,"Interest_Rate":12,"Loan_Tenure_Months":24,"EMI_Amount":4700,"Application_Date":"2025-01-01","Loan_Status":"Approved","Branch_ID":"B01"}]),
        "Repayment_History":pd.DataFrame([{"Repayment_ID":"R00001","Loan_ID":"L0001","Due_Date":"2025-12-01","Payment_Date":"2025-12-01","Amount_Due":4700,"Amount_Paid":4700,"Payment_Status":"Paid"}]),
        "Branch_Details":pd.DataFrame([{"Branch_ID":"B01","Branch_Name":"Hyderabad Central","City":"Hyderabad","Region":"South"}]),
    }
    buffer=BytesIO()
    with pd.ExcelWriter(buffer,engine="openpyxl") as writer:
        for name,df in sheets.items(): df.to_excel(writer,sheet_name=name,index=False)
    buffer.seek(0)
    buffer.name="part1.xlsx"
    data,warnings=load_and_validate_workbook(buffer)
    assert len(data["Customer Cleaning"]) == 1
    assert len(data["Loan Cleaning"]) == 1
    assert len(data["Repayment History Cleaning"]) == 1
    assert "raw" in warnings[0].lower()

def test_rejects_non_excel_upload():
    class Fake:
        name="wrong.csv"
    try:
        load_and_validate_workbook(Fake())
    except ValueError as exc:
        assert "Only .xlsx" in str(exc)
    else:
        raise AssertionError("Expected validation error")
