import pandas as pd

REQUIRED_SHEETS = {
    "Customer_Details": ["Customer_ID", "Customer_Name", "Age", "Employment_Type", "Monthly_Income", "City", "Branch_ID"],
    "Loan_Applications": ["Loan_ID", "Customer_ID", "Loan_Type", "Loan_Amount", "Interest_Rate", "Loan_Tenure_Months", "EMI_Amount", "Application_Date", "Loan_Status", "Branch_ID"],
    "Repayment_History": ["Repayment_ID", "Loan_ID", "Due_Date", "Payment_Date", "Amount_Due", "Amount_Paid", "Payment_Status"],
    "Branch_Details": ["Branch_ID", "Branch_Name", "City", "Region"],
}
CLEAN_SHEETS = {
    "Customer Cleaning": ["Customer_ID", "Customer_Name", "Age", "Employment_Type", "Monthly_Income", "City", "Branch_ID"],
    "Loan Cleaning": ["Loan_ID", "Customer_ID", "Loan_Type", "Loan_Amount", "Interest_Rate", "Loan_Tenure_Months", "EMI_Amount", "Application_Date", "Loan_Status", "Branch_ID"],
    "Repayment History Cleaning": ["Repayment_ID", "Loan_ID", "Due_Date", "Payment_Date", "Amount_Due", "Amount_Paid", "Payment_Status", "Outstanding Amount", "Overdue Days", "Late Payment Flag", "Risk Category"],
    "Branch Cleaning": ["Branch_ID", "Branch_Name", "City", "Region"],
}

def _read_table(xls, sheet, columns):
    df = pd.read_excel(xls, sheet_name=sheet)
    df.columns = [str(c).strip() if pd.notna(c) else c for c in df.columns]
    missing = [c for c in columns if c not in df.columns]
    if missing:
        raise ValueError(f"Sheet '{sheet}' is missing columns: {missing}")
    df = df[columns].copy()
    key = columns[0]
    df = df.dropna(subset=[key]).copy()
    return df

def load_and_validate_workbook(uploaded_file):
    if uploaded_file is None:
        raise ValueError("Please upload an Excel workbook.")
    name = getattr(uploaded_file, "name", "workbook.xlsx")
    if not str(name).lower().endswith(".xlsx"):
        raise ValueError("Only .xlsx files are supported.")
    try:
        uploaded_file.seek(0)
        xls = pd.ExcelFile(uploaded_file)
        names = set(xls.sheet_names)
        missing = [s for s in REQUIRED_SHEETS if s not in names]
        if missing:
            raise ValueError(f"Missing required Part 1 sheets: {missing}")
        data = {}
        warnings = []
        # Prefer the cleaned tables created in Part 1; fall back to raw tables only
        # when a cleaned sheet is absent.
        mapping = [
            ("Customer Cleaning", "Customer_Details", CLEAN_SHEETS["Customer Cleaning"], REQUIRED_SHEETS["Customer_Details"]),
            ("Loan Cleaning", "Loan_Applications", CLEAN_SHEETS["Loan Cleaning"], REQUIRED_SHEETS["Loan_Applications"]),
            ("Repayment History Cleaning", "Repayment_History", CLEAN_SHEETS["Repayment History Cleaning"], REQUIRED_SHEETS["Repayment_History"]),
            ("Branch Cleaning", "Branch_Details", CLEAN_SHEETS["Branch Cleaning"], REQUIRED_SHEETS["Branch_Details"]),
        ]
        for clean_name, raw_name, clean_cols, raw_cols in mapping:
            if clean_name in names:
                df = _read_table(xls, clean_name, clean_cols)
                warnings.append(f"Using Part 1 cleaned sheet: {clean_name}")
            else:
                df = _read_table(xls, raw_name, raw_cols)
                warnings.append(f"Cleaned sheet '{clean_name}' not found; raw '{raw_name}' used.")
                if raw_name == "Repayment_History":
                    df["Outstanding Amount"] = (pd.to_numeric(df["Amount_Due"], errors="coerce").fillna(0) - pd.to_numeric(df["Amount_Paid"], errors="coerce").fillna(0)).clip(lower=0)
                    df["Overdue Days"] = 0
                    df["Late Payment Flag"] = 0
                    df["Risk Category"] = "Review Required"
                if raw_name == "Loan_Applications":
                    df["Clean_Application_Date"] = pd.to_datetime(df["Application_Date"], errors="coerce")
            data[clean_name] = df.reset_index(drop=True)
        # Normalize dates/numbers without silently changing source labels.
        for col in ["Application_Date"]:
            if col in data["Loan Cleaning"]:
                data["Loan Cleaning"][col] = pd.to_datetime(data["Loan Cleaning"][col], errors="coerce")
        for col in ["Due_Date", "Payment_Date"]:
            data["Repayment History Cleaning"][col] = pd.to_datetime(data["Repayment History Cleaning"][col], errors="coerce")
        for key, frame in data.items():
            if frame.empty:
                raise ValueError(f"Required data sheet '{key}' is empty.")
        # Core integrity checks
        if data["Customer Cleaning"]["Customer_ID"].duplicated().any():
            warnings.append("Duplicate customer IDs detected in the selected cleaned data.")
        if data["Loan Cleaning"]["Loan_ID"].duplicated().any():
            warnings.append("Duplicate loan IDs detected in the selected cleaned data.")
        if data["Repayment History Cleaning"]["Repayment_ID"].duplicated().any():
            warnings.append("Duplicate repayment IDs detected in the selected cleaned data.")
        return data, warnings
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"Unable to read Part 1 Excel workbook: {exc}") from exc
