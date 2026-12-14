# Banking & Financial Risk Analytics — Part 2

Part 2 extends the user's Part 1 capstone with an interactive Streamlit application, Python financial analysis, local Ollama/Qwen explanations, financial Q&A, and downloadable Word/Excel reports.

## How Part 2 connects to Part 1

Upload **`Banking_Risk_Analysis_Final.xlsx`** from Part 1 (`Excel/Banking_Risk_Analysis_Final.xlsx`). Part 2 reads the same four source tables and prefers the cleaned tables created by Part 1:

- `Customer Cleaning`
- `Loan Cleaning`
- `Repayment History Cleaning`
- `Branch Cleaning`

It also verifies the presence of the four original source sheets. It does not generate a new dataset or change Part 1.

## Financial calculation rules

- 500 customers and 700 applications are read from Part 1.
- The approved portfolio contains 474 loans; repayment history is for approved loans only.
- Loan portfolio KPIs use **approved loans**, not all applications.
- Collection rate is calculated only on repayments due on or before **31-Dec-2025**. Future-due `Pending` instalments are excluded.
- Outstanding amount is taken from Part 1's cleaned `Outstanding Amount` field and represents unpaid instalment balances, not the unpaid principal of the loan.
- An overdue loan is an approved loan with a positive outstanding balance across due instalments.
- Risk categories and date-review labels are retained from Part 1. `Review Date` is displayed as `Review Required` where applicable.
- AI generates qualitative explanations. Numeric KPIs and summary tables are calculated by Python; AI is instructed not to invent financial figures or make automatic credit decisions.

## Setup (Windows PowerShell)

Open PowerShell in this Part 2 folder:

```powershell
py -3.12 -m venv .venv
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

If Python 3.12 is not installed, use the Python version that is already working with your Part 1 environment.

## Run the application

```powershell
streamlit run app.py
```

In the browser:
1. Open **Upload Data**.
2. Upload `Banking_Risk_Analysis_Final.xlsx` from Part 1.
3. Check the workbook summary and validation messages.
4. Click **Calculate Financial Results**.
5. Explore Financial Overview, Loan Analysis, Branch Analysis, Risk Analysis, AI Insights, AI Financial Q&A, and Generate Reports.

## Enable local AI (optional)

The application uses Ollama at `http://localhost:11434` with model `qwen2.5:3b`, matching the Part 1 environment context. Start Ollama and ensure the model is available:

```powershell
ollama pull qwen2.5:3b
ollama run qwen2.5:3b
```

Python analysis, dashboards, and report generation work without Ollama. Only AI narrative/recommendation/Q&A features require the local model. If Ollama is unavailable, the app displays an error rather than pretending AI ran.

## Tests

```powershell
python -m pytest -q
```

## Project structure

- `app.py` — Streamlit user interface and navigation
- `validation.py` — Part 1 workbook and sheet validation
- `analysis.py` — KPI, branch, category, monthly, repayment-risk summaries and factual insights
- `ai_report.py` — Ollama/Qwen report generation, recommendations and financial Q&A
- `report_builder.py` — Word report generation
- `tests/` — automated tests for Part 1 integration and calculations
- `Documentation/` — setup, architecture, calculation rules, testing and limitations

## Important limitation

This is a synthetic educational dataset and a decision-support demonstration. Risk flags identify records for review; they do not prove that a borrower will default. The app must not automatically approve or reject loans.
