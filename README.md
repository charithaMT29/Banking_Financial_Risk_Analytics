# Banking & Financial Risk Analytics Platform

An end-to-end banking analytics and AI-powered reporting platform designed to analyze loan performance, identify financial risks, monitor overdue repayments, and generate intelligent business reports.

This project combines **Python, Excel, Power BI, and Generative AI** to transform banking data into meaningful business insights.

---

## Project Overview

The platform is divided into two integrated parts:

### Part 1: Banking Data Analytics

The first part focuses on data generation, cleaning, transformation, financial risk analysis, and interactive business intelligence.

**Key Features:**
- Generate and process banking loan datasets.
- Analyze personal, home, and vehicle loans.
- Identify overdue payments and missed EMIs.
- Calculate outstanding loan balances.
- Analyze repayment patterns and loan performance.
- Evaluate branch-wise and city-wise performance.
- Generate cleaned Excel workbooks.
- Build interactive Power BI dashboards.
- Identify high-risk loans and financial trends.

**Technologies:**
- Python
- Pandas
- NumPy
- Excel
- Power BI

### Part 2: AI-Powered Report Generator

The second part introduces an AI-powered reporting application that converts banking analytics into structured and meaningful reports.

**Key Features:**
- Analyze banking and financial risk information.
- Generate AI-assisted business reports.
- Present important financial findings.
- Identify risk indicators and business insights.
- Validate report inputs and outputs.
- Build structured reports for decision-making.
- Provide a user-friendly reporting interface.

**Technologies:**
- Python
- Generative AI / LLM integration
- Data Analysis
- Report Generation
- Streamlit (if used by the application)

---

## Project Structure

```text
Banking-Financial-Risk-Analytics/
│
├── Part 1 Data_Analytics/
│   ├── Documentation/
│   ├── Excel/
│   ├── PowerBI/
│   └── Python/
│       ├── generate_banking_data.py
│       ├── build_final_workbook.py
│       └── requirements.txt
│
├── Part 2 AI Report Generator/
│   ├── Documentation/
│   ├── sample_reports/
│   ├── tests/
│   ├── ai_report.py
│   ├── analysis.py
│   ├── app.py
│   ├── report_builder.py
│   ├── validation.py
│   ├── requirements.txt
│   └── run_app.bat
│
├── .gitignore
└── README.md
```

---

## Project Objectives

1. Understand banking loan performance through data analytics.
2. Identify overdue repayments and potential financial risks.
3. Analyze loan balances, EMI payments, and repayment behavior.
4. Compare financial performance across branches and cities.
5. Develop interactive dashboards for business monitoring.
6. Use Generative AI to assist in creating structured financial reports.
7. Support better financial decision-making through data-driven insights.

---

## Getting Started

### Prerequisites

- Python 3.10 or above
- Microsoft Excel
- Power BI Desktop
- Visual Studio Code
- Git

### Part 1: Data Analytics

Navigate to:

```powershell
cd "Part 1 Data_Analytics/Python"
```

Install dependencies:

```powershell
pip install -r requirements.txt
```

Generate banking data:

```powershell
python generate_banking_data.py
```

Build the final workbook:

```powershell
python build_final_workbook.py
```

Open the generated Excel workbook and use the Power BI project files to explore the dashboards.

### Part 2: AI Report Generator

Navigate to:

```powershell
cd "Part 2 AI Report Generator"
```

Install dependencies:

```powershell
pip install -r requirements.txt
```

Run the application using:

```powershell
python app.py
```

Alternatively, use:

```powershell
run_app.bat
```

---

## Expected Outcomes

- Better understanding of banking loan performance.
- Identification of overdue and high-risk loans.
- Improved visibility into repayment patterns.
- Branch-level and city-level financial insights.
- Automated and AI-assisted report generation.
- Data-driven support for financial risk management.

---

## Conclusion

The Banking & Financial Risk Analytics Platform demonstrates how traditional data analytics and modern Generative AI technologies can work together to solve practical banking challenges.

By integrating Python-based analytics, Excel reporting, Power BI visualization, and AI-powered report generation, the project provides an end-to-end approach to financial risk analysis and business intelligence.

---

**Project:** Banking & Financial Risk Analytics Platform  
**Domain:** Banking and Financial Services  
**Tools:** Python | Excel | Power BI | Generative AI | GitHub