# Architecture and Features

## Workflow

1. Upload the Part 1 Excel workbook.
2. Validate required original sheets and select cleaned Part 1 tables.
3. Calculate reproducible financial metrics using pandas.
4. Display dashboard summaries and data-driven findings.
5. Optionally send only calculated summaries/context to local Ollama Qwen 2.5:3B for qualitative explanations.
6. Generate downloadable Word and Excel reports.

## Application pages

- Upload Data — workbook validation, worksheet preview and analysis trigger.
- Financial Overview — key portfolio KPIs and monthly approved-loan activity.
- Loan Analysis — Personal, Vehicle and Home loan comparisons.
- Branch Analysis — branch-level approved portfolio and outstanding EMI analysis.
- Risk Analysis — repayment risk categories and outstanding instalment balances.
- AI Insights & Recommendations — Python findings plus Qwen qualitative recommendations.
- AI Financial Q&A — questions answered using the calculated result context.
- Generate Reports — Word and Excel summary exports.

## Technology

Python, pandas, Streamlit, openpyxl, python-docx, requests and Ollama with Qwen 2.5:3B.

## Human oversight

The application is an analytics and reporting tool. It does not issue loan approvals, rejections, credit scores, or binding collection decisions. Any risk category or anomaly is a review signal for a qualified human.
