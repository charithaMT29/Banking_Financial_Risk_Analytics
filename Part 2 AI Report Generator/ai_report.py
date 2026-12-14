
import json
import math
import re
import requests

OLLAMA_URL = "http://localhost:11434/api/generate"
MODEL_NAME = "qwen2.5:3b"
REQUEST_TIMEOUT = 600


def validate_financial_results(analysis_results):
    required_keys = [
        "kpis",
        "branch_summary",
        "loan_category_summary",
        "risk_summary"
    ]

    for key in required_keys:
        if key not in analysis_results:
            raise ValueError(f"Missing analysis result: {key}")

    required_kpis = [
        "Total Customers",
        "Total Loans",
        "Total Loan Amount",
        "Repayments Received",
        "Outstanding Amount",
        "Overdue Loan Count",
        "Overdue Loan Percentage"
    ]

    kpis = analysis_results["kpis"]

    for key in required_kpis:
        if key not in kpis:
            raise ValueError(f"Missing financial KPI: {key}")

        value = kpis[key]

        if not isinstance(value, (int, float)):
            raise ValueError(f"Invalid financial KPI: {key}")

        if not math.isfinite(value):
            raise ValueError(f"Non-finite financial KPI: {key}")

    required_columns = {
        "branch_summary": [
            "Total_Loans",
            "Total_Loan_Amount",
            "Repayments_Received",
            "Outstanding_Amount",
            "Overdue_Loans"
        ],
        "loan_category_summary": [
            "Total_Loans",
            "Total_Loan_Amount",
            "Repayments_Received",
            "Outstanding_Amount",
            "Overdue_Loans"
        ],
        "risk_summary": [
            "Repayment_Records",
            "Outstanding_Amount"
        ]
    }

    for key, columns in required_columns.items():
        df = analysis_results[key]

        for column in columns:
            if column not in df.columns:
                raise ValueError(
                    f"Missing column '{column}' in {key}"
                )

        for column in columns:
            values = df[column].tolist()

            for value in values:
                if not isinstance(value, (int, float)):
                    raise ValueError(
                        f"Invalid numeric value in {key}: {column}"
                    )

                if not math.isfinite(value):
                    raise ValueError(
                        f"Non-finite value in {key}: {column}"
                    )

    return True


def check_summary_consistency(analysis_results):
    kpis = analysis_results["kpis"]

    summary_columns = [
        ("Total_Loans", "Total Loans"),
        ("Total_Loan_Amount", "Total Loan Amount"),
        ("Repayments_Received", "Repayments Received"),
        ("Outstanding_Amount", "Outstanding Amount"),
        ("Overdue_Loans", "Overdue Loan Count")
    ]

    summary_tables = [
        analysis_results["branch_summary"],
        analysis_results["loan_category_summary"]
    ]

    for summary in summary_tables:
        for column, kpi_name in summary_columns:
            summary_total = summary[column].sum()
            expected_total = kpis[kpi_name]

            if not math.isclose(
                float(summary_total),
                float(expected_total),
                rel_tol=0.000001,
                abs_tol=0.05
            ):
                raise ValueError(
                    f"Financial reconciliation failed for {kpi_name}. "
                    f"KPI value: {expected_total}, "
                    f"summary value: {summary_total}"
                )

    return True


def prepare_analysis_context(analysis_results):
    validate_financial_results(analysis_results)
    check_summary_consistency(analysis_results)

    context = {
        "purpose": "Banking financial management report",
        "discussion_topics": [
            "Loan portfolio monitoring",
            "Repayment monitoring",
            "Overdue repayment management",
            "Branch performance monitoring",
            "Loan category monitoring",
            "Financial data quality",
            "Human review of records requiring investigation"
        ],
        "report_style": "Professional and management-ready",
        "restrictions": [
            "Do not generate financial figures",
            "Do not invent financial facts",
            "Do not make unsupported comparisons",
            "Do not make automatic loan decisions"
        ]
    }

    return context


def build_financial_prompt(analysis_context):
    topics = ", ".join(analysis_context["discussion_topics"])

    prompt = f"""
You are a professional banking financial analyst.

Prepare a qualitative management report for a banking
financial analysis project.

DISCUSSION TOPICS:
{topics}

Prepare the report using these sections:

Executive Summary
- Explain the importance of monitoring a banking loan portfolio.
- Discuss repayment monitoring and financial data quality.

Loan Portfolio Analysis
- Explain why different loan categories should be monitored.
- Discuss the importance of category-level performance analysis.
- Do not claim that a specific category performs best or worst.

Branch Performance
- Explain why branch-level loan and repayment monitoring matters.
- Discuss the importance of identifying operational differences.
- Do not invent branch names or branch rankings.

Repayment and Risk Analysis
- Explain the importance of repayment monitoring.
- Discuss overdue repayment management.
- Explain why records requiring data-quality investigation
  must be reviewed separately from confirmed credit risk.

Key Financial Observations
- Provide qualitative observations about financial monitoring.
- Do not invent findings about the supplied workbook.

Recommendations
- Recommend practical repayment monitoring.
- Recommend regular branch and loan category reviews.
- Recommend investigation of data-quality issues.
- Recommend human review before important credit decisions.

STRICT RULES:

- Write qualitative explanations only.
- Do not include numerical digits.
- Do not include numerical values written as words.
- Do not include percentages or financial amounts.
- Do not include dates or currency symbols.
- Do not invent branch names or loan categories.
- Do not invent financial performance rankings.
- Do not claim that the institution is robust or financially healthy.
- Do not classify data-quality review records as High Risk.
- Do not recommend legal action without evidence.
- Do not recommend automatic loan approval or rejection.
- Do not include customer-level information.
- Do not use numbered lists.
- Use descriptive headings and bullet points.
- Return only the management report.

Write a concise, professional report.
"""

    return prompt


def generate_ai_report(analysis_results):
    analysis_context = prepare_analysis_context(analysis_results)
    prompt = build_financial_prompt(analysis_context)

    payload = {
        "model": MODEL_NAME,
        "prompt": prompt,
        "stream": False,
        "system": (
            "You are a careful banking financial analyst. "
            "Generate qualitative explanations only. "
            "Never invent financial facts, branch rankings, "
            "or loan category rankings. "
            "Never include numbers, dates, financial amounts, "
            "percentages, or currency symbols. "
            "Use descriptive headings and bullet points only."
        ),
        "options": {
            "temperature": 0.1,
            "num_predict": 1200
        }
    }

    try:
        response = requests.post(
            OLLAMA_URL,
            json=payload,
            timeout=REQUEST_TIMEOUT
        )

        response.raise_for_status()

        result = response.json()
        report = result.get("response", "").strip()

        if not report:
            raise ValueError("Ollama returned an empty report.")

        return report

    except requests.exceptions.ConnectionError:
        raise RuntimeError(
            "Unable to connect to Ollama. "
            "Please make sure Ollama is running."
        )

    except requests.exceptions.Timeout:
        raise RuntimeError(
            "Ollama request timed out. Please try again."
        )

    except requests.exceptions.HTTPError as error:
        raise RuntimeError(f"Ollama API error: {error}")

    except requests.exceptions.RequestException as error:
        raise RuntimeError(
            f"Unable to generate AI report: {error}"
        )


def validate_ai_report(report):
    if not report or not report.strip():
        raise ValueError("AI generated an empty report.")

    report = re.sub(
        r"(?m)^\s*\d+[.)]\s+",
        "- ",
        report
    )

    if re.search(r"\d", report):
        raise ValueError(
            "AI report contains numerical digits. "
            "Only qualitative explanations are allowed."
        )

    if any(symbol in report for symbol in ["₹", "$", "%", "€"]):
        raise ValueError(
            "AI report contains financial symbols."
        )

    return report.strip()


def generate_financial_report(analysis_results):
    validate_financial_results(analysis_results)
    check_summary_consistency(analysis_results)

    report = generate_ai_report(analysis_results)
    validated_report = validate_ai_report(report)

    return {
        "model": MODEL_NAME,
        "report": validated_report,
        "financial_facts": {
            "kpis": analysis_results["kpis"],
            "branch_summary": analysis_results[
                "branch_summary"
            ].copy(),
            "loan_category_summary": analysis_results[
                "loan_category_summary"
            ].copy(),
            "risk_summary": analysis_results[
                "risk_summary"
            ].copy()
        }
    }


def generate_insight_recommendations(financial_insights):
    insights_text = "\n".join(
        [
            f"{item['Insight']}: {item['Finding']}"
            for item in financial_insights
        ]
    )

    prompt = f"""
You are a banking financial analysis assistant.

Analyze the following Python-calculated financial insights:

{insights_text}

For each finding:
1. Explain what the finding means for the bank.
2. Explain its possible business impact.
3. Give one practical management recommendation.

Rules:
- Use only the supplied findings.
- Do not invent financial figures or facts.
- Do not change the supplied figures.
- Clearly distinguish findings from possible explanations.
- Do not recommend automatic loan approval or rejection.
- Recommend human review where investigation is required.
- Use simple professional business language.

Structure your response with headings:
Financial Insight Interpretations
Business Impact
Management Recommendations
"""

    try:
        response = requests.post(
            OLLAMA_URL,
            json={
                "model": MODEL_NAME,
                "prompt": prompt,
                "stream": False
            },
            timeout=180
        )

        response.raise_for_status()

        result = response.json().get("response", "").strip()

        if not result:
            raise RuntimeError(
                "Qwen returned an empty response."
            )

        return result

    except requests.RequestException as error:
        raise RuntimeError(
            f"Unable to generate AI recommendations: {error}"
        )




def answer_financial_question(question, analysis_results):
    if not isinstance(question, str) or not question.strip():
        raise ValueError("Please enter a financial question.")

    if len(question) > 500:
        raise ValueError(
            "Please keep your question within 500 characters."
        )

    validate_financial_results(analysis_results)
    check_summary_consistency(analysis_results)

    prompt = f"""
You are a banking financial question classifier.

Read the user's question and identify exactly what
financial information they are requesting.

USER QUESTION:
{question}

Choose exactly one intent from this list:

total_customers
total_loans
total_loan_amount
repayments_received
outstanding_amount
overdue_loan_count
overdue_loan_percentage
highest_loan_category
highest_outstanding_category
highest_outstanding_branch
loan_category_details
branch_details
risk_summary
monthly_trends
unsupported

CLASSIFICATION GUIDANCE:

- Number of customers means total_customers.
- Number of loans means total_loans.
- Total loan value means total_loan_amount.
- Total repayments means repayments_received.
- Overall outstanding amount means outstanding_amount.
- Highest loan amount by category means highest_loan_category.
- Highest outstanding amount by loan category means
  highest_outstanding_category.
- Category with the most outstanding loans means
  highest_outstanding_category.
- Highest outstanding amount by branch means
  highest_outstanding_branch.
- Overdue loan questions mean overdue_loan_count or
  overdue_loan_percentage depending on the question.
- Detailed category comparisons mean loan_category_details.
- Detailed branch comparisons mean branch_details.
- Questions about repayment risk mean risk_summary.
- Monthly loan activity questions mean monthly_trends.
- If the requested information is not available,
  choose unsupported.

IMPORTANT:
- Do not answer the question.
- Do not calculate financial values.
- Do not invent an intent.
- Return JSON only.

Required JSON:
{{"intent": "highest_outstanding_category"}}
"""

    payload = {
        "model": MODEL_NAME,
        "prompt": prompt,
        "stream": False,
        "format": "json",
        "system": (
            "You classify banking financial questions. "
            "Choose exactly one intent from the supplied list. "
            "Never answer the financial question. "
            "Return valid JSON only."
        ),
        "options": {
            "temperature": 0,
            "num_predict": 100
        }
    }

    try:
        response = requests.post(
            OLLAMA_URL,
            json=payload,
            timeout=REQUEST_TIMEOUT
        )

        response.raise_for_status()

        result = response.json()
        ai_response = result.get("response", "").strip()

        if not ai_response:
            raise RuntimeError(
                "Qwen returned an empty classification."
            )

        try:
            intent_data = json.loads(ai_response)
        except json.JSONDecodeError:
            raise RuntimeError(
                "Qwen returned an invalid classification format."
            )

        if not isinstance(intent_data, dict):
            raise RuntimeError(
                "Qwen returned an unexpected classification."
            )

        intent = intent_data.get("intent")

        allowed_intents = {
            "total_customers",
            "total_loans",
            "total_loan_amount",
            "repayments_received",
            "outstanding_amount",
            "overdue_loan_count",
            "overdue_loan_percentage",
            "highest_loan_category",
            "highest_outstanding_category",
            "highest_outstanding_branch",
            "loan_category_details",
            "branch_details",
            "risk_summary",
            "monthly_trends",
            "unsupported"
        }

        if not isinstance(intent, str):
            raise RuntimeError(
                "Qwen did not return a valid intent."
            )

        intent = intent.strip().lower()

        if intent not in allowed_intents:
            raise RuntimeError(
                f"Qwen returned an unsupported classification: {intent}"
            )

        kpis = analysis_results["kpis"]

        if intent == "total_customers":
            return (
                f"There are {kpis['Total Customers']:,} "
                "customers in the dataset."
            )

        if intent == "total_loans":
            return (
                f"There are {kpis['Total Loans']:,} "
                "loans in the dataset."
            )

        if intent == "total_loan_amount":
            return (
                f"The total loan amount is "
                f"₹{kpis['Total Loan Amount']:,.2f}."
            )

        if intent == "repayments_received":
            return (
                f"The total repayments received are "
                f"₹{kpis['Repayments Received']:,.2f}."
            )

        if intent == "outstanding_amount":
            return (
                f"The total outstanding amount is "
                f"₹{kpis['Outstanding Amount']:,.2f}."
            )

        if intent == "overdue_loan_count":
            return (
                f"There are {kpis['Overdue Loan Count']:,} "
                "overdue loans."
            )

        if intent == "overdue_loan_percentage":
            return (
                f"The overdue loan percentage is "
                f"{kpis['Overdue Loan Percentage']:.2f}%."
            )

        if intent == "highest_loan_category":
            df = analysis_results["loan_category_summary"]

            row = df.loc[
                df["Total_Loan_Amount"].idxmax()
            ]

            return (
                f"{row['Loan_Type']} has the highest total "
                f"loan amount at "
                f"₹{row['Total_Loan_Amount']:,.2f}."
            )

        if intent == "highest_outstanding_category":
            df = analysis_results["loan_category_summary"]

            row = df.loc[
                df["Outstanding_Amount"].idxmax()
            ]

            return (
                f"{row['Loan_Type']} has the highest "
                f"outstanding amount at "
                f"₹{row['Outstanding_Amount']:,.2f}."
            )

        if intent == "highest_outstanding_branch":
            df = analysis_results["branch_summary"]

            row = df.loc[
                df["Outstanding_Amount"].idxmax()
            ]

            return (
                f"{row['Branch_Name']} has the highest "
                f"outstanding amount at "
                f"₹{row['Outstanding_Amount']:,.2f}."
            )

        if intent == "loan_category_details":
            df = analysis_results["loan_category_summary"]

            return (
                "Loan category analysis:\n\n"
                + df.to_string(index=False)
            )

        if intent == "branch_details":
            df = analysis_results["branch_summary"]

            return (
                "Branch performance analysis:\n\n"
                + df.to_string(index=False)
            )

        if intent == "risk_summary":
            df = analysis_results["risk_summary"]

            return (
                "Repayment risk summary:\n\n"
                + df.to_string(index=False)
                + "\n\nNote: Review Required records indicate "
                "data requiring investigation. They are not "
                "confirmed high credit-risk records."
            )

        if intent == "monthly_trends":
            if "monthly_loan_summary" not in analysis_results:
                return (
                    "Monthly loan trend data is unavailable."
                )

            return (
                "Monthly loan analysis:\n\n"
                + analysis_results[
                    "monthly_loan_summary"
                ].to_string(index=False)
            )

        return (
            "I cannot answer this question using the "
            "available financial analysis results. "
            "Please ask about customers, loans, outstanding "
            "amounts, overdue loans, loan categories, "
            "branch performance, repayment or monthly trends."
        )

    except requests.exceptions.ConnectionError:
        raise RuntimeError(
            "Unable to connect to Ollama. "
            "Please make sure Ollama is running."
        )

    except requests.exceptions.Timeout:
        raise RuntimeError(
            "Qwen request timed out. Please try again."
        )

    except requests.exceptions.HTTPError as error:
        raise RuntimeError(
            f"Ollama API error: {error}"
        )

    except requests.exceptions.RequestException as error:
        raise RuntimeError(
            f"Unable to answer financial question: {error}"
        )
