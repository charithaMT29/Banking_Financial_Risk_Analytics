
import streamlit as st
import pandas as pd
from io import BytesIO

from validation import load_and_validate_workbook
from analysis import analyze_financial_data
from ai_report import (
    generate_financial_report,
    generate_insight_recommendations,
    answer_financial_question
)
from report_builder import generate_word_report


st.set_page_config(
    page_title="Banking & Financial Risk Analytics | Part 2",
    page_icon="🏦",
    layout="wide",
    initial_sidebar_state="expanded"
)


def create_excel_report(analysis_results):
    excel_buffer = BytesIO()

    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        analysis_results["branch_summary"].to_excel(
            writer, sheet_name="Branch Summary", index=False
        )
        analysis_results["loan_category_summary"].to_excel(
            writer, sheet_name="Loan Category", index=False
        )
        analysis_results["monthly_loan_summary"].to_excel(
            writer, sheet_name="Monthly Loans", index=False
        )
        analysis_results["risk_summary"].to_excel(
            writer, sheet_name="Risk Summary", index=False
        )

        pd.DataFrame(
            list(analysis_results["kpis"].items()),
            columns=["Metric", "Value"]
        ).to_excel(
            writer, sheet_name="Financial KPIs", index=False
        )

    excel_buffer.seek(0)
    return excel_buffer.getvalue()


def clear_generated_results():
    keys = [
        "analysis_results",
        "ai_result",
        "excel_report",
        "word_report",
        "insight_recommendations",
        "financial_qa_answer"
    ]

    for key in keys:
        st.session_state.pop(key, None)


def show_upload_page():
    st.title("📂 Upload Financial Data")
    st.write(
        "Upload your banking Excel workbook to validate "
        "and prepare it for financial analysis."
    )

    uploaded_file = st.file_uploader(
        "Choose your Banking Financial Excel Workbook",
        type=["xlsx"],
        help="Upload Excel/Banking_Risk_Analysis_Final.xlsx from your Part 1 project.",
        key="banking_workbook"
    )

    if uploaded_file is not None:

        if st.session_state.get("uploaded_filename") != uploaded_file.name:
            clear_generated_results()
            st.session_state.pop("workbook_data", None)
            st.session_state.pop("workbook_warnings", None)
            st.session_state["uploaded_filename"] = uploaded_file.name

        try:
            data, warnings = load_and_validate_workbook(uploaded_file)

            st.session_state["workbook_data"] = data
            st.session_state["workbook_warnings"] = warnings

            st.success("Workbook validation successful!")

            st.subheader("Workbook Summary")

            summary = pd.DataFrame([
                {
                    "Sheet Name": sheet_name,
                    "Records": len(df),
                    "Columns": len(df.columns)
                }
                for sheet_name, df in data.items()
            ])

            st.dataframe(
                summary,
                use_container_width=True,
                hide_index=True
            )

            if warnings:
                st.warning("Workbook validation warnings")
                for warning in warnings:
                    st.write(f"- {warning}")

            st.subheader("Workbook Data Preview")

            selected_sheet = st.selectbox(
                "Select a worksheet",
                options=list(data.keys())
            )

            st.dataframe(
                data[selected_sheet].head(10),
                use_container_width=True,
                hide_index=True
            )

            st.divider()

            if st.button(
                "Calculate Financial Results",
                type="primary",
                use_container_width=True
            ):
                with st.spinner("Analyzing financial data..."):
                    analysis_results = analyze_financial_data(data)

                    st.session_state["analysis_results"] = analysis_results

                    for key in [
                        "ai_result",
                        "excel_report",
                        "word_report",
                        "insight_recommendations",
                        "financial_qa_answer"
                    ]:
                        st.session_state.pop(key, None)

                st.success("Financial analysis completed successfully!")
                st.info(
                    "Use the left navigation menu to explore "
                    "your financial analysis."
                )

        except Exception as error:
            st.error(f"Workbook processing failed: {error}")

    else:
        st.info("Upload an Excel workbook to get started.")


def show_financial_overview(results):
    st.title("📊 Financial Overview")
    st.write("Overall banking portfolio performance.")

    kpis = results["kpis"]

    col1, col2, col3, col4 = st.columns(4)

    col1.metric("Total Customers", f'{kpis["Total Customers"]:,}')
    col2.metric("Total Loans", f'{kpis["Total Loans"]:,}')
    col3.metric("Total Loan Amount", f'₹{kpis["Total Loan Amount"]:,.2f}')
    col4.metric("Repayments Received", f'₹{kpis["Repayments Received"]:,.2f}')

    col5, col6, col7 = st.columns(3)

    col5.metric("Outstanding Amount", f'₹{kpis["Outstanding Amount"]:,.2f}')
    col6.metric("Overdue Loan Count", f'{kpis["Overdue Loan Count"]:,}')
    col7.metric(
        "Overdue Loan Percentage",
        f'{kpis["Overdue Loan Percentage"]:.2f}%'
    )

    st.divider()

    st.subheader("Monthly Loan Activity")
    monthly = results["monthly_loan_summary"]

    if not monthly.empty:
        st.line_chart(monthly.set_index("Month")["Total_Loans"])
    else:
        st.info("Monthly loan data is unavailable.")

    st.subheader("Monthly Loan Amount")

    if not monthly.empty:
        st.line_chart(monthly.set_index("Month")["Total_Loan_Amount"])

    st.divider()
    st.subheader("Portfolio Summary")

    st.dataframe(
        results["loan_category_summary"],
        use_container_width=True,
        hide_index=True
    )


def show_loan_analysis(results):
    st.title("📈 Loan Analysis")
    st.write("Analyze loan categories and their financial performance.")

    category = results["loan_category_summary"]

    st.subheader("Loan Category Summary")
    st.dataframe(category, use_container_width=True, hide_index=True)

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Loan Amount by Category")
        st.bar_chart(
            category.set_index("Loan_Type")["Total_Loan_Amount"]
        )

    with col2:
        st.subheader("Overdue Loans by Category")
        st.bar_chart(
            category.set_index("Loan_Type")["Overdue_Loans"]
        )

    st.subheader("Repayments vs Outstanding")

    st.bar_chart(
        category.set_index("Loan_Type")[
            ["Repayments_Received", "Outstanding_Amount"]
        ]
    )


def show_branch_analysis(results):
    st.title("🏢 Branch Analysis")
    st.write("Monitor branch-level financial performance.")

    branch = results["branch_summary"]

    st.subheader("Branch Performance Summary")
    st.dataframe(branch, use_container_width=True, hide_index=True)

    st.subheader("Outstanding Amount by Branch")
    st.bar_chart(
        branch.set_index("Branch_Name")["Outstanding_Amount"]
    )

    st.subheader("Loan Amount by Branch")
    st.bar_chart(
        branch.set_index("Branch_Name")["Total_Loan_Amount"]
    )

    st.subheader("Overdue Loans by Branch")
    st.bar_chart(
        branch.set_index("Branch_Name")["Overdue_Loans"]
    )


def show_risk_analysis(results):
    st.title("⚠️ Repayment and Risk Analysis")

    risk = results["risk_summary"]

    st.subheader("Risk Summary")
    st.dataframe(risk, use_container_width=True, hide_index=True)

    st.subheader("Outstanding Amount by Risk Category")
    st.bar_chart(
        risk.set_index("Risk Category")["Outstanding_Amount"]
    )

    st.info(
        "Data Quality Note: Records classified as "
        "'Review Required' contain date-related validation "
        "issues in the source workbook. These records require "
        "investigation and must not automatically be treated "
        "as confirmed high-credit-risk records."
    )

    kpis = results["kpis"]

    col1, col2 = st.columns(2)

    col1.metric("Overdue Loan Count", f'{kpis["Overdue Loan Count"]:,}')
    col2.metric(
        "Overdue Loan Percentage",
        f'{kpis["Overdue Loan Percentage"]:.2f}%'
    )


def show_ai_insights(results):
    st.title("💡 AI Insights and Recommendations")
    st.subheader("Python-Calculated Financial Insights")

    insights = results["financial_insights"]

    for insight in insights:
        with st.container(border=True):
            st.markdown(f"**{insight['Insight']}**")
            st.write(insight["Finding"])

    st.divider()
    st.subheader("Qwen AI Interpretations and Recommendations")

    if st.button("Generate AI Recommendations", type="primary"):
        with st.spinner("Qwen AI is analyzing financial insights..."):
            try:
                recommendations = generate_insight_recommendations(insights)
                st.session_state["insight_recommendations"] = recommendations
            except RuntimeError as error:
                st.error(str(error))

    if "insight_recommendations" in st.session_state:
        st.markdown(st.session_state["insight_recommendations"])


def show_financial_qa(results):
    st.title("🤖 AI Financial Q&A")

    st.write(
        "Ask questions about your banking financial data "
        "using natural language."
    )

    st.info(
        "Qwen understands your question, while Python retrieves "
        "the calculated financial result."
    )

    st.subheader("Example Questions")

    st.markdown("""
    - How many customers are in the dataset?
    - What is the total outstanding amount?
    - Which loan category has the highest outstanding amount?
    - Which branch has the highest outstanding amount?
    - What percentage of loans are overdue?
    - What is the average customer income?
    """)

    question = st.text_input(
        "Enter your financial question",
        placeholder="e.g. How many loans are overdue?",
        key="financial_question"
    )

    if st.button("Ask Qwen AI", type="primary", key="ask_financial_question"):
        if question.strip():
            with st.spinner("Qwen AI is understanding your question..."):
                try:
                    answer = answer_financial_question(question, results)
                    st.session_state["financial_qa_answer"] = answer
                except (RuntimeError, ValueError) as error:
                    st.session_state.pop("financial_qa_answer", None)
                    st.error(str(error))
        else:
            st.warning("Please enter a financial question.")

    if "financial_qa_answer" in st.session_state:
        st.subheader("Qwen AI Financial Answer")
        st.info(st.session_state["financial_qa_answer"])
        st.caption(
            "Generated using Qwen 2.5:3B and "
            "Python-calculated financial analysis results."
        )


def show_reports(results):
    st.title("📄 Generate Financial Reports")

    st.write(
        "Generate and download professional financial "
        "analysis reports."
    )

    st.subheader("Word Financial Report")

    st.write(
        "Includes financial KPIs, loan category analysis, "
        "branch performance, repayment risk analysis "
        "and AI explanations."
    )

    if st.button("Generate Word Report", type="primary"):
        with st.spinner("Generating Word report..."):
            try:
                ai_result = st.session_state.get("ai_result")

                if ai_result is None:
                    ai_result = generate_financial_report(results)
                    st.session_state["ai_result"] = ai_result

                report_path = generate_word_report(results, ai_result)

                with open(report_path, "rb") as report_file:
                    report_bytes = report_file.read()

                st.session_state["word_report"] = report_bytes

                st.success(
                    "Word report generated successfully and saved "
                    "in the Sample Reports folder."
                )
                st.caption(f"Saved file: {report_path}")

            except Exception as error:
                st.error(f"Report generation failed: {error}")

    if "word_report" in st.session_state:
        st.download_button(
            "Download Financial Report",
            data=st.session_state["word_report"],
            file_name="Banking_Financial_Analysis_Report.docx",
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "wordprocessingml.document"
            )
        )

    st.divider()
    st.subheader("Excel Financial Analysis Report")

    st.write(
        "Download the calculated financial summaries "
        "for further analysis."
    )

    if st.button("Prepare Excel Analysis Report"):
        excel_data = create_excel_report(results)
        st.session_state["excel_report"] = excel_data
        st.success("Excel analysis report prepared successfully!")

    if "excel_report" in st.session_state:
        st.download_button(
            "Download Excel Analysis Report",
            data=st.session_state["excel_report"],
            file_name="Financial_Analysis_Summary.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            )
        )

    st.divider()
    st.subheader("AI Financial Explanations")

    if st.button("Generate AI Financial Report"):
        with st.spinner("Qwen AI is generating financial explanations..."):
            try:
                ai_result = generate_financial_report(results)
                st.session_state["ai_result"] = ai_result
                st.success("AI financial report generated successfully!")
            except (RuntimeError, ValueError) as error:
                st.error(str(error))

    if "ai_result" in st.session_state:
        ai_result = st.session_state["ai_result"]
        st.caption(f"AI Model: {ai_result['model']}")
        st.markdown(ai_result["report"])


def main():
    st.markdown("""
    <style>
    .stApp {
        background: #0b0b0c;
        color: #f2f2f2;
    }

    [data-testid="stSidebar"] {
        background: #111112;
        border-right: 1px solid #292929;
    }

    [data-testid="stSidebar"] > div:first-child {
        background: #111112;
    }

    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p {
        color: #a9a9a9;
    }

    [data-testid="stSidebar"] .stButton > button {
        min-height: 46px;
        border-radius: 9px;
        border: 1px solid #303033;
        background: #1a1a1d;
        color: #dedede;
        text-align: left;
        padding: 0.55rem 0.85rem;
        font-weight: 500;
        transition: all 0.15s ease-in-out;
    }

    [data-testid="stSidebar"] .stButton > button:hover {
        border-color: #c69a48;
        color: #ffffff;
        background: #24211b;
    }

    [data-testid="stSidebar"] .stButton > button[kind="primary"] {
        background: #c69a48;
        border: 1px solid #c69a48;
        color: #111111;
        font-weight: 700;
    }

    [data-testid="stSidebar"] .stButton > button[kind="primary"] p {
        color: #111111 !important;
    }

    .nav-brand {
        padding: 12px 8px 18px 8px;
        margin-bottom: 16px;
        border-bottom: 1px solid #303033;
    }

    .nav-brand-mark {
        color: #c69a48;
        font-size: 12px;
        letter-spacing: 3px;
        font-weight: 800;
        margin-bottom: 7px;
    }

    .nav-brand-title {
        color: #ffffff;
        font-size: 22px;
        line-height: 1.15;
        font-weight: 800;
        letter-spacing: 0.5px;
    }

    .nav-brand-subtitle {
        color: #929292;
        font-size: 11px;
        margin-top: 7px;
        letter-spacing: 0.7px;
    }

    .nav-section {
        color: #c69a48;
        font-size: 10px;
        font-weight: 800;
        letter-spacing: 1.8px;
        margin: 19px 0 8px 4px;
    }

    .nav-status {
        margin-top: 20px;
        padding: 13px;
        border: 1px solid #303033;
        border-radius: 10px;
        background: #18181a;
        color: #c9c9c9;
        font-size: 12px;
        line-height: 1.6;
    }

    .nav-status strong {
        color: #ffffff;
    }

    [data-testid="stSidebar"] hr {
        border-color: #303033;
        margin: 12px 0;
    }

    h1, h2, h3 {
        color: #f5f5f5;
    }

    [data-testid="stMetric"] {
        background: #171719;
        border: 1px solid #303033;
        border-radius: 12px;
        padding: 14px 16px;
    }

    [data-testid="stMetricLabel"] p {
        color: #aaaaaa;
    }

    [data-testid="stDataFrame"] {
        border: 1px solid #303033;
        border-radius: 10px;
    }
    </style>
    """, unsafe_allow_html=True)

    st.sidebar.markdown("""
    <div class="nav-brand">
        <div class="nav-brand-mark">BANKING INTELLIGENCE</div>
        <div class="nav-brand-title">RISK<br>ANALYTICS</div>
        <div class="nav-brand-subtitle">
            PART 02 &nbsp; / &nbsp; AI REPORT GENERATOR
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.session_state.setdefault("dashboard_navigation", "Upload Data")
    current_page = st.session_state["dashboard_navigation"]

    def navigation_button(label, page, number):
        st.sidebar.button(
            f"{number}   {label}",
            key=f"nav_{page.lower().replace(' ', '_').replace('&', 'and')}",
            use_container_width=True,
            type="primary" if current_page == page else "secondary",
            on_click=lambda selected_page=page: st.session_state.update(
                dashboard_navigation=selected_page
            )
        )

    st.sidebar.markdown(
        '<div class="nav-section">01 / WORKSPACE</div>',
        unsafe_allow_html=True
    )
    navigation_button("Upload Data", "Upload Data", "01")

    st.sidebar.markdown(
        '<div class="nav-section">02 / PORTFOLIO INTELLIGENCE</div>',
        unsafe_allow_html=True
    )
    navigation_button("Financial Overview", "Financial Overview", "02")
    navigation_button("Loan Analysis", "Loan Analysis", "03")
    navigation_button("Branch Analysis", "Branch Analysis", "04")
    navigation_button("Risk Analysis", "Risk Analysis", "05")

    st.sidebar.markdown(
        '<div class="nav-section">03 / AI WORKBENCH</div>',
        unsafe_allow_html=True
    )
    navigation_button(
        "AI Insights & Recommendations",
        "AI Insights & Recommendations",
        "06"
    )
    navigation_button("AI Financial Q&A", "AI Financial Q&A", "07")

    st.sidebar.markdown(
        '<div class="nav-section">04 / REPORT STUDIO</div>',
        unsafe_allow_html=True
    )
    navigation_button("Generate Reports", "Generate Reports", "08")

    if "analysis_results" in st.session_state:
        status_text = (
            "<strong>● ANALYSIS READY</strong><br>"
            "Workbook processed. All analysis sections are available."
        )
    elif "workbook_data" in st.session_state:
        status_text = (
            "<strong>● WORKBOOK LOADED</strong><br>"
            "Calculate financial results to unlock the workspace."
        )
    else:
        status_text = (
            "<strong>● WAITING FOR DATA</strong><br>"
            "Upload your Part 1 banking workbook to begin."
        )

    st.sidebar.markdown(
        f'<div class="nav-status">{status_text}</div>',
        unsafe_allow_html=True
    )

    st.sidebar.caption(
        "PART 1 DATA  ·  PYTHON ANALYTICS  ·  LOCAL QWEN 2.5:3B"
    )

    page = st.session_state["dashboard_navigation"]

    if page == "Upload Data":
        show_upload_page()
        return

    if "analysis_results" not in st.session_state:
        st.title("🏦 Banking Financial Risk Analytics")
        st.warning(
            "Please upload your Excel workbook and calculate "
            "financial results first."
        )

        if st.button("Go to Upload Data"):
            st.session_state["dashboard_navigation"] = "Upload Data"
            st.rerun()

        return

    results = st.session_state["analysis_results"]

    if page == "Financial Overview":
        show_financial_overview(results)
    elif page == "Loan Analysis":
        show_loan_analysis(results)
    elif page == "Branch Analysis":
        show_branch_analysis(results)
    elif page == "Risk Analysis":
        show_risk_analysis(results)
    elif page == "AI Insights & Recommendations":
        show_ai_insights(results)
    elif page == "AI Financial Q&A":
        show_financial_qa(results)
    elif page == "Generate Reports":
        show_reports(results)


if __name__ == "__main__":
    main()
