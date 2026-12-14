
from pathlib import Path
from datetime import datetime

import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


REPORT_FOLDER = Path(__file__).resolve().parent / "sample_reports"

REPORT_FOLDER.mkdir(exist_ok=True)

REPORT_TITLE = "Banking & Financial Risk Analytics"

REPORT_SUBTITLE = "AI-Powered Financial Analysis Report"

FONT_NAME = "Arial"

HEADING_COLOR = RGBColor(31, 78, 121)

def format_table(table):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    table.autofit = True

    for row in table.rows:
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_after = Pt(4)

                for run in paragraph.runs:
                    run.font.name = FONT_NAME
                    run.font.size = Pt(9)

def format_currency(value):
    return f"₹{value:,.2f}"


def format_number(value):
    return f"{value:,.0f}"


def add_header_footer(doc):
    section = doc.sections[0]

    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)

    header = section.header
    header_paragraph = header.paragraphs[0]
    header_paragraph.text = REPORT_TITLE
    header_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    for run in header_paragraph.runs:
        run.font.name = FONT_NAME
        run.font.size = Pt(8)
        run.font.color.rgb = HEADING_COLOR

    footer = section.footer
    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    footer_run = footer_paragraph.add_run(
        "Banking & Financial Risk Analytics | Page "
    )

    footer_run.font.name = FONT_NAME
    footer_run.font.size = Pt(8)

    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    footer_paragraph._p.append(field)


def add_title_page(doc):
    doc.add_paragraph("\n\n\n")

    title = doc.add_heading(REPORT_TITLE, level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for run in title.runs:
        run.font.name = FONT_NAME
        run.font.size = Pt(26)
        run.font.color.rgb = HEADING_COLOR

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = subtitle.add_run(REPORT_SUBTITLE)
    run.font.name = FONT_NAME
    run.font.size = Pt(16)
    run.bold = True

    doc.add_paragraph("\n")

    date_paragraph = doc.add_paragraph()
    date_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    date_run = date_paragraph.add_run(
        f"Report Generated: {datetime.now().strftime('%d %B %Y')}"
    )

    date_run.font.size = Pt(11)

    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER

    note_run = note.add_run(
        "Prepared using Python-based financial analysis "
        "and local Qwen AI explanations"
    )

    note_run.font.size = Pt(10)
    note_run.italic = True

    doc.add_page_break()


def add_section_heading(doc, heading):
    paragraph = doc.add_heading(heading, level=1)

    for run in paragraph.runs:
        run.font.name = FONT_NAME
        run.font.color.rgb = HEADING_COLOR
        run.font.size = Pt(16)

    return paragraph


def add_kpi_table(doc, kpis):
    add_section_heading(doc, "Executive Financial Overview")

    table = doc.add_table(rows=1, cols=2)

    header_cells = table.rows[0].cells
    header_cells[0].text = "Financial KPI"
    header_cells[1].text = "Calculated Result"

    for cell in header_cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True
                run.font.color.rgb = RGBColor(255, 255, 255)

        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "1F4E79")
        cell._tc.get_or_add_tcPr().append(shading)

    currency_kpis = [
        "Total Loan Amount",
        "Repayments Received",
        "Outstanding Amount"
    ]

    for name, value in kpis.items():
        cells = table.add_row().cells
        cells[0].text = name

        if name in currency_kpis:
            cells[1].text = format_currency(value)
        elif isinstance(value, (int, float)):
            cells[1].text = (
                f"{value:.2f}%"
                if "Percentage" in name
                else format_number(value)
            )
        else:
            cells[1].text = str(value)

    format_table(table)

    doc.add_paragraph(
        "Note: All financial figures in this section are calculated "
        "using Python from the validated Excel workbook."
    )

def add_loan_category_table(doc, category_summary):
    add_section_heading(doc, "Loan Category Analysis")

    table = doc.add_table(rows=1, cols=6)

    headers = [
        "Loan Type",
        "Total Loans",
        "Loan Amount",
        "Repayments",
        "Outstanding",
        "Overdue Loans"
    ]

    for cell, heading in zip(table.rows[0].cells, headers):
        cell.text = heading

        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(8)
                run.font.color.rgb = RGBColor(255, 255, 255)

        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "1F4E79")
        cell._tc.get_or_add_tcPr().append(shading)

    for _, row in category_summary.iterrows():
        cells = table.add_row().cells

        cells[0].text = str(row["Loan_Type"])
        cells[1].text = format_number(row["Total_Loans"])
        cells[2].text = format_currency(row["Total_Loan_Amount"])
        cells[3].text = format_currency(row["Repayments_Received"])
        cells[4].text = format_currency(row["Outstanding_Amount"])
        cells[5].text = format_number(row["Overdue_Loans"])

    format_table(table)

    doc.add_paragraph(
        "This analysis compares loan volumes, loan amounts, "
        "repayments and overdue loans across loan categories. "
        "The figures are calculated by Python."
    )

def add_branch_table(doc, branch_summary):
    add_section_heading(doc, "Branch Performance Analysis")

    table = doc.add_table(rows=1, cols=7)

    headers = [
        "Branch ID",
        "Branch Name",
        "City",
        "Total Loans",
        "Loan Amount",
        "Outstanding",
        "Overdue Loans"
    ]

    for cell, heading in zip(table.rows[0].cells, headers):
        cell.text = heading

        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(8)
                run.font.color.rgb = RGBColor(255, 255, 255)

        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "1F4E79")
        cell._tc.get_or_add_tcPr().append(shading)

    for _, row in branch_summary.iterrows():
        cells = table.add_row().cells

        cells[0].text = str(row["Branch_ID"])
        cells[1].text = str(row["Branch_Name"])
        cells[2].text = str(row["City"])
        cells[3].text = format_number(row["Total_Loans"])
        cells[4].text = format_currency(row["Total_Loan_Amount"])
        cells[5].text = format_currency(row["Outstanding_Amount"])
        cells[6].text = format_number(row["Overdue_Loans"])

    format_table(table)

    doc.add_paragraph(
        "Branch-level analysis helps management monitor loan "
        "distribution, outstanding balances and overdue loans. "
        "These results are aggregated using Python."
    )


def add_risk_table(doc, risk_summary):
    add_section_heading(doc, "Repayment and Risk Analysis")

    table = doc.add_table(rows=1, cols=3)

    headers = [
        "Risk / Review Category",
        "Repayment Records",
        "Outstanding Amount"
    ]

    for cell, heading in zip(table.rows[0].cells, headers):
        cell.text = heading

        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(9)
                run.font.color.rgb = RGBColor(255, 255, 255)

        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "1F4E79")
        cell._tc.get_or_add_tcPr().append(shading)

    for _, row in risk_summary.iterrows():
        cells = table.add_row().cells

        cells[0].text = str(row["Risk Category"])
        cells[1].text = format_number(row["Repayment_Records"])
        cells[2].text = format_currency(row["Outstanding_Amount"])

    format_table(table)

    doc.add_paragraph(
        "Data-quality note: Records classified as 'Review Required' "
        "contain date-related validation issues in the source workbook. "
        "They require investigation and must not automatically be "
        "treated as confirmed high-credit-risk records."
    )


def add_ai_explanations(doc, ai_result):
    add_section_heading(doc, "AI-Generated Financial Explanations")

    model_name = ai_result["model"]
    report_text = ai_result["report"]

    paragraph = doc.add_paragraph()
    run = paragraph.add_run(f"AI Model Used: {model_name}")
    run.bold = True
    run.font.size = Pt(10)

    doc.add_paragraph(
        "The following qualitative explanations and recommendations "
        "were generated by the local Qwen AI model. Financial figures "
        "are calculated separately by Python."
    )

    for line in report_text.splitlines():
        line = line.strip()

        if not line:
            continue

        if line.startswith("# "):
            heading = doc.add_heading(line[2:].strip(), level=2)

            for run in heading.runs:
                run.font.color.rgb = HEADING_COLOR

        elif line.startswith("## "):
            heading = doc.add_heading(line[3:].strip(), level=2)

            for run in heading.runs:
                run.font.color.rgb = HEADING_COLOR

        elif line.startswith(("- ", "* ")):
            doc.add_paragraph(
                line[2:].strip(),
                style="List Bullet"
            )

        else:
            doc.add_paragraph(line)


def generate_word_report(analysis_results, ai_result, output_path=None):
    required_keys = [
        "kpis",
        "branch_summary",
        "loan_category_summary",
        "risk_summary"
    ]

    for key in required_keys:
        if key not in analysis_results:
            raise ValueError(f"Missing analysis result: {key}")

    if not ai_result.get("report"):
        raise ValueError("AI report is empty.")

    doc = Document()

    doc.core_properties.title = REPORT_TITLE
    doc.core_properties.subject = REPORT_SUBTITLE
    doc.core_properties.author = "Banking Financial Risk Analytics"

    add_header_footer(doc)
    add_title_page(doc)

    add_kpi_table(
        doc,
        analysis_results["kpis"]
    )

    add_loan_category_table(
        doc,
        analysis_results["loan_category_summary"]
    )

    add_branch_table(
        doc,
        analysis_results["branch_summary"]
    )

    add_risk_table(
        doc,
        analysis_results["risk_summary"]
    )

    add_ai_explanations(
        doc,
        ai_result
    )

    if output_path is None:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = (
            REPORT_FOLDER
            / f"Banking_Financial_Analysis_Report_{timestamp}.docx"
        )
    else:
        output_path = Path(output_path)

    output_path.parent.mkdir(parents=True, exist_ok=True)

    doc.save(output_path)

    return output_path
