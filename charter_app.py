import re
from datetime import date
from io import BytesIO

import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt


# ---------------------------------------------------------
# PAGE SETTINGS
# ---------------------------------------------------------

st.set_page_config(
    page_title="Project Charter Builder",
    page_icon="📋",
    layout="wide",
)


# ---------------------------------------------------------
# HELPER FUNCTIONS
# ---------------------------------------------------------

def clean_filename(project_name: str) -> str:
    """
    Convert the project name into a safe filename.
    Example:
    'Reduce Invoice Errors!' becomes 'Reduce_Invoice_Errors'
    """
    cleaned_name = re.sub(r"[^A-Za-z0-9_-]+", "_", project_name)
    cleaned_name = cleaned_name.strip("_")

    return cleaned_name or "Project_Charter"


def add_document_section(
    document: Document,
    heading: str,
    content: str,
) -> None:
    """Add a heading and its corresponding content to the Word file."""

    document.add_heading(heading, level=1)

    if content.strip():
        document.add_paragraph(content.strip())
    else:
        document.add_paragraph("Not provided")


def create_word_charter(charter: dict) -> bytes:
    """
    Generate a Word document from the project charter information.
    Returns the completed document as bytes.
    """

    document = Document()

    # Set page margins
    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    # Set the default font
    normal_style = document.styles["Normal"]
    normal_style.font.name = "Arial"
    normal_style.font.size = Pt(10)

    # Document title
    title = document.add_heading("PROJECT CHARTER", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    project_title = document.add_paragraph()
    project_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    project_title_run = project_title.add_run(charter["project_title"])
    project_title_run.bold = True
    project_title_run.font.size = Pt(14)

    # Basic project information table
    information_table = document.add_table(rows=0, cols=2)
    information_table.style = "Table Grid"

    basic_information = [
        ("Project Lead", charter["project_lead"]),
        ("Department / Tower", charter["department"]),
        ("Project Sponsor", charter["project_sponsor"]),
        ("Process Owner", charter["process_owner"]),
        ("Start Date", charter["start_date"]),
        ("Target Completion Date", charter["target_date"]),
        ("Project Type", charter["project_type"]),
    ]

    for label, value in basic_information:
        row = information_table.add_row().cells
        row[0].text = label
        row[1].text = value if value else "Not provided"

        row[0].paragraphs[0].runs[0].bold = True

    document.add_paragraph()

    # Main charter sections
    add_document_section(
        document,
        "1. Business Case",
        charter["business_case"],
    )

    add_document_section(
        document,
        "2. Problem Statement",
        charter["problem_statement"],
    )

    add_document_section(
        document,
        "3. Goal Statement",
        charter["goal_statement"],
    )

    add_document_section(
        document,
        "4. Scope – In",
        charter["scope_in"],
    )

    add_document_section(
        document,
        "5. Scope – Out",
        charter["scope_out"],
    )

    # Measures table
    document.add_heading("6. Project Measures", level=1)

    measures_table = document.add_table(rows=1, cols=4)
    measures_table.style = "Table Grid"

    headings = measures_table.rows[0].cells
    headings[0].text = "Measure"
    headings[1].text = "Baseline"
    headings[2].text = "Target"
    headings[3].text = "Unit"

    for cell in headings:
        for run in cell.paragraphs[0].runs:
            run.bold = True

    measure_row = measures_table.add_row().cells
    measure_row[0].text = charter["primary_metric"]
    measure_row[1].text = charter["baseline"]
    measure_row[2].text = charter["target"]
    measure_row[3].text = charter["unit"]

    document.add_paragraph()

    add_document_section(
        document,
        "7. Expected Benefits",
        charter["expected_benefits"],
    )

    add_document_section(
        document,
        "8. Key Stakeholders",
        charter["stakeholders"],
    )

    add_document_section(
        document,
        "9. Risks and Constraints",
        charter["risks"],
    )

    add_document_section(
        document,
        "10. Proposed Solution or Improvement Direction",
        charter["proposed_solution"],
    )

    # Approval section
    document.add_heading("11. Charter Approval", level=1)

    approval_table = document.add_table(rows=1, cols=3)
    approval_table.style = "Table Grid"

    approval_headings = approval_table.rows[0].cells
    approval_headings[0].text = "Role"
    approval_headings[1].text = "Name / Signature"
    approval_headings[2].text = "Date"

    for cell in approval_headings:
        for run in cell.paragraphs[0].runs:
            run.bold = True

    for role in ["Project Lead", "Process Owner", "Project Sponsor"]:
        approval_row = approval_table.add_row().cells
        approval_row[0].text = role
        approval_row[1].text = ""
        approval_row[2].text = ""

    # Save the Word file into memory
    output = BytesIO()
    document.save(output)
    output.seek(0)

    return output.getvalue()


# ---------------------------------------------------------
# APP HEADER
# ---------------------------------------------------------

st.title("📋 Project Charter Builder")

st.write(
    "Complete the form below to generate a basic project charter "
    "and download it as a Microsoft Word document."
)

st.info(
    "Start with a clear business problem. Avoid describing the solution "
    "inside the problem statement."
)


# ---------------------------------------------------------
# PROJECT CHARTER FORM
# ---------------------------------------------------------

with st.form("project_charter_form"):

    st.subheader("1. Basic Project Information")

    column1, column2 = st.columns(2)

    with column1:
        project_title = st.text_input(
            "Project title *",
            placeholder="Example: Reduction of Invoice Processing Time",
        )

        project_lead = st.text_input(
            "Project lead *",
            placeholder="Enter the project lead's name",
        )

        department = st.text_input(
            "Department / Tower *",
            placeholder="Example: PTP, RTR, OTC or Operations Support",
        )

        project_type = st.selectbox(
            "Project type",
            [
                "Process Improvement",
                "Yellow Belt",
                "Green Belt",
                "Automation",
                "Standardization",
                "Other",
            ],
        )

    with column2:
        project_sponsor = st.text_input(
            "Project sponsor",
            placeholder="Enter the sponsor's name",
        )

        process_owner = st.text_input(
            "Process owner",
            placeholder="Enter the process owner's name",
        )

        start_date = st.date_input(
            "Start date",
            value=date.today(),
        )

        target_date = st.date_input(
            "Target completion date",
            value=date.today(),
        )

    st.divider()
    st.subheader("2. Business Need")

    business_case = st.text_area(
        "Business case *",
        placeholder=(
            "Why is this project important? Describe the operational, "
            "customer, financial or compliance reason for doing it."
        ),
        height=120,
    )

    problem_statement = st.text_area(
        "Problem statement *",
        placeholder=(
            "Describe what is happening, where it happens, how often it "
            "happens and its impact. Do not include the proposed solution."
        ),
        height=150,
    )

    goal_statement = st.text_area(
        "Goal statement *",
        placeholder=(
            "Example: Reduce average processing time from 15 minutes to "
            "10 minutes by December 2026."
        ),
        height=120,
    )

    st.divider()
    st.subheader("3. Project Scope")

    scope_column1, scope_column2 = st.columns(2)

    with scope_column1:
        scope_in = st.text_area(
            "Scope – In",
            placeholder=(
                "Processes, teams, entities, systems or transaction types "
                "included in the project."
            ),
            height=150,
        )

    with scope_column2:
        scope_out = st.text_area(
            "Scope – Out",
            placeholder=(
                "Processes, teams, systems or activities specifically "
                "excluded from the project."
            ),
            height=150,
        )

    st.divider()
    st.subheader("4. Project Measures")

    metric_column1, metric_column2 = st.columns(2)

    with metric_column1:
        primary_metric = st.text_input(
            "Primary measure *",
            placeholder="Example: Average handling time",
        )

        baseline = st.text_input(
            "Current baseline *",
            placeholder="Example: 15",
        )

    with metric_column2:
        target = st.text_input(
            "Target *",
            placeholder="Example: 10",
        )

        unit = st.text_input(
            "Unit of measure",
            placeholder="Example: minutes per transaction",
        )

    st.divider()
    st.subheader("5. Benefits and Stakeholders")

    expected_benefits = st.text_area(
        "Expected benefits",
        placeholder=(
            "Examples: time saved, reduced errors, faster processing, "
            "improved compliance or better customer experience."
        ),
        height=130,
    )

    stakeholders = st.text_area(
        "Key stakeholders",
        placeholder=(
            "List the teams, process owners, customers, sponsors or other "
            "groups affected by the project."
        ),
        height=120,
    )

    risks = st.text_area(
        "Risks and constraints",
        placeholder=(
            "Examples: limited data, system dependency, stakeholder "
            "availability, policy restrictions or implementation timing."
        ),
        height=120,
    )

    proposed_solution = st.text_area(
        "Proposed solution or improvement direction",
        placeholder=(
            "Enter the current improvement idea. This can still change "
            "after the process and root causes are analyzed."
        ),
        height=120,
    )

    submit_button = st.form_submit_button(
        "Generate Project Charter",
        type="primary",
        use_container_width=True,
    )


# ---------------------------------------------------------
# VALIDATION AND DOCUMENT GENERATION
# ---------------------------------------------------------

if submit_button:

    required_fields = {
        "Project title": project_title,
        "Project lead": project_lead,
        "Department / Tower": department,
        "Business case": business_case,
        "Problem statement": problem_statement,
        "Goal statement": goal_statement,
        "Primary measure": primary_metric,
        "Current baseline": baseline,
        "Target": target,
    }

    missing_fields = [
        field_name
        for field_name, field_value in required_fields.items()
        if not field_value.strip()
    ]

    if missing_fields:
        st.error(
            "Please complete the following required fields: "
            + ", ".join(missing_fields)
        )

    elif target_date < start_date:
        st.error(
            "The target completion date cannot be earlier than the start date."
        )

    else:
        charter_data = {
            "project_title": project_title.strip(),
            "project_lead": project_lead.strip(),
            "department": department.strip(),
            "project_type": project_type,
            "project_sponsor": project_sponsor.strip(),
            "process_owner": process_owner.strip(),
            "start_date": start_date.strftime("%d %B %Y"),
            "target_date": target_date.strftime("%d %B %Y"),
            "business_case": business_case.strip(),
            "problem_statement": problem_statement.strip(),
            "goal_statement": goal_statement.strip(),
            "scope_in": scope_in.strip(),
            "scope_out": scope_out.strip(),
            "primary_metric": primary_metric.strip(),
            "baseline": baseline.strip(),
            "target": target.strip(),
            "unit": unit.strip(),
            "expected_benefits": expected_benefits.strip(),
            "stakeholders": stakeholders.strip(),
            "risks": risks.strip(),
            "proposed_solution": proposed_solution.strip(),
        }

        word_document = create_word_charter(charter_data)

        # Store the result so it remains available for download
        st.session_state["charter_data"] = charter_data
        st.session_state["word_document"] = word_document

        st.success("The project charter was generated successfully.")


# ---------------------------------------------------------
# CHARTER PREVIEW AND DOWNLOAD
# ---------------------------------------------------------

if (
    "charter_data" in st.session_state
    and "word_document" in st.session_state
):

    charter = st.session_state["charter_data"]

    st.divider()
    st.header("Project Charter Preview")

    st.subheader(charter["project_title"])

    preview_column1, preview_column2 = st.columns(2)

    with preview_column1:
        st.write(f"**Project Lead:** {charter['project_lead']}")
        st.write(f"**Department / Tower:** {charter['department']}")
        st.write(f"**Project Type:** {charter['project_type']}")
        st.write(f"**Start Date:** {charter['start_date']}")

    with preview_column2:
        st.write(
            f"**Project Sponsor:** "
            f"{charter['project_sponsor'] or 'Not provided'}"
        )
        st.write(
            f"**Process Owner:** "
            f"{charter['process_owner'] or 'Not provided'}"
        )
        st.write(f"**Target Date:** {charter['target_date']}")

    with st.expander("Business Case", expanded=True):
        st.write(charter["business_case"])

    with st.expander("Problem Statement", expanded=True):
        st.write(charter["problem_statement"])

    with st.expander("Goal Statement", expanded=True):
        st.write(charter["goal_statement"])

    measure_column1, measure_column2, measure_column3 = st.columns(3)

    measure_column1.metric(
        "Primary Measure",
        charter["primary_metric"],
    )

    measure_column2.metric(
        "Baseline",
        charter["baseline"],
    )

    measure_column3.metric(
        "Target",
        charter["target"],
    )

    file_name = clean_filename(charter["project_title"])

    st.download_button(
        label="Download Project Charter as Word",
        data=st.session_state["word_document"],
        file_name=f"{file_name}_Project_Charter.docx",
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        ),
        type="primary",
        use_container_width=True,
    )