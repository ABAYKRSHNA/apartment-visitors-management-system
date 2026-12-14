from copy import deepcopy
from pathlib import Path

import fitz
from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
SOURCE = BASE / "Apartment_Visitors_Management_System_Practical_Report.docx"
OUTPUT_DOCX = BASE / "Proj based Learning Documentation format-adbms UPDATED.docx"
OUTPUT_PDF = BASE / "Proj based Learning Documentation format-adbms UPDATED.pdf"
LOGO_CROP = Path(r"C:\temp\kj_logo_crop.png")
EVIDENCE = Path(r"C:\Users\abayz\.copilot\session-state\3fd07e56-f394-4620-9986-0147a97d222e\files")

old = Document(SOURCE)
doc = Document()

section = doc.sections[0]
section.top_margin = Inches(0.55)
section.bottom_margin = Inches(0.55)
section.left_margin = Inches(0.75)
section.right_margin = Inches(0.75)
section.header_distance = Inches(0.25)
section.footer_distance = Inches(0.25)

styles = doc.styles
styles["Normal"].font.name = "Times New Roman"
styles["Normal"].font.size = Pt(12)
styles["Normal"].font.color.rgb = RGBColor(0, 0, 0)
styles["Normal"].paragraph_format.line_spacing = 1.08
styles["Normal"].paragraph_format.space_after = Pt(4)
styles["Normal"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

for level, size in ((1, 12), (2, 12), (3, 12)):
    style = styles[f"Heading {level}"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(size)
    style.font.bold = True
    style.font.color.rgb = RGBColor(0, 0, 0)
    style.paragraph_format.keep_with_next = True
    style.paragraph_format.space_before = Pt(7)
    style.paragraph_format.space_after = Pt(4)
    style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=80, bottom=80, end=80):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def add_page_border(sec):
    sect_pr = sec._sectPr
    pg_borders = sect_pr.find(qn("w:pgBorders"))
    if pg_borders is None:
        pg_borders = OxmlElement("w:pgBorders")
        pg_borders.set(qn("w:offsetFrom"), "page")
        sect_pr.append(pg_borders)
    for edge in ("top", "left", "bottom", "right"):
        tag = pg_borders.find(qn(f"w:{edge}"))
        if tag is None:
            tag = OxmlElement(f"w:{edge}")
            pg_borders.append(tag)
        tag.set(qn("w:val"), "single")
        tag.set(qn("w:sz"), "8")
        tag.set(qn("w:space"), "24")
        tag.set(qn("w:color"), "000000")


def add_right_page_number(sec):
    footer = sec.footer
    paragraph = footer.paragraphs[0]
    paragraph.text = ""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.paragraph_format.right_indent = Inches(0.2)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = "PAGE"
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    result = OxmlElement("w:t")
    result.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instruction)
    run._r.append(separate)
    run._r.append(result)
    run._r.append(end)
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)


def add_center(text, size=12, bold=False, before=0, after=4):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    return paragraph


# Cover page, matching the supplied first-page structure.
if LOGO_CROP.exists():
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(8)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.add_run().add_picture(str(LOGO_CROP), width=Inches(3.25))

add_center("KRISTU JAYANTI INSTITUTE OF TECHNOLOGY", 14, True, 0, 2)
add_center("AUTONOMOUS", 8, True, 0, 0)
add_center("Bengaluru - India", 8, False, 0, 4)
add_center("Master of Computer Applications", 12, True, 8, 0)
add_center("Master of Computer Applications - Project Report", 8, False, 0, 20)
add_center("Project-based Practical Report on", 12, False, 0, 5)
add_center("Apartment Visitor Management System", 12, True, 0, 22)
add_center("Submitted in partial fulfilment of the requirements of", 12, False, 0, 2)
add_center("Advanced Database Management System Practical (26MCD1L211)", 12, True, 0, 2)
add_center("for I Semester in the academic year 2026-27", 12, False, 0, 22)
add_center("Submitted by", 12, False, 0, 6)
add_center("Candidate Name: abay krishna", 12, False, 0, 2)
add_center("Candidate Reg. no.: 26mcaa02", 12, False, 0, 18)
add_center("Under the guidance of", 12, False, 0, 2)
add_center("dr. r kumar", 12, True, 0, 0)

doc.add_page_break()

# Second page: exactly styled Table of Contents.
heading = doc.add_paragraph()
heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
heading.paragraph_format.space_after = Pt(10)
run = heading.add_run("Table of Contents")
run.bold = True
run.font.name = "Times New Roman"
run.font.size = Pt(12)

toc_rows = [
    ("1", "Introduction"),
    ("2", "Project Description"),
    ("3", "Objectives"),
    ("4", "Scope"),
    ("5", "Software Specifications"),
    ("6", "Entity and Attribute Identification"),
    ("7", "Workflow of the Project"),
    ("8", "Database Design"),
    ("9", "ER Diagram"),
    ("10", "Relational Schema"),
    ("11", "Normalization"),
    ("12", "Database Creation and Queries"),
    ("13", "Data Querying, Views and Procedures"),
    ("14", "Joins"),
    ("15", "Aggregate Functions"),
    ("16", "Transactions and Data Integrity"),
    ("17", "Modules of the Project - Phase-wise Design and Execution"),
    ("18", "Source Code"),
    ("19", "Features of the Project"),
    ("20", "Testing and Results"),
    ("21", "Future Enhancements"),
    ("22", "Conclusion"),
    ("23", "References"),
    ("24", "Appendix"),
]
table = doc.add_table(rows=1, cols=3)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.autofit = False
widths = (Inches(0.55), Inches(5.45), Inches(0.7))
headers = ("S. No.", "Topic", "Pages")
for i, text in enumerate(headers):
    cell = table.rows[0].cells[i]
    cell.width = widths[i]
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_margins(cell)
    set_cell_shading(cell, "FFFFFF")
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
for number, topic in toc_rows:
    cells = table.add_row().cells
    values = (number, topic, "")
    for i, text in enumerate(values):
        cells[i].width = widths[i]
        cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_margins(cells[i])
        p = cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i != 1 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)

# Copy the detailed report body after title/body section 1.
start_copy = False
database_evidence = [
    (
        "7.3 Database Import Screenshot",
        "01_schema_import.png",
        "MySQL Workbench Schema Import",
        "This Workbench view records the initial import of avms_db.sql into the MySQL environment. The import created the database objects rather than constructing them only through the application, so the evidence confirms that the schema can be reproduced on another machine. The database navigator, selected schema name, and successful object creation show the environment used during testing. I checked the connection, selected the correct schema, and verified the script output before entering application data.",
    ),
    (
        "8. Phase I Database Tables and Keys Screenshot",
        "02_show_tables.png",
        "MySQL Workbench - SHOW TABLES",
        "The SHOW TABLES result lists the relational objects created in avms_db. Each table maps to a separate area of the visitor process: people, residential addresses, staff, visits, vehicles, and stored procedures. I used this result after executing the SQL script to verify that no table name or schema object was missed. The output also proved that the database was ready for foreign-key creation and test inserts.",
    ),
    (
        "9.3 VISIT_RECORD Structure Screenshot",
        "03_visit_schema.png",
        "MySQL Workbench - VISIT_RECORD Structure",
        "This Workbench table-definition view shows the VISIT_RECORD columns, their data types, primary-key status, default values, and foreign-key relationships. Entry time is an important audit attribute because it records exactly when a visitor reaches the gate. Foreign keys connect each visit to visitor, resident, guard, and vehicle information. I examined this structure after importing the script because one incorrect key or data type could prevent the Python application from inserting a complete visit.",
    ),
    (
        "11.3 Join Result Screenshot",
        "05_join_result.png",
        "MySQL Workbench - Join Query Result",
        "The join result combines separate normalized tables into one readable visit report. Names, flat numbers, blocks, guard details, vehicle numbers, entry times, and exit times become visible in one row instead of several disconnected records. This result directly supports the Flask report and dashboard routes. I verified that the returned rows matched the sample data I inserted and that the foreign keys selected the correct residents and guards.",
    ),
    (
        "12.3 Stored Procedure Screenshot",
        "07_procedure.png",
        "MySQL Workbench - Stored Procedure",
        "This Workbench view documents the stored procedure used to complete a visitor check-out. The procedure updates the relevant visit status and records the exit time in the database. Keeping this operation in MySQL reduces repetitive SQL in the application and gives the project one controlled check-out path. I executed the procedure in Workbench before calling it from Flask, which separated database logic errors from route-level errors.",
    ),
    (
        "13.3 Integrity Constraints Screenshot",
        "06_constraints.png",
        "MySQL Workbench - Constraints and Indexes",
        "The constraints view identifies primary keys, foreign keys, uniqueness, and indexes in the database. These rules stop duplicate or orphaned records before application code has to clean up the problem. I checked these metadata entries in Workbench after the import and before testing transactions. This verification showed that MySQL enforced the relationships on which the visit workflow depends.",
    ),
    (
        "10.3 Resident Master Data Screenshot",
        "04_resident_data.png",
        "MySQL Workbench - Resident Data",
        "This resident-record result verifies the sample data used to connect a visitor with a destination flat and block. The displayed record demonstrates the residential master data used by the check-in form and resident-selection query. I selected this data through Workbench to confirm that resident IDs existed before testing visit creation. This step prevented the application from recording a visit against a missing or incorrect resident.",
    ),
]

evidence_lookup = {
    marker: (image, caption, explanation)
    for marker, image, caption, explanation in database_evidence
}

for old_p in old.paragraphs:
    text = old_p.text.strip()
    if text == "1. Title of the Project":
        start_copy = True
    if not start_copy:
        continue
    if text in ("Table of Contents", "Candidate and Submission Certificate"):
        continue
    new_p = doc.add_paragraph()
    try:
        if old_p.style.name.startswith("Heading"):
            new_p.style = doc.styles[old_p.style.name]
        else:
            new_p.style = doc.styles["Normal"]
    except Exception:
        new_p.style = doc.styles["Normal"]
    for run in old_p.runs:
        run_text = run.text
        if not run_text:
            continue
        new_run = new_p.add_run(run_text)
        new_run.font.name = "Times New Roman"
        new_run.font.size = Pt(12)
        new_run.bold = run.bold
    if not new_p.text.strip():
        new_p.paragraph_format.space_after = Pt(2)

    evidence = evidence_lookup.get(text)
    if evidence:
        image_name, caption, explanation = evidence
        image_path = EVIDENCE / image_name
        if image_path.exists():
            picture = doc.add_paragraph()
            picture.alignment = WD_ALIGN_PARAGRAPH.CENTER
            picture.paragraph_format.space_before = Pt(4)
            picture.paragraph_format.space_after = Pt(4)
            picture.add_run().add_picture(str(image_path), width=Inches(5.8))
            cap = doc.add_paragraph()
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cap.paragraph_format.space_after = Pt(4)
            cap_run = cap.add_run(caption)
            cap_run.bold = True
            cap_run.font.name = "Times New Roman"
            cap_run.font.size = Pt(12)
            explanation_p = doc.add_paragraph()
            explanation_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            explanation_p.paragraph_format.space_after = Pt(6)
            explanation_run = explanation_p.add_run(explanation)
            explanation_run.font.name = "Times New Roman"
            explanation_run.font.size = Pt(12)

# Enforce 12-point Times New Roman, justified paragraphs, and borders throughout.
for p in doc.paragraphs:
    if p.style.name.startswith("Heading"):
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for run in p.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)

for table in doc.tables:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for row in table.rows:
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell)

add_page_border(section)
add_right_page_number(section)

for p in doc.sections[0].header.paragraphs:
    p.text = ""

doc.core_properties.title = "TruGate: Apartment Visitor Management System"
doc.core_properties.subject = "Advanced Database Management System Practical (26MCD1L211)"
doc.core_properties.author = "abay krishna"
doc.save(OUTPUT_DOCX)

# Convert with Microsoft Word.
import win32com.client

word = win32com.client.Dispatch("Word.Application")
word.Visible = False
word_doc = word.Documents.Open(str(OUTPUT_DOCX))
word_doc.ExportAsFixedFormat(str(OUTPUT_PDF), 17)
word_doc.Close(False)
word.Quit()

pdf = fitz.open(OUTPUT_PDF)
print(f"Created {OUTPUT_DOCX}")
print(f"Created {OUTPUT_PDF}")
print(f"Pages: {len(pdf)}")
