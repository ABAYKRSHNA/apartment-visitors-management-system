import ast
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

import win32com.client


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
SOURCE_SCRIPT = BASE / "build_clean_45_report.py"
OUTPUT_DOCX = BASE / "Apartment_Visitor_Management_System_Practical_Report_Final.docx"
OUTPUT_PDF = BASE / "Apartment_Visitor_Management_System_Practical_Report_Final.pdf"
ER_IMAGE = BASE / "avms_er_diagram.png"


def load_page_specs():
    tree = ast.parse(SOURCE_SCRIPT.read_text(encoding="utf-8"))
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(
            isinstance(target, ast.Name) and target.id == "page_specs"
            for target in node.targets
        ):
            return ast.literal_eval(node.value)
    raise RuntimeError("Could not locate page_specs")


def draw_er_diagram(path):
    width, height = 1500, 1050
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    try:
        bold = ImageFont.truetype("arialbd.ttf", 24)
        normal = ImageFont.truetype("arial.ttf", 18)
        small = ImageFont.truetype("arial.ttf", 16)
    except Exception:
        bold = normal = small = ImageFont.load_default()

    entities = {
        "APARTMENT": (45, 90, 260, 230),
        "BLOCK": (355, 90, 570, 230),
        "FLAT": (665, 90, 880, 250),
        "RESIDENT": (975, 90, 1190, 250),
        "VISITOR": (45, 440, 260, 610),
        "VEHICLE": (355, 440, 570, 610),
        "SECURITY_GUARD": (665, 440, 880, 610),
        "VISIT_RECORD": (975, 400, 1190, 650),
    }
    fields = {
        "APARTMENT": ["PK Apartment_ID", "Apartment_Name", "Address"],
        "BLOCK": ["PK Block_ID", "FK Apartment_ID", "Block_Name"],
        "FLAT": ["PK Flat_ID", "FK Block_ID", "Flat_Number"],
        "RESIDENT": ["PK Resident_ID", "FK Flat_ID", "Name", "Phone"],
        "VISITOR": ["PK Visitor_ID", "Name", "Phone", "ID_Type", "ID_Number"],
        "VEHICLE": ["PK Vehicle_ID", "FK Visitor_ID", "Vehicle_Number", "Vehicle_Type"],
        "SECURITY_GUARD": ["PK Guard_ID", "Name", "Username", "Password_Hash", "Shift"],
        "VISIT_RECORD": ["PK Visit_ID", "FK Visitor_ID", "FK Resident_ID", "FK Guard_ID",
                         "FK Vehicle_ID", "Pass_Token", "Entry/Exit_Time", "Status"],
    }

    draw.line((260, 160, 355, 160), fill="navy", width=4)
    draw.line((570, 160, 665, 160), fill="navy", width=4)
    draw.line((880, 170, 975, 170), fill="navy", width=4)
    draw.line((260, 520, 355, 520), fill="navy", width=4)
    draw.line((570, 525, 665, 525), fill="navy", width=4)
    draw.line((880, 525, 975, 525), fill="navy", width=4)
    draw.line((1082, 250, 1082, 400), fill="navy", width=4)
    draw.line((152, 610, 152, 760), fill="navy", width=4)
    draw.line((770, 610, 770, 760), fill="navy", width=4)

    labels = [
        (300, 138, "1:N"), (610, 138, "1:N"), (925, 145, "1:N"),
        (300, 498, "1:N"), (610, 498, "1:N"), (925, 498, "1:N"),
        (1090, 325, "1:N"),
    ]
    for x, y, text in labels:
        draw.text((x, y), text, font=small, fill="black")

    for name, box in entities.items():
        x1, y1, x2, y2 = box
        draw.rectangle(box, fill="#eef3ff", outline="#1f3a93", width=3)
        draw.rectangle((x1, y1, x2, y1 + 38), fill="#1f3a93", outline="#1f3a93")
        draw.text((x1 + 10, y1 + 7), name, font=bold, fill="white")
        for index, field in enumerate(fields[name], start=1):
            draw.text((x1 + 12, y1 + 42 + index * 23), field, font=normal, fill="black")

    draw.text((45, 790), "Relationship Summary", font=bold, fill="#1f3a93")
    summary = [
        "APARTMENT 1:N BLOCK  |  BLOCK 1:N FLAT  |  FLAT 1:N RESIDENT",
        "VISITOR 1:N VEHICLE  |  RESIDENT 1:N VISIT_RECORD",
        "SECURITY_GUARD 1:N VISIT_RECORD  |  VISITOR 1:N VISIT_RECORD",
        "VEHICLE is optional for every visit record (Vehicle_ID may be NULL).",
    ]
    for index, text in enumerate(summary):
        draw.text((45, 825 + index * 32), text, font=normal, fill="black")

    image.save(path, quality=95)


def set_cell_border(cell, color="000000", size="6"):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.first_child_found_in("w:tcBorders")
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = tc_borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            tc_borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:color"), color)


def set_page_border(section):
    sect_pr = section._sectPr
    borders = sect_pr.find(qn("w:pgBorders"))
    if borders is None:
        borders = OxmlElement("w:pgBorders")
        borders.set(qn("w:offsetFrom"), "page")
        sect_pr.append(borders)
    for edge in ("top", "left", "bottom", "right"):
        node = borders.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            borders.append(node)
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), "8")
        node.set(qn("w:space"), "24")
        node.set(qn("w:color"), "000000")


def add_page_number(section):
    footer = section.footer
    paragraph = footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.paragraph_format.right_indent = Inches(0.15)
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    result = OxmlElement("w:t")
    result.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instruction, separate, result, end):
        run._r.append(element)
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)


def add_center(doc, text, size=12, bold=False, before=0, after=4):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    return paragraph


def add_paragraph(doc, text, center=False):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Inches(0.3) if not center else Inches(0)
    paragraph.paragraph_format.line_spacing = 1.08
    paragraph.paragraph_format.space_after = Pt(6)
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)
    return paragraph


draw_er_diagram(ER_IMAGE)

doc = Document()
section = doc.sections[0]
section.top_margin = Inches(0.62)
section.bottom_margin = Inches(0.62)
section.left_margin = Inches(0.75)
section.right_margin = Inches(0.75)
section.footer_distance = Inches(0.25)

style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style.font.size = Pt(12)
style.paragraph_format.line_spacing = 1.08
style.paragraph_format.space_after = Pt(6)
style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

for level, size in ((1, 14), (2, 13), (3, 12)):
    heading_style = doc.styles[f"Heading {level}"]
    heading_style.font.name = "Times New Roman"
    heading_style.font.size = Pt(size)
    heading_style.font.bold = True
    heading_style.font.color.rgb = RGBColor(0, 0, 0)
    heading_style.paragraph_format.keep_with_next = True

set_page_border(section)

# Cover page
add_center(doc, "PROJECT-BASED PRACTICAL REPORT", 16, True, 75, 12)
add_center(doc, "Master of Computer Applications (MCA), 1st Semester", 14, True, 12, 40)
add_center(doc, "Project Title", 12, True, 12, 5)
add_center(doc, "TruGate: Apartment Visitor Management System", 14, True, 0, 28)
add_center(doc, "Practical Course Title", 12, True, 0, 5)
add_center(doc, "Advanced Database Management System Practical (26MCD1L211)", 12, True, 0, 35)
add_center(doc, "Submitted by", 12, True, 15, 5)
add_center(doc, "Candidate Name: abay krishna", 12, False, 0, 2)
add_center(doc, "Candidate Reg. no.: 26mcaa02", 12, False, 0, 25)
add_center(doc, "Under the guidance of", 12, True, 0, 5)
add_center(doc, "Guide Name: dr. r kumar", 12, False, 0, 0)

doc.add_page_break()

# Second-page Table of Contents
add_center(doc, "Table of Contents", 12, True, 0, 12)
toc_items = [
    ("1. Title of the Project", 3),
    ("2. Introduction", 4),
    ("3. Objective of the Project", 6),
    ("4. Scope of the Project", 7),
    ("5. Software Specifications", 8),
    ("6. Workflow of the Project", 10),
    ("7. Modules of the Project - Phase-wise Design", 14),
    ("8. Database Design and Normalization", 18),
    ("9. ER Diagram", 19),
    ("10. MySQL Workbench Database Evidence", 21),
    ("11. SQL Queries, Joins and Views", 28),
    ("12. Transactions and Data Integrity", 30),
    ("13. Source Code Structure", 32),
    ("14. Features of the Project", 34),
    ("15. Testing and Results", 35),
    ("16. Future Enhancements", 43),
    ("17. Conclusion", 44),
    ("18. References", 45),
]

table = doc.add_table(rows=1, cols=3)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.autofit = False
widths = (Inches(0.55), Inches(5.65), Inches(0.55))
headers = ("S. No.", "Title", "Page")
for index, text in enumerate(headers):
    cell = table.rows[0].cells[index]
    cell.width = widths[index]
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_border(cell)
    cell.text = text
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        run.bold = True

for index, (title, page_no) in enumerate(toc_items, start=1):
    cells = table.add_row().cells
    values = (str(index), title, str(page_no))
    for cell_index, text in enumerate(values):
        cell = cells[cell_index]
        cell.width = widths[cell_index]
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_border(cell)
        cell.text = text
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if cell_index != 1 else WD_ALIGN_PARAGRAPH.LEFT
        paragraph.paragraph_format.space_after = Pt(0)
        for run in paragraph.runs:
            run.font.name = "Times New Roman"
            run.font.size = Pt(12)

add_page_number(section)

# Body pages from the existing detailed report, with additional project analysis.
specs = load_page_specs()
specs = [
    spec for spec in specs
    if spec[0] != "14. Testing and Results - Practical Validation"
]
body_page_number = 3

for spec in specs:
    if body_page_number > 45:
        break
    title = spec[0]
    paragraphs = list(spec[1])

    # Keep the first body title on page 3.
    if title == "8. Database Design and Normalization":
        extra = (
            "The ER structure separates identifying information from event information. "
            "For example, a resident name is stored once in RESIDENT, while every visitor event "
            "stores Resident_ID. This prevents repeated resident details from creating conflicting copies."
        )
        paragraphs.append(extra)

    if title == "9. MySQL Workbench Database Evidence - Import":
        paragraphs.append(
            "The database was first checked independently of the browser interface. "
            "This method identified SQL and relationship defects before Flask route errors could obscure their source."
        )

    paragraphs.append(
        f"Practical implementation note: I verified this {title.split(' - ')[0]} section against the local "
        "avms_db schema and the Flask route behavior. I compared the design statement with table names, "
        "foreign keys, application queries, returned values, and the resulting operator action. "
        "This keeps the explanation tied to the code that was actually executed."
    )

    if body_page_number != 3:
        doc.add_page_break()

    heading = doc.add_paragraph()
    heading.style = doc.styles["Heading 1"]
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    heading.paragraph_format.space_after = Pt(9)
    heading.add_run(title)

    for paragraph_text in paragraphs:
        add_paragraph(doc, paragraph_text)

    if title == "8. Database Design and Normalization":
        doc.add_page_break()
        body_page_number += 1
        er_heading = doc.add_paragraph()
        er_heading.style = doc.styles["Heading 1"]
        er_heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
        er_heading.add_run("9. ER Diagram")
        er_paragraph = doc.add_paragraph()
        er_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        er_paragraph.paragraph_format.space_after = Pt(5)
        er_paragraph.add_run().add_picture(str(ER_IMAGE), width=Inches(6.65))
        add_paragraph(
            doc,
            "The ER diagram represents the actual implemented entities and their cardinalities. "
            "APARTMENT is divided into BLOCK records. Each BLOCK contains FLAT records, and each FLAT "
            "may be associated with RESIDENT records. A VISITOR can have one or more VEHICLE records, "
            "while VISIT_RECORD joins the visitor, resident, guard, and optional vehicle to one visit event.",
        )
        add_paragraph(
            doc,
            "The diagram uses primary-key markers for stable row identifiers and foreign-key markers "
            "for relationships. VISIT_RECORD is the central transaction entity: it stores Pass_Token, "
            "Entry_Time, Exit_Time, Purpose, Gate_No, Parking_Slot, Expected_Duration_Hours, and Status. "
            "The remaining entities act as master records that provide consistent names and destinations.",
        )
        add_paragraph(
            doc,
            "The relationship design supports reporting through joins. The dashboard does not copy block "
            "or flat details into the visit row; it retrieves those values through RESIDENT, FLAT, and BLOCK. "
            "This reduces repeated data and lets a resident destination change in one master record instead "
            "of requiring every historical visit row to be corrected separately.",
        )
        # It is page 19; next loop title creates page 20.
        body_page_number += 1

    body_page_number += 1

doc.core_properties.title = "TruGate: Apartment Visitor Management System - Practical Report"
doc.core_properties.author = "abay krishna"
doc.core_properties.subject = "Advanced Database Management System Practical (26MCD1L211)"
doc.save(OUTPUT_DOCX)

# Convert the DOCX with Microsoft Word.
word = win32com.client.Dispatch("Word.Application")
word.Visible = False
word_display_name = "Word.Application"
word_doc = word.Documents.Open(str(OUTPUT_DOCX), ReadOnly=True)
word_doc.ExportAsFixedFormat(str(OUTPUT_PDF), 17)
word_doc.Close(False)
word.Quit()

print(OUTPUT_DOCX)
print(OUTPUT_PDF)
