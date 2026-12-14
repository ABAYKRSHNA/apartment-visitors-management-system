from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
SOURCE = BASE / "Apartment_Visitors_Management_System_Practical_Report.docx"
OUTPUT = BASE / "Proj based Learning Documentation format-adbms UPDATED.docx"

doc = Document(SOURCE)
section = doc.sections[0]
section.top_margin = Inches(0.7)
section.bottom_margin = Inches(0.7)
section.left_margin = Inches(0.85)
section.right_margin = Inches(0.85)

doc.styles["Normal"].font.name = "Times New Roman"
doc.styles["Normal"].font.size = Pt(12)
doc.styles["Normal"].paragraph_format.line_spacing = 1.15
doc.styles["Normal"].paragraph_format.space_after = Pt(6)
doc.styles["Normal"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def delete_paragraph(paragraph):
    element = paragraph._element
    element.getparent().remove(element)
    paragraph._p = paragraph._element = None


# Create the cover page using the first paragraph positions in the source document.
cover = [
    ("PROJECT-BASED PRACTICAL REPORT", 16, True, 65),
    ("Master of Computer Applications (MCA), 1st Semester", 14, True, 18),
    ("Project Title", 12, True, 28),
    ("TruGate: Apartment Visitor Management System", 18, True, 4),
    ("Submitted in partial fulfilment of the requirements of", 12, False, 18),
    ("Advanced Database Management System Practical (26MCD1L211)", 12, True, 2),
    ("for I Semester during the academic year 2026-27", 12, False, 2),
    ("Submitted by", 12, True, 30),
    ("Candidate Name: abay krishna", 12, False, 2),
    ("Candidate Reg. no.: 26mcaa02", 12, False, 2),
    ("Under the guidance of", 12, True, 22),
    ("dr. r kumar", 12, True, 2),
]
for index, (text, size, bold, before) in enumerate(cover):
    if index == 0 and doc.paragraphs:
        paragraph = doc.paragraphs[0]
    elif index < len(doc.paragraphs):
        paragraph = doc.paragraphs[index]
    else:
        paragraph = doc.add_paragraph()
    paragraph.text = text
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(4)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
        run.bold = bold

# Remove the old opening lines and certificate section beyond the cover.
remove_texts = [
    "KRISTU JAYANTI (DEEMED TO BE UNIVERSITY)",
    "Submitted in partial fulfilment of the requirements of",
    "Candidate and Submission Certificate",
    "I confirm that I prepared this report",
    "Candidate: abay krishna",
    "Project Title: Apartment Visitor Management System",
    "Academic Year: 2026-27",
]

# Replace or clear matching paragraphs, but leave Table of Contents and body content.
for paragraph in doc.paragraphs:
    text = paragraph.text.strip()
    if any(text.startswith(item) for item in remove_texts):
        if text.startswith("Submitted in partial fulfilment") or text.startswith("Submitted"):
            continue
        if text == "Candidate and Submission Certificate":
            paragraph.text = ""
        elif text.startswith("I confirm that I prepared"):
            paragraph.text = ""
        elif text.startswith("Candidate: abay krishna") or text.startswith("Project Title:") or text.startswith("Academic Year:"):
            paragraph.text = ""
        else:
            paragraph.text = ""

# Remove every remaining occurrence of the excluded institution name in the XML.
for node in doc.element.iter():
    if node.tag.endswith("}t") and node.text:
        node.text = node.text.replace("Kristu Jayanti (Deemed to be University)", "")
        node.text = node.text.replace("KRISTU JAYANTI INSTITUTE OF TECHNOLOGY", "")
        node.text = node.text.replace("Kristu Jayanti Institute of Technology", "")
        node.text = node.text.replace("Kristu Jayanti", "")
        node.text = node.text.replace("KRISTU JAYANTI", "")

# Make the first content after the cover begin on page two with no page border.
for paragraph in doc.paragraphs:
    if paragraph.text.strip() == "Table of Contents":
        paragraph.paragraph_format.page_break_before = True
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        break

# Remove page and paragraph borders; keep table borders for readability.
for element in doc.element.iter():
    if element.tag.endswith("}pgBorders") or element.tag.endswith("}pBdr"):
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)

# Clear any header text without adding footer fields.
for sec in doc.sections:
    for header_paragraph in sec.header.paragraphs:
        header_paragraph.text = ""

doc.core_properties.title = "TruGate: Apartment Visitor Management System"
doc.core_properties.subject = "Advanced Database Management System Practical (26MCD1L211)"
doc.core_properties.author = "abay krishna"
doc.save(OUTPUT)
print(OUTPUT)
