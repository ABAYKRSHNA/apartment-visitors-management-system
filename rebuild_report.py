import copy
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
SOURCE = BASE / "Apartment_Visitors_Management_System_Practical_Report.docx"
OUTPUT_DOCX = BASE / "Proj based Learning Documentation format-adbms UPDATED.docx"

old = Document(SOURCE)
doc = Document()
section = doc.sections[0]
section.top_margin = Inches(0.7)
section.bottom_margin = Inches(0.7)
section.left_margin = Inches(0.85)
section.right_margin = Inches(0.85)

styles = doc.styles
styles["Normal"].font.name = "Times New Roman"
styles["Normal"].font.size = Pt(12)
styles["Normal"].paragraph_format.line_spacing = 1.15
styles["Normal"].paragraph_format.space_after = Pt(6)
styles["Normal"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

for level, size in ((1, 16), (2, 13), (3, 12)):
    style = styles[f"Heading {level}"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(size)
    style.font.bold = True
    style.paragraph_format.keep_with_next = True
    style.paragraph_format.space_before = Pt(10)
    style.paragraph_format.space_after = Pt(6)


def add_centered(text="", size=12, bold=False, before=0):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(4)
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    return paragraph


# Cover page
add_centered("PROJECT-BASED PRACTICAL REPORT", 16, True, 65)
add_centered("Master of Computer Applications (MCA), 1st Semester", 14, True, 18)
add_centered("Project Title", 12, True, 28)
add_centered("TruGate: Apartment Visitor Management System", 18, True, 4)
add_centered("Submitted in partial fulfilment of the requirements of", 12, False, 18)
add_centered("Advanced Database Management System Practical (26MCD1L211)", 12, True, 2)
add_centered("for I Semester during the academic year 2026-27", 12, False, 2)
add_centered("Submitted by", 12, True, 30)
add_centered("Candidate Name: abay krishna", 12, False, 2)
add_centered("Candidate Reg. no.: 26mcaa02", 12, False, 2)
add_centered("Under the guidance of", 12, True, 22)
add_centered("dr. r kumar", 12, True, 2)

doc.add_page_break()

# Second page: table of contents
heading = doc.add_paragraph()
heading.style = styles["Heading 1"]
heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
heading.add_run("Table of Contents")

contents = [
    ("1. Title of the Project", "4"),
    ("2. Introduction", "5"),
    ("2.1 Objectives", "7"),
    ("2.2 Scope", "8"),
    ("3. Software Specifications", "12"),
    ("4. Workflow of the Project", "16"),
    ("5. Modules of the Project", "22"),
    ("6. Database Design and Implementation", "29"),
    ("7. Source Code", "42"),
    ("8. Features of the Project", "50"),
    ("9. Future Enhancements", "52"),
    ("10. Conclusion", "54"),
    ("Appendix", "55"),
    ("References", "56"),
]
for title, page in contents:
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(3)
    paragraph.paragraph_format.tab_stops.add_tab_stop(Inches(6.05), WD_TAB_ALIGNMENT.RIGHT)
    paragraph.add_run(title)
    paragraph.add_run("\t" + page)

doc.add_page_break()

# Candidate certificate
heading = doc.add_paragraph()
heading.style = styles["Heading 1"]
heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
heading.add_run("Candidate and Submission Certificate")

certificate_paragraphs = [
    "I confirm that I prepared this report for the Advanced Database Management System Practical. I designed, built, tested, documented, and imported the Apartment Visitor Management System as part of the MCA First Semester practical work.",
    "Candidate Name: abay krishna\nCandidate Registration Number: 26mcaa02\nGuide Name: dr. r kumar\nCourse: Master of Computer Applications (MCA), 1st Semester",
    "Project Title: TruGate: Apartment Visitor Management System\nPractical Course Title: Advanced Database Management System Practical (26MCD1L211)\nAcademic Year: 2026-27",
]
for text in certificate_paragraphs:
    doc.add_paragraph(text)

doc.add_page_break()

# Copy the report body beginning with the title section.
replacements = (
    "Kristu Jayanti (Deemed to be University)",
    "KRISTU JAYANTI INSTITUTE OF TECHNOLOGY",
    "Kristu Jayanti Institute of Technology",
    "Kristu Jayanti",
    "KRISTU JAYANTI",
)
copy_started = False
for old_paragraph in old.paragraphs:
    text = old_paragraph.text
    if text.strip() == "1. Title of the Project":
        copy_started = True
    if not copy_started:
        continue
    if not text.strip() and not copy_started:
        continue
    style_name = old_paragraph.style.name
    if style_name.startswith("Heading"):
        try:
            paragraph = doc.add_paragraph(style=style_name)
        except KeyError:
            paragraph = doc.add_paragraph()
    else:
        paragraph = doc.add_paragraph()
    for value in replacements if False else []:
        pass
    cleaned_text = text
    for value in replacements:
        cleaned_text = cleaned_text.replace(value, "")
    paragraph.text = cleaned_text

# Remove all excluded institution-name variants from paragraphs, tables, headers and footers.
replacements = (
    "Kristu Jayanti (Deemed to be University)",
    "KRISTU JAYANTI INSTITUTE OF TECHNOLOGY",
    "Kristu Jayanti Institute of Technology",
    "Kristu Jayanti",
    "KRISTU JAYANTI",
)


def clean_xml_text(root):
    for node in root.iter():
        if node.tag.endswith("}t") and node.text:
            for value in replacements:
                node.text = node.text.replace(value, "")


clean_xml_text(doc.element)
for sec in doc.sections:
    clean_xml_text(sec.header._element)
    clean_xml_text(sec.footer._element)

# Remove paragraph and page borders while retaining readable table borders.
for element in doc.element.iter():
    if element.tag.endswith("}pgBorders") or element.tag.endswith("}pBdr"):
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)

# Add a page-number footer.
for sec in doc.sections:
    footer = sec.footer
    paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    paragraph.text = ""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run("Page ")
    run.font.name = "Times Roman"
    run.font.size = Pt(10)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.addnext(begin)
    begin.addnext(instruction)
    instruction.addnext(end)

doc.core_properties.title = "TruGate: Apartment Visitor Management System"
doc.core_properties.subject = "Advanced Database Management System Practical (26MCD1L211)"
doc.core_properties.author = "abay krishna"
doc.save(OUTPUT_DOCX)
print(OUTPUT_DOCX)
