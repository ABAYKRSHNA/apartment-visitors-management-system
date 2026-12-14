import fitz
from pathlib import Path
import os


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
SOURCE = BASE / "Apartment_Visitor_Management_System_Practical_Report_Final.pdf"
OUTPUT = BASE / "Apartment_Visitor_Management_System_Practical_Report_Final.pdf"
ER_IMAGE = BASE / "avms_er_diagram.png"


pdf = fitz.open(str(SOURCE))

# Remove one duplicate testing page. The remaining testing section has broader coverage.
remove_index = None
for index, page in enumerate(pdf[2:], start=2):
    if "14. Testing and Results - Practical Validation" in page.get_text():
        remove_index = index
        break
if remove_index is not None:
    pdf.delete_page(remove_index)

# Insert a dedicated ER Diagram page after Database Design and Normalization.
insert_at = None
for index, page in enumerate(pdf[2:], start=2):
    text = page.get_text()
    if "8. Database Design and Normalization" in text:
        insert_at = index + 1
        break
if insert_at is None:
    insert_at = 18

er_page = pdf.new_page(insert_at, width=595, height=842)

# Page 2: rebuild the Table of Contents with direct title-to-page mapping.
toc_items = [
    ("1. Title of the Project", "3"),
    ("2. Introduction", "4"),
    ("3. Objective of the Project", "6"),
    ("4. Scope of the Project", "7"),
    ("5. Software Specifications", "8"),
    ("6. Workflow of the Project", "10"),
    ("7. Modules of the Project - Phase-wise Design", "14"),
    ("8. Database Design and Normalization", "18"),
    ("9. ER Diagram", "19"),
    ("10. MySQL Workbench Database Evidence", "21"),
    ("11. SQL Queries, Joins and Views", "28"),
    ("12. Transactions and Data Integrity", "30"),
    ("13. Source Code Structure", "32"),
    ("14. Features of the Project", "34"),
    ("15. Testing and Results", "35"),
    ("16. Future Enhancements", "43"),
    ("17. Conclusion", "44"),
    ("18. References", "45"),
]

toc = pdf[1]
toc.add_redact_annot(toc.rect, fill=(1, 1, 1))
toc.apply_redactions()
toc.draw_rect(fitz.Rect(34, 34, 561, 808), color=(0, 0, 0), width=0.75, overlay=True)
title = "Table of Contents"
toc.insert_text((237, 68), title, fontsize=12, fontname="Times-Bold", overlay=True)

left, right, top, row = 48, 547, 82, 38
height = (len(toc_items) + 1) * row
toc.draw_rect(fitz.Rect(left, top, right, top + height), color=(0, 0, 0), width=0.55, overlay=True)
toc.draw_line((left, top + row), (right, top + row), color=(0, 0, 0), width=0.55, overlay=True)
toc.draw_line((left + 450, top), (left + 450, top + height), color=(0, 0, 0), width=0.55, overlay=True)
toc.insert_text((left + 10, top + 24), "Title", fontsize=12, fontname="Times-Bold", overlay=True)
toc.insert_text((left + 464, top + 24), "Page", fontsize=12, fontname="Times-Bold", overlay=True)
for index, (label, page_no) in enumerate(toc_items):
    y = top + (index + 1) * row
    toc.draw_line((left, y), (right, y), color=(0, 0, 0), width=0.55, overlay=True)
    toc.insert_textbox(fitz.Rect(left + 8, y + 7, left + 440, y + row - 5),
                       label, fontsize=12, fontname="Times-Roman", overlay=True)
    toc.insert_text((left + 464, y + 25), page_no, fontsize=12, fontname="Times-Roman", overlay=True)

toc.insert_text((543, 815), "2", fontsize=12, fontname="Times-Roman", overlay=True)

er_page.draw_rect(fitz.Rect(34, 34, 561, 808), color=(0, 0, 0), width=0.75, overlay=True)
er_page.insert_text((48, 66), "9. ER Diagram", fontsize=12, fontname="Times-Bold", overlay=True)
if ER_IMAGE.exists():
    er_page.insert_image(fitz.Rect(48, 84, 547, 555), filename=str(ER_IMAGE),
                         keep_proportion=True, overlay=True)

explanation = (
    "This entity-relationship diagram represents the implemented avms_db structure. "
    "APARTMENT, BLOCK, FLAT, and RESIDENT describe the apartment destination hierarchy. "
    "VISITOR and VEHICLE identify the incoming person and optional vehicle. SECURITY_GUARD "
    "identifies the operator. VISIT_RECORD is the central transaction entity that joins these "
    "master records to one check-in event. Each visit stores pass, entry and exit details, gate, "
    "parking, purpose, expected duration, and status. The diagram identifies primary keys with PK "
    "and relationships with foreign keys marked FK.\n\n"
    "The structure follows cardinality rules. One apartment contains many blocks; one block contains "
    "many flats; one flat may contain many resident records. One visitor may have many vehicle records, "
    "while one visit references one visitor, one resident, one guard, and an optional vehicle. "
    "Foreign-key constraints prevent orphan child rows. At the application level, joins retrieve the "
    "human-readable flat, block, visitor, and guard values instead of storing repeated text inside "
    "VISIT_RECORD. This design supports reliable reporting, dashboard queries, checkout updates, and "
    "historical retention without changing the master destination records."
)
box = fitz.Rect(48, 575, 547, 790)
er_page.insert_textbox(box, explanation, fontsize=12, fontname="Times-Roman",
                       align=fitz.TEXT_ALIGN_JUSTIFY, lineheight=1.08, overlay=True)
er_page.insert_text((543, 815), "19", fontsize=12, fontname="Times-Roman", overlay=True)

# Redraw borders, clear legacy bottom page numbers, and add one number only on the lower-right.
for index, page in enumerate(pdf):
    page_number = index + 1
    if page_number == 1:
        continue
    # Cover the old footer and add the new number; preserve the border area.
    footer_rect = fitz.Rect(525, 800, 573, 825)
    page.draw_rect(footer_rect, color=(1, 1, 1), fill=(1, 1, 1), overlay=True)
    if page_number != 2 and index != insert_at:
        page.draw_rect(fitz.Rect(34, 34, 561, 808), color=(0, 0, 0), width=0.75, overlay=True)
    page.insert_text((543, 815), str(page_number), fontsize=12,
                     fontname="Times-Roman", overlay=True)

TEMP = BASE / "Apartment_Visitor_Management_System_Practical_Report_Final_temp.pdf"
pdf.save(str(TEMP), garbage=4, deflate=True)
pdf.close()
os.replace(TEMP, OUTPUT)
print(str(OUTPUT))
