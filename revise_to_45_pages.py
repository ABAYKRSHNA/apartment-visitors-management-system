from pathlib import Path
import fitz


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
SOURCE = BASE / "Proj based Learning Documentation format-adbms UPDATED.pdf"
OUTPUT = BASE / "Apartment_Visitor_Management_System_Practical_Report_Final.pdf"
EVIDENCE = Path(r"C:\Users\abayz\.copilot\session-state\3fd07e56-f394-4620-9986-0147a97d222e\files")


def add_border(page):
    rect = page.rect
    page.draw_rect(fitz.Rect(36, 36, rect.width - 36, rect.height - 36),
                   color=(0, 0, 0), width=1)


def add_page_number(page, number):
    page.draw_rect(fitz.Rect(page.rect.width - 82, page.rect.height - 46,
                             page.rect.width - 36, page.rect.height - 26),
                   color=(1, 1, 1), fill=(1, 1, 1), overlay=True)
    page.insert_text((page.rect.width - 48, page.rect.height - 30),
                     str(number), fontsize=12, fontname="Times-Roman",
                     color=(0, 0, 0), overlay=True)


def clear_page(page):
    page.draw_rect(page.rect, color=(1, 1, 1), fill=(1, 1, 1), overlay=True)


def add_heading(page, text, y):
    page.insert_text((44, y), text, fontsize=12, fontname="Times-Bold",
                     color=(0, 0, 0))
    return y + 22


def add_paragraph(page, text, y, height=78):
    rect = fitz.Rect(44, y, page.rect.width - 44, y + height)
    page.insert_textbox(rect, text, fontsize=12, fontname="Times-Roman",
                        color=(0, 0, 0), align=fitz.TEXT_ALIGN_JUSTIFY,
                        lineheight=1.05)
    return y + height


def add_image(page, image_name, caption, y, image_height=180):
    image_path = EVIDENCE / image_name
    if not image_path.exists():
        return y
    page.draw_rect(fitz.Rect(44, y, page.rect.width - 44, y + image_height),
                   color=(0.5, 0.5, 0.5), width=0.5)
    page.insert_image(fitz.Rect(48, y + 4, page.rect.width - 48,
                                y + image_height - 4),
                      filename=str(image_path),
                      keep_proportion=True, overlay=True)
    y += image_height + 8
    rect = fitz.Rect(44, y, page.rect.width - 44, y + 28)
    page.insert_textbox(rect, caption, fontsize=12, fontname="Times-Bold",
                        align=fitz.TEXT_ALIGN_CENTER)
    return y + 34


pdf = fitz.open()
old_pdf = fitz.open(str(SOURCE))
pdf.new_page(width=595, height=842)
pdf.new_page(width=595, height=842)

# Rebuild the cover page without an institution logo or institution name.
cover = pdf[0]
clear_page(cover)
add_border(cover)
page_width = cover.rect.width
cover.insert_text((0, 0), "", fontsize=1)
cover_text = [
    (92, "PROJECT-BASED PRACTICAL REPORT", 16, True),
    (120, "Master of Computer Applications (MCA), 1st Semester", 14, True),
    (172, "Project Title", 12, True),
    (198, "TruGate: Apartment Visitor Management System", 14, True),
    (260, "Practical Course Title", 12, True),
    (286, "Advanced Database Management System Practical (26MCD1L211)", 12, True),
    (348, "Submitted by", 12, True),
    (378, "Candidate Name: abay krishna", 12, False),
    (402, "Candidate Reg. no.: 26mcaa02", 12, False),
    (458, "Under the guidance of", 12, True),
    (488, "Guide Name: dr. r kumar", 12, False),
]
for y, text, size, bold in cover_text:
    font = "Times-Bold" if bold else "Times-Roman"
    width = len(text) * size * 0.50
    cover.insert_text((page_width / 2 - width / 2, y), text,
                      fontsize=size, fontname=font, color=(0, 0, 0))

# Rebuild the second page as a complete, bordered Table of Contents.
toc = pdf[1]
clear_page(toc)
add_border(toc)
toc.insert_text((0, 0), "", fontsize=1)
title = "Table of Contents"
width = len(title) * 12 * 0.50
toc.insert_text((page_width / 2 - width / 2, 68), title,
                fontsize=12, fontname="Times-Bold")

toc_items = [
    ("1. Title of the Project", "3"),
    ("2. Introduction", "4"),
    ("3. Objective of the Project", "7"),
    ("4. Scope of the Project", "9"),
    ("5. Software Specifications", "12"),
    ("6. Workflow of the Project", "16"),
    ("7. Modules of the Project - Phase-wise Design", "20"),
    ("8. Database Schema and MySQL Workbench Evidence", "24"),
    ("9. SQL Queries and Joins", "29"),
    ("10. Transactions and Data Integrity", "31"),
    ("11. Source Code", "32"),
    ("12. Features of the Project", "34"),
    ("13. Future Enhancements", "35"),
    ("14. Conclusion", "35"),
    ("15. Database Verification", "36"),
    ("16. Testing and Results", "40"),
    ("17. References", "45"),
]
left = 44
right = page_width - 44
top = 82
row_height = 31
toc.draw_rect(fitz.Rect(left, top, right, top + (len(toc_items) + 1) * row_height),
              color=(0, 0, 0), width=0.5)
toc.draw_line((left + 390, top), (left + 390, top + (len(toc_items) + 1) * row_height),
              color=(0, 0, 0), width=0.5)
toc.draw_line((left, top + row_height), (right, top + row_height),
              color=(0, 0, 0), width=0.5)
toc.insert_text((left + 12, top + 21), "Topic", fontsize=12, fontname="Times-Bold")
toc.insert_text((left + 405, top + 21), "Page", fontsize=12, fontname="Times-Bold")
for index, (topic, page_no) in enumerate(toc_items):
    y = top + (index + 1) * row_height
    if index:
        toc.draw_line((left, y), (right, y), color=(0, 0, 0), width=0.5)
    toc.insert_textbox(fitz.Rect(left + 8, y + 7, left + 382, y + row_height - 3),
                       topic, fontsize=12, fontname="Times-Roman", lineheight=1.0)
    toc.insert_text((left + 405, y + 21), page_no, fontsize=12, fontname="Times-Roman")
add_page_number(toc, 2)

# Copy the first 35 project pages after their original cover and TOC, excluding
# old repeated appendix pages and any old cover details.
pdf.insert_pdf(old_pdf, from_page=2, to_page=34)
old_pdf.close()

# Add borders and right-side number only to every existing page from page 3 onward.
for index in range(2, len(pdf)):
    add_border(pdf[index])
    add_page_number(pdf[index], index + 1)


def new_page(title, paragraphs, image=None, caption=None):
    page = pdf.new_page(-1, width=595, height=842)
    add_border(page)
    add_heading(page, title, 66)
    y = 92
    for paragraph in paragraphs:
        y = add_paragraph(page, paragraph, y, 88)
        y += 8
    if image:
        y = add_image(page, image, caption, y, 160)
    add_page_number(page, len(pdf))


new_page(
    "15. Database Verification - Practical Setup",
    [
        "I began the database implementation by opening MySQL Workbench and creating the avms_db connection. The SQL script was imported through the Workbench SQL editor, then execution output was checked before any application insert was attempted. I confirmed that the script created each parent table first and inserted the foreign-key-dependent tables afterward.",
        "The Workbench navigator gave a practical visual check of the new schema. I expanded avms_db, examined the table list, and opened each table definition separately. This process helped me identify spelling, key, and data-type problems early. I recorded the successful environment because the report must distinguish planned design from an actually tested implementation."
    ],
    "01_schema_import.png",
    "Figure 15.1: MySQL Workbench execution of the avms_db.sql import script."
)

new_page(
    "16. Database Object Verification",
    [
        "After import, I ran the SHOW TABLES statement in MySQL Workbench. The result included the parent and child tables required by the visit process, while one stored procedure handled the checkout operation. I used this result to verify that the script created all objects under the selected database.",
        "I compared each table with the Flask route that would later use it. APARTMENT, BLOCK, FLAT, and RESIDENT support destination selection. VISITOR and VEHICLE store visitor identity and optional vehicle details. SECURITY_GUARD verifies the operator. VISIT_RECORD joins these entities into one controlled visit transaction."
    ],
    "02_show_tables.png",
    "Figure 16.1: Workbench table list produced by the imported schema."
)

new_page(
    "17. Resident Data Verification",
    [
        "The resident sample rows were selected through Workbench before browser testing. This check proved that the resident master data, flat records, and block records had valid relationships. It also confirmed that the check-in route could populate its resident list without depending on static HTML data.",
        "I selected residents joined with flat and block information and compared the output against the values entered into each table. I then used the same resident IDs in temporary visitor transactions. A mismatch would have produced an invalid foreign-key insert, so this verification reduced error-priority before application testing."
    ],
    "04_resident_data.png",
    "Figure 17.1: Resident master data displayed in MySQL Workbench."
)

new_page(
    "18. VISIT_RECORD Structure and Relationships",
    [
        "I examined the VISIT_RECORD table definition in Workbench because it carries the complete transaction state. The table stores a pass token, visitor identity, resident identity, guard identity, optional vehicle identity, entry and exit times, purpose, gate number, parking slot, expected duration, and status.",
        "Primary and foreign keys were reviewed together with default values. Entry_Time is required, while Exit_Time remains null until checkout. Status starts as Checked-In and changes to Checked-Out through a controlled update. This shape allows the dashboard to identify active visits by Exit_Time and Status without maintaining a separate duplicate state."
    ],
    "03_visit_schema.png",
    "Figure 18.1: VISIT_RECORD structure and its MySQL constraints."
)

new_page(
    "19. Foreign-Key and Index Testing",
    [
        "The constraints view was used to confirm primary keys, foreign keys, and uniqueness rules after import. These database rules protect the visit workflow even when data is added outside the Flask interface. A visit cannot normally refer to an absent visitor, resident, guard, or vehicle record.",
        "I checked the Username column of SECURITY_GUARD as the configured unique login key. I also checked the primary key sequence used by each insert. Workbench indexes showed which columns MySQL maintains for direct row lookup. These metadata checks were followed by normal insert and join tests, not by assumptions based on the SQL source alone."
    ],
    "06_constraints.png",
    "Figure 19.1: MySQL Workbench constraints and index verification."
)

new_page(
    "20. Join Query Result",
    [
        "The join test connected VISIT_RECORD with VISITOR, RESIDENT, FLAT, BLOCK, SECURITY_GUARD, and VEHICLE. It returned one readable visit row for each record instead of forcing the operator to look through separate tables. This query supplied the shape used by the dashboard report.",
        "I checked the visitor name, destination flat, block, entry time, exit time, gate number, and pass token against source rows. The result demonstrated that normalized foreign keys produced the expected application-readable output. LEFT or optional handling also mattered because some visitor records did not have a vehicle."
    ],
    "05_join_result.png",
    "Figure 20.1: Join result displayed from MySQL Workbench."
)

new_page(
    "21. Stored Procedure Checkout Test",
    [
        "The CheckOutVisitor stored procedure was created inside avms_db to perform a defined checkout operation. It accepts a visit identifier, sets Exit_Time to NOW(), changes Status to Checked-Out, and limits the update to visits whose exit time is still null.",
        "I executed the procedure in Workbench using a valid Visit_ID. Then I selected the same row and compared Exit_Time and Status with the expected result. This confirmed the stored operation before I used Flask routes that called or duplicated equivalent checkout logic."
    ],
    "07_procedure.png",
    "Figure 21.1: Stored-procedure verification in MySQL Workbench."
)

new_page(
    "22. Transaction and Data Integrity Testing",
    [
        "Check-in was tested as one database transaction rather than as unrelated insert statements. The application first finds an existing phone number in VISITOR or creates a visitor. It may then create a vehicle row and finally creates a VISIT_RECORD row that joins the visitor, resident, guard, and vehicle.",
        "A transaction commit occurs only after the complete visit record is inserted. If an insert raises an Error, the application rolls back earlier statements and displays an error. Workbench tests repeated this path with complete and incomplete records to prove that both commit and rollback could leave the database in an understandable state."
    ]
)

new_page(
    "23. Test Summary and Final Validation",
    [
        "The test sequence covered database import, table creation, foreign-key constraints, resident lookup, visitor deduplication, optional vehicle creation, visit insertion, dashboard listing, pass generation, join queries, and checkout updates. Successful results in Workbench were compared with application output so that the project did not rely only on one interface.",
        "MySQL Workbench supplied the database evidence. Flask supplied the route behavior and flash messages. The browser showed the operator workflow without changing the database structure. I finished by reopening the active visit query after checkout and confirming that the row remained recorded but was excluded from the active dashboard."
    ]
)

new_page(
    "24. Conclusion and References",
    [
        "Conclusion: The Apartment Visitor Management System provided a practical implementation of normalized database design, SQL constraints, stored procedures, transactions, and application integration. Building the database first gave every Flask operation a predictable source of truth. Workbench evidence verified schema creation and record relationships; application testing verified that operators could perform check-in and checkout procedures.",
        "This project improved my understanding of primary and foreign keys, commit and rollback behavior, joins, date calculations, and password/session handling. Future work should replace plain-text password storage with secure hashing, increase server-side validation, and add role-based authorization.",
        "References: MySQL 8.0 Reference Manual; MySQL Connector/Python Developer Guide; Flask Documentation; Python uuid Documentation; Project SQL script avms_db.sql; Project source file app.py; MySQL Workbench application evidence generated during local testing."
    ]
)

pdf.set_metadata({
    "title": "TruGate: Apartment Visitor Management System - Practical Report",
    "author": "abay krishna",
    "subject": "Advanced Database Management System Practical",
    "keywords": "ADBMS, MySQL, Flask, Visitor Management System"
})

pdf.save(str(OUTPUT), garbage=4, deflate=True)
pdf.close()
print(str(OUTPUT))
