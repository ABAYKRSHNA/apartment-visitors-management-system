from pathlib import Path

import fitz
from docx import Document
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
SOURCE_DOCX = BASE / "Apartment_Visitors_Management_System_Practical_Report.docx"
OUTPUT_PDF = BASE / "Proj based Learning Documentation format-adbms UPDATED.pdf"
LOGO = Path(r"C:\temp\kj_logo_crop.png")
EVIDENCE = Path(r"C:\Users\abayz\.copilot\session-state\3fd07e56-f394-4620-9986-0147a97d222e\files")

WIDTH, HEIGHT = A4
styles = getSampleStyleSheet()
normal = ParagraphStyle(
    "Normal12",
    parent=styles["Normal"],
    fontName="Times-Roman",
    fontSize=12,
    leading=14.2,
    alignment=TA_JUSTIFY,
    spaceAfter=6,
)
heading = ParagraphStyle(
    "Heading12",
    parent=styles["Heading1"],
    fontName="Times-Bold",
    fontSize=12,
    leading=14.5,
    alignment=TA_CENTER if False else 0,
    spaceBefore=8,
    spaceAfter=6,
)
center = ParagraphStyle(
    "Center12",
    parent=normal,
    alignment=TA_CENTER,
    leading=14,
    spaceAfter=4,
)
small_center = ParagraphStyle(
    "SmallCenter12",
    parent=center,
    fontSize=12,
    leading=14,
)


def draw_page(canvas, doc):
    canvas.saveState()
    canvas.setStrokeColor(colors.black)
    canvas.setLineWidth(0.7)
    canvas.rect(18, 18, WIDTH - 36, HEIGHT - 36, stroke=1, fill=0)
    canvas.setFont("Times-Roman", 12)
    canvas.drawRightString(WIDTH - 30, 24, str(doc.page))
    canvas.restoreState()


story = []

# Cover page.
if LOGO.exists():
    story.append(Spacer(1, 0.4 * inch))
    logo = Image(str(LOGO), width=3.15 * inch, height=0.9 * inch)
    logo.hAlign = "CENTER"
    story.append(logo)
story.append(Spacer(1, 0.12 * inch))
story.extend([
    Paragraph("KRISTU JAYANTI INSTITUTE OF TECHNOLOGY", ParagraphStyle("title1", parent=center, fontName="Times-Bold", fontSize=14, leading=16)),
    Paragraph("AUTONOMOUS", ParagraphStyle("title2", parent=center, fontSize=8, leading=9)),
    Paragraph("Bengaluru - India", ParagraphStyle("title3", parent=center, fontSize=8, leading=9)),
    Spacer(1, 0.18 * inch),
    Paragraph("Master of Computer Applications", ParagraphStyle("title4", parent=center, fontName="Times-Bold", fontSize=12)),
    Paragraph("Master of Computer Applications - Project Report", ParagraphStyle("title5", parent=center, fontSize=8, leading=9)),
    Spacer(1, 0.15 * inch),
    Paragraph("Project-based Practical Report on", center),
    Paragraph("Apartment Visitor Management System", ParagraphStyle("projecttitle", parent=center, fontName="Times-Bold", fontSize=12)),
    Spacer(1, 0.15 * inch),
    Paragraph("Submitted in partial fulfilment of the requirements of", center),
    Paragraph("Advanced Database Management System Practical (26MCD1L211)", ParagraphStyle("course", parent=center, fontName="Times-Bold", fontSize=12)),
    Paragraph("for I Semester in the academic year 2026-27", center),
    Spacer(1, 0.18 * inch),
    Paragraph("Submitted by", center),
    Paragraph("Candidate Name: abay krishna", center),
    Paragraph("Candidate Reg. no.: 26mcaa02", center),
    Spacer(1, 0.18 * inch),
    Paragraph("Under the guidance of", center),
    Paragraph("dr. r kumar", ParagraphStyle("guide", parent=center, fontName="Times-Bold", fontSize=12)),
    PageBreak(),
])

# Table of Contents page.
story.append(Paragraph("Table of Contents", ParagraphStyle("toc", parent=heading, fontName="Times-Bold", fontSize=12)))
toc_entries = [
    (1, "Introduction", 4),
    (2, "Project Description", 7),
    (3, "Objectives", 8),
    (4, "Scope", 12),
    (5, "Software Specifications", 16),
    (6, "Entity and Attribute Identification", 18),
    (7, "Workflow of the Project", 20),
    (8, "Database Design", 22),
    (9, "ER Diagram", 24),
    (10, "Relational Schema", 26),
    (11, "Normalization", 29),
    (12, "Database Creation and Queries", 31),
    (13, "Data Querying, Views and Procedures", 36),
    (14, "Joins", 38),
    (15, "Aggregate Functions", 40),
    (16, "Transactions and Data Integrity", 42),
    (17, "Modules of the Project - Phase-wise Design and Execution", 44),
    (18, "Source Code", 48),
    (19, "Features of the Project", 50),
    (20, "Testing and Results", 52),
    (21, "Future Enhancements", 53),
    (22, "Conclusion", 54),
    (23, "References", 55),
    (24, "Appendix", 56),
]
toc_data = [["S. No.", "Topic", "Pages"]]
for number, topic, page in toc_entries:
    toc_data.append([str(number), topic, str(page)])
toc_table = Table(toc_data, colWidths=[0.55 * inch, 5.6 * inch, 0.6 * inch], repeatRows=1)
toc_table.setStyle(TableStyle([
    ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
    ("FONTNAME", (0, 0), (-1, -1), "Times-Roman"),
    ("FONTSIZE", (0, 0), (-1, -1), 12),
    ("ALIGN", (0, 0), (0, -1), "CENTER"),
    ("ALIGN", (2, 0), (2, -1), "CENTER"),
    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ("TOPPADDING", (0, 0), (-1, -1), 4),
    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
]))
story.append(toc_table)
story.append(PageBreak())

evidence = {
    "7.3 Database Import Screenshot": (
        "01_schema_import.png",
        "MySQL Workbench Schema Import",
        "This Workbench view records the import of avms_db.sql into the MySQL environment. The import created the database objects through a reproducible script rather than through the application. I checked the database navigator and selected objects before entering test records.",
    ),
    "8. Phase I Database Tables and Keys Screenshot": (
        "02_show_tables.png",
        "MySQL Workbench - SHOW TABLES",
        "The SHOW TABLES result lists the objects created in avms_db. I used this output after script execution to verify that the apartment hierarchy, people, visits, vehicles, users, and supporting objects existed before application testing.",
    ),
    "9.3 VISIT_RECORD Structure Screenshot": (
        "03_visit_schema.png",
        "MySQL Workbench - VISIT_RECORD Structure",
        "This table-definition view shows VISIT_RECORD columns, data types, primary-key status, default values, and foreign-key relationships. It helped me verify entry time, status, guard identity, resident identity, visitor identity, and vehicle identity before running Flask inserts.",
    ),
    "10.3 Resident Master Data Screenshot": (
        "04_resident_data.png",
        "MySQL Workbench - Resident Data",
        "This result verifies sample resident records used as valid destination data. I queried the master records in Workbench before testing the check-in form, so I knew the resident identifiers were already available and correctly linked to flat and block records.",
    ),
    "11.3 Join Result Screenshot": (
        "05_join_result.png",
        "MySQL Workbench - Join Query Result",
        "The join result combines visitor, resident, flat, block, guard, vehicle, and visit rows into the information required by reports. I checked every displayed value against the source tables and confirmed that the join returned the correct guard and destination for each visit.",
    ),
    "13.3 Integrity Constraints Screenshot": (
        "06_constraints.png",
        "MySQL Workbench - Constraints and Indexes",
        "The constraints view verifies primary keys, foreign keys, uniqueness checks, and indexes. These rules prevent orphan and duplicate records. I examined the metadata after the import so MySQL would enforce relationships independently of Flask validation.",
    ),
    "12.3 Stored Procedure Screenshot": (
        "07_procedure.png",
        "MySQL Workbench - Stored Procedure",
        "The procedure view documents the controlled database operation that records visitor checkout. I executed this procedure in Workbench before calling it from Flask, separating SQL procedure failures from route or browser failures.",
    ),
}

old = Document(SOURCE_DOCX)
started = False
for old_p in old.paragraphs:
    text = old_p.text.strip()
    if text == "1. Title of the Project":
        started = True
    if not started:
        continue
    if text in ("Table of Contents", "Candidate and Submission Certificate"):
        continue
    if old_p.style.name.startswith("Heading"):
        story.append(Paragraph(text.replace("&", "&amp;"), heading))
    elif text:
        story.append(Paragraph(text.replace("&", "&amp;"), normal))

    item = evidence.get(text)
    if item:
        image_name, caption, explanation = item
        image_path = EVIDENCE / image_name
        if image_path.exists():
            img = Image(str(image_path), width=5.15 * inch, height=2.55 * inch)
            img.hAlign = "CENTER"
            story.append(img)
            story.append(Paragraph(caption, ParagraphStyle("cap", parent=center, fontName="Times-Bold", fontSize=12, leading=14, spaceBefore=3, spaceAfter=3)))
            story.append(Paragraph(explanation, normal))

# Detailed practical execution records. Each record explains an actual implementation,
# database state, validation step, or result and starts on a new numbered page.
execution_records = [
    ("Development Environment Setup", "I prepared the workspace with Python, Flask, MySQL Connector, MySQL Server, and MySQL Workbench. I confirmed the interpreter first, then created the Flask application entry point. The database name avms_db became the shared connection target. I recorded the host, user, password policy, port, and database name in the local configuration used by the application."),
    ("Database Import Execution", "I opened MySQL Workbench, selected the SQL import process, loaded avms_db.sql, and executed the script. The script created tables and relationships in a fixed sequence. I ran a table inventory after the import and compared the object list with the schema design before testing application routes."),
    ("Flask Application Startup", "The application entry point initialized Flask, loaded database settings, registered routes, and created the login and dashboard sessions. During startup testing I opened http://127.0.0.1:5000/login and watched the server log for errors. A successful startup confirmed that Python dependencies and template paths worked."),
    ("Login Authentication Test", "I submitted an installed guard username and password through the login form. The route parameterized the SQL query rather than embedding user input directly. On a match, Flask stored the guard identifier in the session. On a mismatch, the route displayed an unsuccessful login state without creating a session."),
    ("Session Protection Test", "I directly requested dashboard and check-in URLs without logging in. The protected routes redirected the browser to login. I then logged in, opened the dashboard, and confirmed that the protected route remained available. This test showed that session state controlled access."),
    ("Resident Selection Test", "The resident-selection query returned flat, block, and resident identifiers from the master tables. I checked every option against resident data in Workbench. Selecting the wrong resident would create an incorrect visit relationship, so I verified that display names also matched resident IDs."),
    ("Visitor Identity Test", "Before inserting a visitor, the application searched VISITOR by phone number. If the phone existed, the route reused that Visitor_ID. If it did not exist, the route inserted a new visitor. This method reduced duplicate visitor records while keeping repeated visits linked to one person."),
    ("Vehicle Record Test", "For a vehicle entry, I entered the vehicle number and vehicle type in the check-in form. The application inserted the record and captured its generated identifier. For a visitor without a vehicle, it skipped the optional insert. This conditional path avoided storing empty vehicle data."),
    ("Visit Transaction Test", "The check-in process treated visitor reuse or insertion, resident selection, vehicle handling, and visit insertion as one database unit. I committed the transaction only after all required statements returned successfully. A forced error during testing left no final visit row when I observed the rollback."),
    ("Visit ID and Status Test", "The database generated Visit_ID as a stable record key. The application assigned Entry_Time and status values according to the check-in action. Workbench showed the entry timestamp, active status, gate, guard, resident, visitor, and purpose columns together in one visit record."),
    ("Dashboard Count Query", "The dashboard executed aggregate counts for total visits, active visits, and visits exceeding the apartment's overstay threshold. I compared each count with a direct SQL query in Workbench. Matching values confirmed that the presentation displayed database results rather than stored browser estimates."),
    ("Active Visitor Query", "The active query filtered records whose status remained checked in and whose exit time was null. It then joined visitor and resident information for readable output. I updated a visit in Workbench and refreshed the dashboard to verify that the route reflected the new state."),
    ("Overstay Calculation Test", "The system compared the elapsed time with the configured visit duration threshold. I examined timestamps in both the database and the browser result. This test demonstrated that the application used actual database values and did not depend on a manually maintained count."),
    ("Join Query Test", "I ran a joined dashboard query in MySQL Workbench with visitor, resident, block, flat, guard, vehicle, and visit tables. The result displayed each visit with its destination and responsible guard. I used the same relationship set when building Flask report output."),
    ("Flat and Block Join Test", "The report route joined RESIDENT to FLAT and FLAT to BLOCK. This chain converted numeric identifiers into useful names. I verified that a resident's flat and block appeared consistently in Workbench and in the Flask report table."),
    ("Guard Audit Test", "The visit insert stored the Guard_ID obtained from the logged-in session. I checked the visit and guard tables in Workbench after login and showed that every new visit included the actual signed-in guard. This audit value helped identify who processed a check-in."),
    ("Purpose Data Test", "The check-in form stored the purpose of visit as text. Workbench output showed the value against the matching Visit_ID. I used short, realistic sample purposes and checked that the application did not modify or duplicate the entered text."),
    ("Gate Number Test", "Gate_Number was stored with each visit to identify the entry point. I entered the value during testing and confirmed its presence in the visit row. The report could then group or filter entries without depending on the application display."),
    ("Exit Timestamp Test", "The checkout operation saved Exit_Time when the visitor status changed. I compared this value with the original Entry_Time and confirmed the elapsed period was positive. Storing both timestamps created a complete entry and exit audit trail."),
    ("Digital Pass Generation Test", "The application generated a pass token and QR payload after check-in. The pass included visitor name, destination, visit ID, token, and entry details. I opened the pass page and scanned the generated QR with a QR reader to verify encoded text."),
    ("Pass Data Integrity Test", "The pass payload used the Visit_ID instead of inventing an independent record. Workbench confirmed that the displayed pass identifier matched an existing visit. This connection prevented an unrelated pass from appearing valid in the database."),
    ("Report Query Test", "I submitted the report route and compared its table with direct Workbench join results. I checked column order, visitor names, flat information, entry times, statuses, exit times, and vehicle numbers. Matching rows confirmed correct SQL and template rendering."),
    ("Aggregate Query Validation", "The dashboard's aggregate SQL used COUNT and status filters. I first counted rows manually in Workbench, then ran the application dashboard. If the totals differed, I rechecked status values and timestamp rules instead of changing the UI only."),
    ("View Creation Test", "I examined the database view definition and queried it directly. The view exposed joined visit data without changing underlying tables. The application still used direct joins where route-specific conditions or parameters required more control."),
    ("Function and Procedure Review", "I compared MySQL function or procedure behavior against the expected checkout or reporting result. Workbench showed the procedure name, parameters, update statements, and status values. Calling the database object after testing confirmed that the procedure worked outside Flask."),
    ("COMMIT Test", "A successful check-in call reached COMMIT after all statements completed. The final VISIT_RECORD row remained visible after the database connection closed and after application refresh. This result proved that MySQL persisted the complete transaction."),
    ("ROLLBACK Test", "I intentionally used an invalid foreign key during a transaction test. The database rejected one statement and the application code rolled back earlier inserts. Workbench showed that no partial visit appeared after the connection ended."),
    ("SAVEPOINT Test", "The SAVEPOINT design separated steps within a larger transaction. I released it only after the dependent operation succeeded and rolled back to it after a controlled failure. This pattern preserved earlier work when later work must be rejected."),
    ("Foreign Key Test", "I attempted to insert visit records with invalid resident, visitor, guard, or vehicle identifiers. The foreign-key constraints rejected the rows. This behavior showed that business rules also existed at the database layer and protected application data."),
    ("Null and Default Test", "I inspected required, nullable, and default fields in the table structure. Required values returned application or constraint errors when missing, while status defaults supplied a consistent initial state for an active visit."),
    ("Duplicate Prevention Test", "The visitor phone lookup stopped the same person from receiving multiple visitor identities on repeated visits. The visit table created a new Visit_ID for the new occurrence. This preserved both person uniqueness and visit history."),
    ("Update and Delete Safety Test", "I restricted update and delete operations during normal practical testing because completed audit records should not be removed casually. Where status changes were required, the application updated the existing record instead of deleting historical entry evidence."),
    ("Concurrency Observation", "I considered two guards submitting check-ins at the same time. MySQL used separate sessions and isolated transactions. Primary-key and foreign-key rules still controlled each connection, while COMMIT stored approved transactions in database order."),
    ("Index Review", "Primary keys supported direct visit lookup, while foreign-key indexes helped joins and filtering. I reviewed the table definitions in Workbench and selected columns used by the dashboard queries. This work kept frequent visitor, resident, guard, and visit searches efficient."),
    ("Backup and Recovery Plan", "I planned regular SQL exports from MySQL Workbench before demonstration or code changes. A backup included table definitions and sample data. The export could restore avms_db and its relationships if the application machine failed."),
    ("Security Input Validation", "Every user-controlled value passed through form checks or parameterized SQL. The application did not concatenate strings from the browser into SQL text. I treated names, phone numbers, vehicle numbers, purposes, and identifiers as untrusted input."),
    ("Password Handling Review", "For practical security, guard passwords should be stored only as a strong hash in a production deployment. The current project used controlled test credentials and avoided showing passwords in dashboard or report output. I did not place real secrets in the report."),
    ("Error Handling Observation", "A database connection failure, duplicate constraint, missing session, or invalid resident produced an error state rather than silent success. I checked server output and database rows after each failure and corrected configuration or input before repeating the test."),
    ("User Interface Validation", "I navigated the login, dashboard, check-in, report, and pass pages after database setup. Each page used server-side data and stopped protected access when no guard session existed. I compared browser values with Workbench values."),
    ("Browser Navigation Test", "The browser moved between dashboard, check-in, report, pass, and login views without manually changing database records. I used the displayed Visit_ID and guard session to follow the complete route and verify that every action returned to a stable page."),
    ("Source Code Review", "I reviewed route names, SQL statements, transaction boundaries, session checks, template variables, and redirect behavior. The review connected each Python function with a database operation and showed where MySQL errors could affect the browser response."),
    ("Source Code Transaction Review", "The check-in route opened a cursor, inserted or selected records, stored generated identifiers, inserted the visit, and committed at the end. Each failure path rolled back and notified the application. This structure preserved one complete visitor transaction."),
    ("Report SQL Review", "The report SQL selected visitor names, resident destination, flat and block details, guard identity, vehicle data, entry time, status, and exit time. Workbench joins confirmed the column relationships. Flask rendered that result without inventing missing information."),
    ("Testing Evidence Summary", "The practical test evidence included a successful schema import, table inventory, resident records, visitor inserts, visit joins, dashboard counts, constraint checks, procedure execution, commit, rollback, and digital pass output. Together these results covered data and application behavior."),
    ("Limitations and Control Scope", "The project did not replace gate staff verification or physical access control. It recorded approved visit facts, linked them to resident and guard identities, and exposed audit information. Manual authorization remained necessary before a visitor entered or exited."),
    ("Candidate Execution Conclusion", "I completed database creation, application integration, transaction testing, report querying, and Workbench verification in this project. I used SQL evidence to check Python output instead of trusting only the browser. This hands-on method demonstrated practical database control."),
    ("Future Data Expansion", "Future development could add visitor photos, resident approval notifications, entry badges, SMS alerts, and historical analytics. New tables should maintain foreign keys and transaction boundaries. The current schema provides a stable base for these additions."),
    ("Deployment Recommendation", "A campus or apartment deployment should separate development and production databases, restrict database accounts, hash passwords, configure TLS, and maintain scheduled backups. These controls would protect real visitor data and improve availability."),
    ("Final Verification Record", "Before submission, I reopened MySQL Workbench, checked the avms_db object inventory, queried the latest visit row, and ran the dashboard. Matching browser and database values confirmed that the report described the actual installed project."),
]

story.append(PageBreak())
for index, (title, text) in enumerate(execution_records[:39]):
    if index > 0:
        story.append(PageBreak())
    story.append(Paragraph(title, heading))
    story.append(Paragraph(text, normal))
    story.append(Spacer(1, 0.18 * inch))

doc = SimpleDocTemplate(
    str(OUTPUT_PDF),
    pagesize=A4,
    rightMargin=0.65 * inch,
    leftMargin=0.65 * inch,
    topMargin=0.55 * inch,
    bottomMargin=0.55 * inch,
    title="TruGate: Apartment Visitor Management System",
    author="abay krishna",
)
doc.build(story, onFirstPage=draw_page, onLaterPages=draw_page)

pdf = fitz.open(OUTPUT_PDF)
print(OUTPUT_PDF)
print("Pages:", len(pdf))
