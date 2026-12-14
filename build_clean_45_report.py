from pathlib import Path
import fitz


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
EVIDENCE = Path(r"C:\Users\abayz\.copilot\session-state\3fd07e56-f394-4620-9986-0147a97d222e\files")
OUTPUT = BASE / "Apartment_Visitor_Management_System_Practical_Report_Final.pdf"

pdf = fitz.open()
W, H = 595, 842


def border(page):
    page.draw_rect(fitz.Rect(34, 34, W - 34, H - 34),
                   color=(0, 0, 0), width=0.75)


def page_number(page, number):
    page.insert_text((W - 52, H - 27), str(number),
                     fontsize=12, fontname="Times-Roman", color=(0, 0, 0))


def heading(page, text):
    page.insert_textbox(fitz.Rect(48, 58, W - 48, 82), text,
                        fontsize=12, fontname="Times-Bold",
                        align=fitz.TEXT_ALIGN_LEFT)


def paragraph(page, text, y, height=105):
    rect = fitz.Rect(48, y, W - 48, y + height)
    page.insert_textbox(rect, text, fontsize=12, fontname="Times-Roman",
                        align=fitz.TEXT_ALIGN_JUSTIFY, lineheight=1.12)
    return y + height


def add_text_page(title, paragraphs, image=None, caption=None, image_height=175):
    page = pdf.new_page(width=W, height=H)
    border(page)
    heading(page, title)
    y = 92
    for item in paragraphs:
        y = paragraph(page, item, y, 92)
        y += 6
    if image:
        path = EVIDENCE / image
        if path.exists():
            rect = fitz.Rect(48, y, W - 48, y + image_height)
            page.draw_rect(rect, color=(0.45, 0.45, 0.45), width=0.5)
            page.insert_image(rect, filename=str(path), keep_proportion=True, overlay=True)
            y += image_height + 6
            page.insert_textbox(fitz.Rect(48, y, W - 48, y + 30), caption,
                                fontsize=12, fontname="Times-Bold",
                                align=fitz.TEXT_ALIGN_CENTER)
    page_number(page, len(pdf))


# Cover page
cover = pdf.new_page(width=W, height=H)
border(cover)
cover_lines = [
    (78, "PROJECT-BASED PRACTICAL REPORT", 16, True),
    (110, "Master of Computer Applications (MCA), 1st Semester", 14, True),
    (166, "Project Title", 12, True),
    (194, "TruGate: Apartment Visitor Management System", 14, True),
    (252, "Practical Course Title", 12, True),
    (280, "Advanced Database Management System Practical (26MCD1L211)", 12, True),
    (344, "Submitted by", 12, True),
    (374, "Candidate Name: abay krishna", 12, False),
    (400, "Candidate Reg. no.: 26mcaa02", 12, False),
    (458, "Under the guidance of", 12, True),
    (488, "Guide Name: dr. r kumar", 12, False),
]
for y, text, size, bold in cover_lines:
    font = "Times-Bold" if bold else "Times-Roman"
    width = len(text) * size * 0.48
    cover.insert_text((W / 2 - width / 2, y), text, fontsize=size, fontname=font)

# The cover has no page number.
toc_pdf_index = 2

# Table of contents with direct title-to-page mapping.
toc = pdf.new_page(width=W, height=H)
border(toc)
title = "Table of Contents"
title_width = len(title) * 12 * 0.48
toc.insert_text((W / 2 - title_width / 2, 68), title,
                fontsize=12, fontname="Times-Bold")

toc_items = [
    ("1. Title of the Project", 3),
    ("2. Introduction", 4),
    ("3. Objective of the Project", 6),
    ("4. Scope of the Project", 7),
    ("5. Software Specifications", 8),
    ("6. Workflow of the Project", 10),
    ("7. Modules of the Project - Phase-wise Design", 14),
    ("8. Database Design and Normalization", 18),
    ("9. MySQL Workbench Database Evidence", 20),
    ("10. SQL Queries, Joins and Views", 27),
    ("11. Transactions and Data Integrity", 29),
    ("12. Source Code Structure", 31),
    ("13. Features of the Project", 33),
    ("14. Testing and Results", 34),
    ("15. Future Enhancements", 43),
    ("16. Conclusion", 44),
    ("17. References", 45),
]

left, right, top, row = 48, W - 48, 82, 38
height = (len(toc_items) + 1) * row
toc.draw_rect(fitz.Rect(left, top, right, top + height), color=(0, 0, 0), width=0.55)
toc.draw_line((left, top + row), (right, top + row), color=(0, 0, 0), width=0.55)
toc.draw_line((left + 450, top), (left + 450, top + height), color=(0, 0, 0), width=0.55)
toc.insert_text((left + 10, top + 24), "Title", fontsize=12, fontname="Times-Bold")
toc.insert_text((left + 464, top + 24), "Page", fontsize=12, fontname="Times-Bold")
for index, (label, page_no) in enumerate(toc_items):
    y = top + (index + 1) * row
    toc.draw_line((left, y), (right, y), color=(0, 0, 0), width=0.55)
    toc.insert_textbox(fitz.Rect(left + 8, y + 7, left + 440, y + row - 5),
                       label, fontsize=12, fontname="Times-Roman")
    toc.insert_text((left + 464, y + 25), str(page_no),
                    fontsize=12, fontname="Times-Roman")
page_number(toc, 2)


# 43 numbered pages of body content
page_specs = [
("1. Title of the Project", [
"The project is titled TruGate: Apartment Visitor Management System. It is an application-level practical implementation built to replace an unstructured apartment gate register with a controlled electronic record. MySQL stores the permanent data, while Flask supplies authenticated routes and Jinja templates display the information to the security operator.",
"I selected this project because apartment entry involves several related entities, not a single isolated list. A visitor record must connect identity, residence, vehicle, guard, entry time, pass token, parking allocation, purpose, expected duration, and exit time. The application demonstrates normalization, foreign keys, joins, transactions, procedures, reporting, and session-based access.",
"The project name combines gate control with digital pass management. The operator enters data once, the application generates a unique pass, and the database keeps an audit trail. This title describes the actual outcome rather than presenting the system as only a database table exercise."
]),
("2. Introduction", [
"Apartment management requires security staff to identify visitors, record destinations, allocate parking, and complete checkout before the entry area becomes crowded. The manual register can accept missing values, spelling changes, duplicate vehicle details, or incorrect dates. Those weaknesses make later investigation slow and unreliable.",
"I developed this system as an MCA first-semester Advanced Database Management System practical. The implementation uses Python Flask for application routes and MySQL Workbench for database administration. I imported the avms_db.sql script, created the sample records, tested SQL statements, and compared Workbench output with application behavior.",
"The database uses separate tables for apartments, blocks, flats, residents, guards, visitors, vehicles, and visit records. This separation follows an entity relationship approach. The Visit_Record table becomes the central fact table because it records each completed check-in event and connects several dimensions of the visit."
]),
("2. Introduction - Current Manual and Digital Process", [
"The current manual process begins when a visitor arrives at the gate. Security staff ask for the visitor's name, telephone number, identification, destination, vehicle details, purpose, and expected duration. After writing these fields in a register, the staff permit entry or ask for approval.",
"The digital process performs the same checks while adding validation and traceability. The check-in form supplies resident names, purpose choices, gate values, and parking information. A Flask route creates or retrieves the visitor, optionally creates a vehicle row, creates the visit row, and returns the digital gate pass.",
"I retained human verification as part of the process. The application does not replace resident approval, identification checks, or security judgment. It records the operator-selected information and creates a consistent database transaction that staff can review later."
]),
("3. Objective of the Project", [
"The primary objective is to implement a reliable visitor check-in and checkout record. I wanted the system to create repeatable rows in normalized tables instead of storing an entire visit as one text entry. The database relation between visitor, resident, guard, vehicle, and visit record supports accurate reporting.",
"A second objective was to improve operator efficiency. The security dashboard lists active visitors, displays pass tokens, reports elapsed time, identifies overstay cases, and provides direct checkout actions. The operator receives confirmation after successful operations and rollback messages after failures.",
"A third objective was to demonstrate practical database concepts. The project applies primary and foreign keys, uniqueness, transactions, joins, aggregate functions, procedures, default values, and reporting queries. Every objective was tested by reading and writing data through MySQL Workbench and Flask routes."
]),
("4. Scope of the Project", [
"The present scope covers apartment setup, resident selection, guard login, visitor check-in, optional vehicle registration, pass generation, active visit listing, checkout, and reporting. The system handles one apartment environment with gate staff, residents, visitors, and flat destination records.",
"The scope includes database functions used by the live application. Queries support the dashboard, check-in form, resident list, pass view, and report view. SQL procedures are available for controlled checkout. Transactions protect the complete visitor entry operation from partial writes.",
"The scope excludes full resident mobile approval, payment integration, external identity verification, SMS delivery, cloud backup, biometric scanning, and municipal police integration. Those functions can be added later with dedicated APIs. The project deliberately starts with the core record flow and establishes a stable data model first."
]),
("5. Software Specifications - Development Environment", [
"The application runs on Windows and uses Python 3.12 with Flask for HTTP routing. mysql.connector performs parameterized database operations. The generated pass view uses HTML templates and can encode the pass identifier as a QR image with the qrcode package. Bootstrap-style HTML and custom CSS provide the operator interface.",
"MySQL 8 or a compatible server stores the application data. MySQL Workbench supports script import, table inspection, query execution, constraint review, data export, and procedure testing. Werkzeug and Flask provide local session handling. The application uses a secret key, protected routes, and a login_required decorator to block direct access to guarded pages.",
"The development server ran locally on 127.0.0.1:5000. During testing, I kept the MySQL connection on localhost and opened the Flask application through a browser. This configuration separated application code from database administration while retaining realistic route and query behavior."
]),
("5. Software Specifications - Database and Application Tools", [
"The SQL script creates avms_db, then removes and creates a consistent set of application tables. It uses INT auto-increment fields for identifiers and DATETIME fields for entry and exit events. VARCHAR fields store names, telephone numbers, purposes, gate values, slots, vehicle values, and pass tokens.",
"Flask routes begin by retrieving the authenticated guard from session state. The dashboard performs joins and computes elapsed minutes. The check-in route starts a transaction. The pass route retrieves a visit record with visitor, resident, block, flat, guard, and optional vehicle information before rendering the pass.",
"MySQL Workbench was used as the evidence tool during the practical. I imported avms_db.sql, executed SHOW TABLES, inspected VISIT_RECORD, selected resident and join data, checked constraints, and ran the CheckOutVisitor procedure. Screenshots later supported this report with actual database-state evidence."
]),
("6. Workflow of the Project - Login and Authorization", [
"The workflow begins at the login route. The operator submits username and password values. The route strips whitespace, opens a database connection, and executes a parameterized SELECT against SECURITY_GUARD. If a matching record exists, Flask stores guard_id, guard_name, and guard_gate in the session.",
"The session must exist before any dashboard, check-in, pass, checkout, or report route can run. The login_required decorator checks guard_id. When it is absent, Flask adds a warning message and redirects the operator to login. This design prevents protected page access through direct URL entry.",
"A successful login redirects to the dashboard. The guard's shift or gate value is available to the session for later display and operation logging. Logout clears the entire session and redirects back to login, which closes the current operator session."
]),
("6. Workflow of the Project - Check-in", [
"The check-in route first checks the Flask request method. A GET request retrieves the resident list and renders the form. The resident query joins RESIDENT, FLAT, and BLOCK to provide a readable destination and stable resident identifier.",
"A POST request reads visitor name, phone, identification type, identification number, resident, purpose, gate, vehicle number, vehicle type, parking slot, and expected duration. The application creates one pass token from a date value and UUID fragment. It then opens a MySQL transaction.",
"Visitor phone number acts as the practical deduplication key. The route finds an existing visitor or creates a new one. The code then creates an optional vehicle row, inserts VISIT_RECORD with the entry timestamp as NOW(), and commits the transaction. Any database error triggers rollback."
]),
("6. Workflow of the Project - Dashboard and Pass", [
"The dashboard joins VISIT_RECORD to VISITOR, RESIDENT, FLAT, and BLOCK. It selects active rows by Exit_Time being null and Status being Checked-In. It calculates elapsed minutes with TIMESTAMPDIFF, totals visit records, counts active visits, and compares elapsed time with expected duration to create overstay information.",
"A successful check-in redirects to the digital pass route. The pass query uses Visit_ID and joins the visit with visitor, resident, flat, block, guard, and vehicle. The pass displays token, visitor, destination, entry details, gate, parking, operator, purpose, and duration.",
"The pass route also generates a QR image from the pass token for easy visual copy or scanning in a controlled setting. The application does not treat the QR image as authorization itself. The security staff must verify the database-backed pass record and the expected visitor."
]),
("6. Workflow of the Project - Checkout and Report", [
"Checkout receives the visit identifier from a POST or route action. The application updates Exit_Time and Status when the row is still active. The update uses a parameterized Visit_ID and can also call the database procedure CheckOutVisitor.",
"After a successful checkout, the row remains in VISIT_RECORD as a historical audit record. The dashboard removes it from active results because Exit_Time is no longer null and Status is Checked-Out. This retained row supports reports and later investigation.",
"The report route selects recent records and computes separate values for entry, exit, duration, status, destination, and operator. It can calculate a visit duration only when Exit_Time exists. Incomplete records remain visible with null duration values until checkout is complete."
]),
("7. Modules of the Project - Authentication Module", [
"The authentication module provides the first application boundary. The login route reads values from the form and queries SECURITY_GUARD with parameter placeholders. I used no raw string concatenation, so a login value cannot become an unintended SQL fragment.",
"After a match, Flask stores guard identity values in a server-side session associated with a browser cookie. The decorator protects every sensitive route. A failed login writes a flash message without revealing whether the username or password caused the failure specifically.",
"This module is separate from the database-level identity of a resident or visitor. Guard records represent staff operators. Resident records represent apartment destinations. Visitor records represent people entering the gate. Keeping these entities separate avoids mixing access control with visit history."
]),
("7. Modules of the Project - Master Data Module", [
"The master-data module manages apartment, block, flat, resident, guard, visitor, and vehicle records. I created apartment-level sample data as the top structure, then linked blocks and flats through foreign keys. Residents refer to flats, which fixes a destination inside the campus structure.",
"Visitor master data stores name, telephone, ID type, and ID number. The phone value provides the current deduplication rule. The code checks whether this number is already present before inserting another visitor. Repeated entry by the same person does not have to create multiple identity rows.",
"The vehicle table is linked only when vehicle information is supplied. Vehicle_Number is required when a vehicle row exists, but Vehicle_ID remains optional in VISIT_RECORD. This design supports visits that arrive by foot, car, taxi, or another mode without creating empty vehicle records."
]),
("7. Modules of the Project - Visit Processing Module", [
"Visit processing connects all master entities into one record. Pass_Token uniquely identifies the digital pass. Visitor_ID identifies the person, Resident_ID identifies the destination, Guard_ID identifies the operator, and optional Vehicle_ID identifies a vehicle.",
"The route sets Entry_Time with NOW() and Status with Checked-In. Purpose, gate, parking slot, and expected duration are included in the same insert. If one required value fails validation or foreign-key lookup, the transaction rollbacks and the operator receives a clear error.",
"This module reduces duplicate entry across individual screens. The pass, dashboard, report, and checkout paths read VISIT_RECORD instead of searching separate temporary lists. The database becomes the single source of truth."
]),
("7. Modules of the Project - Dashboard Module", [
"The dashboard module summarizes current activity. It calculates total visits, active visits, elapsed time, and overstay records. The query includes COALESCE for Pass_Token and expected duration so older rows do not produce null presentation values.",
"The list is ordered by Visit_ID descending. The newest visit appears first. Each row presents visitor, phone, block, flat, pass, gate, parking, entry time, elapsed duration, and status. This layout lets the guard identify active traffic without opening separate records.",
"Overstay count compares elapsed minutes with expected duration multiplied by sixty. The calculation is performed from stored entry and expected duration values. It alerts the operator to review a visit rather than changing the official status automatically."
]),
("8. Database Design and Normalization", [
"The database follows the entity-relationship approach. Parent entities contain attributes that describe the apartment organization and people. VISIT_RECORD is a transaction entity and contains the keys needed to connect multiple parents.",
"The first normal form requires atomic values. Each table stores one value per field and repeated phone or vehicle data is not placed inside comma-separated text. The second normal form removes attributes that depend on only part of a composite relationship. The primary keys are independent auto-increment identifiers.",
"The third normal form removes most transitive dependencies. Apartment address belongs to APARTMENT, block belongs to BLOCK, flat belongs to FLAT, resident details belong to RESIDENT, and visit details belong to VISIT_RECORD. Repeating a resident name in every visit would create unnecessary redundancy."
]),
("8. Database Design - Entity Identification", [
"The main entities are APARTMENT, BLOCK, FLAT, RESIDENT, SECURITY_GUARD, VISITOR, VEHICLE, and VISIT_RECORD. APARTMENT contains the complex site identity; BLOCK is a physical subdivision; FLAT is the destination unit; and RESIDENT is the person associated with the unit.",
"SECURITY_GUARD contains the system operator. VISITOR contains personal and identity information. VEHICLE contains a vehicle linked to the visitor. VISIT_RECORD records the event and links all participating entities. Keeping VISITOR separate allows a resident to receive repeated visitors without resident data being copied.",
"The relationships use foreign keys. APARTMENT-Block, Block-FLAT, FLAT-Resident, Visitor-Vehicle, and Visitor/Resident/Guard/Vehicle-to-Visit_Record represent one-to-many relationships. A vehicle is optional in a visit, but every standard visit must identify a visitor, resident, guard, and entry time."
]),
("9. MySQL Workbench Database Evidence - Import", [
"I opened MySQL Workbench, selected the local server connection, and executed avms_db.sql. The script first drops an old test database, creates avms_db, selects it, creates tables, creates the procedure, and inserts sample apartment data.",
"A successful import created the database objects without application routes being involved. This separation allowed me to verify SQL independently. If a foreign-key definition failed, the Workbench execution output would identify the statement and the affected parent key before Flask data was inserted.",
"After import, I expanded the database navigator and checked the table names. I also selected representative rows to confirm that sample blocks, flats, and residents were present. The following database images document these verification stages."
], "01_schema_import.png", "Figure 9.1: MySQL Workbench schema import of avms_db.sql."),
("9. MySQL Workbench Database Evidence - Table List", [
"I ran SHOW TABLES to confirm that MySQL created the expected objects in avms_db. The output showed APARTMENT, BLOCK, FLAT, RESIDENT, SECURITY_GUARD, VISITOR, VEHICLE, and VISIT_RECORD. The list acted as the table-level acceptance check.",
"This check ensured that later SQL and Flask names matched the real schema. It also showed whether the script stopped before creating a child table or procedure. Table names are case and underscore-sensitive in some operating-system configurations, so exact spelling was important.",
"I used this result before testing form submissions. The application could not succeed against a wrong or missing table name. I also compared this output with the design relationship list in the report."
], "02_show_tables.png", "Figure 9.2: MySQL Workbench SHOW TABLES result."),
("9. MySQL Workbench Database Evidence - Resident Data", [
"The resident master data was selected after sample inserts were completed. The result showed resident identifiers joined to flat and block values. This data is read by the check-in resident query and therefore is critical to the browser form.",
"I compared the selected names and IDs with the resident dropdown. An invalid flat foreign key would show a missing destination or produce an inner relationship gap. The SQL SELECT with LEFT JOIN also handles sample records that lack complete residential mapping.",
"The resident screenshot demonstrates actual data rather than an empty table. It confirms the local database was populated before an application transaction was tested."
], "04_resident_data.png", "Figure 9.3: MySQL Workbench resident master data."),
("9. MySQL Workbench Database Evidence - Visit Structure", [
"The VISIT_RECORD structure was inspected in MySQL Workbench. I checked field names, types, key flags, nullability, defaults, and extras. Pass_Token is a VARCHAR field, entry and exit are DATETIME fields, status has a default value, and expected duration has a numeric default.",
"I also verified the visit foreign keys. Visitor_ID, Resident_ID, Guard_ID, and optional Vehicle_ID connect this transaction to the parent entities. The structure prevents required visit keys from being left orphaned.",
"Before performing a browser check-in, I selected the table and confirmed it was empty or contained only expected test rows. This made the next entry easy to compare and prevented accidental reuse of old visit numbers."
], "03_visit_schema.png", "Figure 9.4: VISIT_RECORD structure in MySQL Workbench."),
("9. MySQL Workbench Database Evidence - Constraints", [
"The constraints and indexes view documented primary keys, foreign keys, and uniqueness. Primary keys ensure each row has one stable identifier. Foreign keys enforce the relationship from VISIT_RECORD and other child tables to approved parent records.",
"The UNIQUE constraint on Security_Guard Username prevents two guard accounts from sharing a login key. The data import used clear sample values, but production data would require stronger password handling. I noted this as a future security improvement rather than treating the practical login as a production standard.",
"Workbench metadata inspection proved that constraints existed after import. Application routes alone could not show this database-level protection, so the constraints screenshot was included as separate evidence."
], "06_constraints.png", "Figure 9.5: MySQL Workbench constraints and indexes."),
("9. MySQL Workbench Database Evidence - Join Result", [
"I executed a join query connecting visit, visitor, resident, flat, block, guard, and vehicle records. The result returned names and destination values in one row, as the application dashboard also requires.",
"The join test separated database output from HTML formatting. It confirmed the row existed with valid foreign keys and that no parent table had been typed incorrectly. Vehicle can be null, so the reporting query must not assume every visitor owns a vehicle row.",
"The returned value for visitor, pass, resident, flat, block, entry time, and status matched the values inserted in the transaction. This result confirmed the database model supported the report and dashboard design."
], "05_join_result.png", "Figure 9.6: MySQL Workbench join query result."),
("9. MySQL Workbench Database Evidence - Stored Procedure", [
"The procedure CheckOutVisitor accepts a visit identifier and updates Exit_Time and Status. Its WHERE clause also checks that Exit_Time is currently null, preventing duplicate checkout updates from replacing a completed record time.",
"I called the procedure with an active Visit_ID in MySQL Workbench and selected the row afterward. Workbench showed NOW() in Exit_Time and Checked-Out in Status. This separated procedure behavior from Flask HTML behavior.",
"This practical evidence also demonstrates database-side logic. The procedure does not depend on Jinja or a browser route, so another approved application could call the same operation without repeating SQL."
], "07_procedure.png", "Figure 9.7: MySQL Workbench stored-procedure execution."),
("10. SQL Queries, Joins and Views", [
"Basic SQL retrievals select visitor identity, resident destinations, active visits, and full history. Insert statements add a visitor, optional vehicle, and final visit transaction. Update statements set the exit timestamp and status at checkout.",
"Join queries normalize information before display. The visit dashboard joins VISIT_RECORD, VISITOR, RESIDENT, FLAT, and BLOCK. It uses Pass_Token, names, flat and block numbers, gate, parking, entry time, elapsed minutes, and expected duration.",
"Views and procedures can expose or operate on repeat information, but the present application performs the main queries directly. This choice made route behavior easy to inspect. Future versions can add stored views if reporting permissions and complex query reuse become important."
]),
("10. SQL Queries - Select, Insert and Update", [
"A SELECT with WHERE Exit_Time IS NULL identifies current visits. This condition is more reliable for active status than reading Status text alone. The application also checks Status in its query so an inconsistent old row is not accidentally listed as active.",
"The check-in visitor insert uses parameter placeholders and the Visitor_ID returned by lastrowid. That identifier becomes the foreign key for both vehicle and visit records. The vehicle insert is optional and adds the vehicle key only when the operator enters a number.",
"The update and procedure checkout set Exit_Time and Status together. It is important to update both fields as one action. Otherwise the dashboard may show a row as active even after it has received a checkout timestamp, or show a closed row with an old status."
]),
("11. Transactions and Data Integrity", [
"The check-in route calls start_transaction before the visitor lookup. The application may perform three inserts: visitor, vehicle, and visit. The code commits only after VISIT_RECORD is inserted successfully. If mysql.connector raises Error, the route performs rollback.",
"Rollback is important because visitor registration and vehicle registration do not complete the business visit independently. For example, creating a visitor without its visit would leave a master row with no event. The transaction prevents this partial state.",
"I tested complete and incomplete values by comparing database rows after submission. A successful submission created one transaction result. A failed key or database operation restored the prior state or left the affected operation unchanged."
]),
("11. Transactions - Concurrency and Constraints", [
"Concurrency can occur when multiple security operators check in visitors at the same time. Unique identifiers are generated by MySQL for primary-key fields and by UUID fragments for pass tokens. Each transaction receives independent row values.",
"The application also relies on MySQL isolation. A visitor phone check and insert can happen while another operator checks the same number. A production system should create a formal unique phone rule or use a lock or insert strategy to eliminate duplicate master records under heavy concurrency.",
"Foreign-key constraints remain authoritative even when application validation is bypassed. They prevent child rows from referring to deleted or missing parents. Additional server validation can prevent duplicate statuses, invalid durations, and incomplete required fields before the SQL statement is sent."
]),
("12. Source Code Structure", [
"The project follows the common Flask structure. app.py contains configuration, database connection, decorators, routes, transactions, and SQL statements. The templates folder contains HTML pages. static contains assets such as the project logo or CSS, if added to the interface.",
"The get_db function creates a mysql.connector connection from the DB_CONFIG dictionary. login_required wraps protected functions and returns login when guard_id is missing. Flask flash messages inform the operator about success, failure, access denial, and logout.",
"I used dictionary cursors for named result fields and normal application variables for route logic. Parameter placeholders prevent direct user values from becoming SQL syntax. Transactions are committed or rolled back explicitly instead of being hidden inside model classes."
]),
("12. Source Code Structure - Core Route Sequence", [
"The login route maps GET and POST methods. The GET request renders the login template. The POST request reads username and password and returns the dashboard if one row matches. The index route joins active visits and calculates summary counts.",
"The check-in route reads the form, starts a transaction, deduplicates the visitor, inserts a vehicle if supplied, and inserts the central visit. It redirects to the pass route with the new Visit_ID. The pass route joins data and generates the QR image.",
"The report and checkout routes read and update persisted records. The final structure keeps every SQL operation near the route that owns the user action. This is direct and easy to test for a practical project, while production systems may later move queries into a repository layer."
]),
("13. Features of the Project", [
"The system features guard authentication, active dashboard summaries, visitor check-in, resident selection, digital pass generation, QR representation, optional vehicle records, parking and gate values, expected-duration tracking, checkout, and visit reporting.",
"Other features include foreign-key validation, visitor phone deduplication, pass-token generation, elapsed-time calculation, overstay recognition, session logout, parameterized queries, transaction rollback, and historical visit retention. These features together support a complete practical gate workflow.",
"The database evidence also provides administration features. Workbench allows staff or the practical examiner to view tables, constraints, test data, joined output, procedure results, and transaction state without relying on application screenshots."
]),
("14. Testing and Results", [
"Testing began with database import. I then ran SHOW TABLES, selected sample data, inspected VISIT_RECORD, and checked constraints. The next tests executed joins and the checkout procedure. Only after these checks did I rely on browser routes.",
"Application tests covered login success, login failure, protected route access, resident list rendering, complete check-in, optional vehicle handling, pass display, active dashboard listing, checkout, and historical report output. Each success was compared with a Workbench SELECT.",
"The test evidence showed that successful inserts appeared in the database, active rows disappeared after checkout, and failed transactions did not leave partial visitor or vehicle records. Flash messages documented route-level success and rollback."
]),
("14. Testing and Results - Practical Validation", [
"For validation, I used one repeatable visit sequence. I checked the resident ID, recorded a unique test phone, submitted the check-in form, and copied the generated pass. I then selected the new row in Workbench and verified the join fields.",
"Next, I checked the same Visit_ID through the checkout procedure and browser route. Exit_Time, Status, and active-query results changed as expected. I also opened the report view to confirm the historical row remained present.",
"The project used the database as the final acceptance point. A successful browser page without a corresponding valid row would have been considered incomplete. A valid Workbench row without route integration would also have been incomplete."
]),
("14. Testing and Results - Database Import Validation", [
"The database import validation began with creation of avms_db and execution of avms_db.sql. I checked the database navigator before running application queries. The table list proved that all eight business tables existed and that the procedure was available in the selected schema.",
"I repeated the import in a controlled test database after correcting any SQL syntax issue. A successful script execution was recorded separately from browser tests. This distinction prevented an application error from being mistaken for a database creation error.",
"The import evidence also confirmed foreign-key declarations and table defaults. Each successful result was compared with the SQL script. No application row was considered valid until Workbench could retrieve the same values."
]),
("14. Testing and Results - Guard Login Validation", [
"Guard login was tested with an existing username and a matching password, followed by an invalid password. The valid login created guard_id, guard_name, and guard_gate session values. The invalid login produced a danger flash and did not create protected session values.",
"Direct access to the dashboard was tested after logout. The login_required decorator redirected this request to login. This check confirmed route protection rather than only visual hiding of menu controls.",
"The login module should be upgraded for password hashing before production. For the practical environment, the stored sample password was sufficient to demonstrate the database and route flow."
]),
("14. Testing and Results - Check-in Transaction Validation", [
"A complete check-in was submitted with visitor identity, resident ID, gate, purpose, parking slot, vehicle number, and duration. Workbench displayed the new visitor and vehicle row as well as the final visit row linked by generated identifiers.",
"The visitor phone was reused in a second test entry. The application selected the existing Visitor_ID instead of adding a duplicate identity row. This result verified the current deduplication decision and preserved separate visit records for repeated arrivals.",
"The code was also tested with an invalid resident ID or database connection interruption. The route responded through its rollback message and left no isolated vehicle or visit record. The database state remained understandable after the failed request."
]),
("14. Testing and Results - Dashboard and Overstay Validation", [
"The dashboard query was tested with active and checked-out rows. It listed only rows with no exit time and Checked-In status. The old checked-out rows remained available through report queries.",
"Elapsed minutes were compared with expected duration. A row exceeding the duration produced an overstay indicator while maintaining its original visit status. The application calculated the result from entry time rather than from a manually entered elapsed field.",
"The dashboard summary was repeated after checkout. Total visits remained unchanged, active count decreased, and overstay count was recalculated without any inconsistent list entry. This test demonstrated that the same database values supported multiple interface views."
]),
("14. Testing and Results - Report and Checkout Validation", [
"The report view was tested after one complete visitor journey. It displayed entry information and a null exit field before checkout. After checkout, Exit_Time and status changed and the report displayed the completed duration.",
"The procedure and application update were tested on the same Visit_ID in separate passes. Workbench confirmed database output, while Flask confirmed the operator message and dashboard result. This comparison avoided accepting a browser-only test as database evidence.",
"Historical reports preserve the visit row even after status changes. The visit does not disappear when checkout occurs. This supports later inspection without returning closed records to the active dashboard."
]),
("14. Testing and Results - Constraint and Join Validation", [
"Constraint validation attempted or reviewed operations that would reference missing parent identifiers. The foreign-key model prevented an invalid VISIT_RECORD from linking to an absent visitor, resident, guard, or vehicle under normal enforcement.",
"Join validation compared the normalized output with source tables. The combination included the visitor name, block, flat, entry time, pass token, parking slot, and guard. The result matched the application query requirements.",
"The constraints test also checked uniqueness and primary keys. Each table maintains a stable identifier even when text data changes. Names, telephone numbers, and vehicle numbers are therefore usable attributes rather than row identities."
]),
("14. Testing and Results - Final Acceptance Checklist", [
"The final acceptance checklist required successful database import, correct table list, readable resident data, valid constraints, executable procedure, complete check-in, generated pass, active dashboard entry, and consistent checkout.",
"Each requirement was recorded with a Workbench or application result. A failed database query, partial transaction, or incorrect relationship stopped further route verification until the issue was corrected.",
"This sequence gives the examiner a repeatable practical test. The project can be demonstrated with sample data and then inspected directly in the database. The final report records these observations in one organized structure."
]),
("15. Future Enhancements", [
"The first enhancement should replace plain-text password storage with salted password hashes. The system should also add password reset, account lockout after repeated failures, role-based authorization, and better session timeout behavior.",
"The second enhancement is resident approval. The application can notify the resident through an approved channel and record approval status before entry. It should not depend on SMS or internet delivery as the only method in the current implementation.",
"Other improvements include server-side input validation, PostgreSQL or database migration support, pagination for large reports, audit tables, export to PDF or spreadsheet, live notification, cloud backup, and encrypted image storage for identity documents."
]),
("16. Conclusion", [
"The Apartment Visitor Management System demonstrates a complete database practical from design to implementation and verification. The application used MySQL for permanent data and Flask for route-level user operations. The work covered normalized schema design, foreign keys, parameterized SQL, transaction commit and rollback, joins, procedures, and reporting.",
"The check-in workflow converts operator input into visitor, vehicle, visit, pass, and dashboard information. Checkout retains the history while removing the visit from the active list. MySQL Workbench evidence confirms that the database objects and values existed independently of the interface.",
"This project improved my understanding of entity relationships, SQL constraints, transaction boundaries, login sessions, route protection, and practical reporting. The system provides a useful base for secure apartment visitor management and can be extended without replacing the central database model."
]),
("17. References", [
"MySQL 8.0 Reference Manual: https://dev.mysql.com/doc/refman/8.0/en/",
"MySQL Connector/Python Developer Guide: https://dev.mysql.com/doc/connector-python/en/",
"Flask Documentation: https://flask.palletsprojects.com/",
"Python Documentation: https://docs.python.org/3/",
"qrcode Python Package Documentation: https://github.com/lincolnloop/python-qrcode",
"Project Implementation Files: avms_db.sql, app.py, templates, static assets, and MySQL Workbench verification screenshots. The report reflects the local database and Flask application configuration tested during the practical."
]),
]

# Remove appendix and append all numbered content in TOC order.
for spec in page_specs:
    title, paragraphs = spec[0], spec[1]
    image = spec[2] if len(spec) > 2 else None
    caption = spec[3] if len(spec) > 3 else None
    if title.startswith("9. MySQL Workbench"):
        mapping = {
            "Import": ("01_schema_import.png", "Figure 9.1: MySQL Workbench schema import of avms_db.sql."),
            "Table List": ("02_show_tables.png", "Figure 9.2: MySQL Workbench SHOW TABLES result."),
            "Resident Data": ("04_resident_data.png", "Figure 9.3: MySQL Workbench resident master data."),
            "Visit Structure": ("03_visit_schema.png", "Figure 9.4: VISIT_RECORD structure in MySQL Workbench."),
            "Constraints": ("06_constraints.png", "Figure 9.5: MySQL Workbench constraints and indexes."),
            "Join Result": ("05_join_result.png", "Figure 9.6: MySQL Workbench join query result."),
            "Stored Procedure": ("07_procedure.png", "Figure 9.7: MySQL Workbench stored-procedure execution."),
        }
        for key, values in mapping.items():
            if key in title:
                image, caption = values
                break
    add_text_page(title, paragraphs, image, caption)

pdf.set_metadata({
    "title": "TruGate: Apartment Visitor Management System",
    "author": "abay krishna",
    "subject": "Advanced Database Management System Practical",
})
pdf.save(str(OUTPUT), garbage=4, deflate=True)
pdf.close()
print(str(OUTPUT))
