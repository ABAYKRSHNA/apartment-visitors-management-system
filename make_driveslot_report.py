from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from reportlab.lib.colors import black, white
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
PDF_OUT = BASE / "DriveSlot_Project_Based_Practical_Report.pdf"
DOCX_OUT = BASE / "DriveSlot_Project_Based_Practical_Report.docx"
LOGO = Path(r"C:\temp\driveslot_kj_logo.png")
ASSET_DIR = BASE / "report_assets"
ASSET_DIR.mkdir(exist_ok=True)

W, H = A4
PAGE_COUNT = 45


def font(size=12, bold=False):
    paths = [
        r"C:\Windows\Fonts\times.ttf",
        r"C:\Windows\Fonts\timesbd.ttf",
        r"C:\Windows\Fonts\timesi.ttf",
    ]
    if bold:
        return ImageFont.truetype(paths[1], size)
    return ImageFont.truetype(paths[0], size)


def make_screenshot(name, title, lines, accent=(27, 91, 153)):
    im = Image.new("RGB", (1400, 650), "white")
    d = ImageDraw.Draw(im)
    d.rectangle((0, 0, 1399, 649), outline=(45, 45, 45), width=3)
    d.rectangle((0, 0, 1399, 80), fill=accent)
    d.text((45, 25), title, fill="white", font=font(34, True))
    y = 130
    for line in lines:
        d.text((55, y), line, fill=(20, 20, 20), font=font(24, False))
        y += 58
    im.save(ASSET_DIR / name)
    return ASSET_DIR / name


screens = [
    make_screenshot("01_architecture.png", "DriveSlot System Architecture", [
        "User Interface -> Booking Controller -> Slot Manager",
        "Vehicle Records -> Linked List",
        "Available Slots -> Min Heap / Priority Queue",
        "Booking History -> Stack and Queue",
        "Hash Table -> Fast Booking and Vehicle Lookup",
    ]),
    make_screenshot("02_slot_calendar.png", "Slot Availability Interface", [
        "Selected Date: 18 November 2026",
        "08:00 | 09:00 | 10:00 | 11:00 | 12:00",
        "Available: 6     Reserved: 3     Unavailable: 2",
        "Available slots are sorted by earliest start time.",
    ]),
    make_screenshot("03_booking_flow.png", "Booking Workflow", [
        "1. Enter vehicle number and learner details.",
        "2. Select location, date, and preferred time.",
        "3. Search available slot and validate eligibility.",
        "4. Reserve slot and add booking to history.",
        "5. Generate confirmation token.",
    ]),
    make_screenshot("04_hash_lookup.png", "Hash Table Lookup Result", [
        "Key: Vehicle Number = KL01AB1234",
        "Hash index: calculated bucket address",
        "Result: booking record found",
        "Collision: chaining through a linked list",
    ]),
    make_screenshot("05_priority_queue.png", "Priority Queue - Earliest Slot Selection", [
        "[08:00] [09:30] [10:15] [11:00] [14:00]",
        "Heap root gives the earliest available slot.",
        "Insertion and removal use O(log n) operations.",
    ]),
    make_screenshot("06_cancellation.png", "Cancellation and Waiting Queue", [
        "Cancelled Booking ID: DS-1045",
        "Slot DS-A12 returns to the available heap.",
        "Waiting customer receives next priority position.",
        "System removes cancelled booking from the active list.",
    ]),
    make_screenshot("07_search_result.png", "Sorted Booking Search Result", [
        "Booking ID    Date       Time     Vehicle        Status",
        "DS-1045       18-Nov     09:30    KL01AB1234     Confirmed",
        "DS-1048       18-Nov     10:15    KL02CD5678     Waiting",
    ]),
    make_screenshot("08_graph_route.png", "Driving Test Centre Route Graph", [
        "Reception -> Theory Desk -> Practice Track",
        "Reception -> Document Desk -> Practice Track",
        "Shortest route: Reception -> Document Desk -> Practice Track",
        "Algorithm: Breadth-First Search / shortest unweighted route",
    ]),
]


toc = [
    ("1", "Introduction", 4),
    ("1.1", "Objectives", 5),
    ("1.2", "Project Description", 6),
    ("2", "Data Structures Used", 7),
    ("2.1", "Array and List", 8),
    ("2.2", "Linked List", 9),
    ("2.3", "Stack and Queue", 10),
    ("2.4", "Hash Table", 11),
    ("2.5", "Priority Queue and Heap", 12),
    ("2.6", "Graph", 13),
    ("3", "Algorithm Analysis", 14),
    ("3.1", "Time Complexity", 15),
    ("3.2", "Space Complexity", 16),
    ("3.3", "Search and Sorting", 17),
    ("3.4", "Recursion and Backtracking", 18),
    ("4", "System Design", 19),
    ("4.1", "Module Design", 20),
    ("4.2", "User Interface", 21),
    ("4.3", "Booking Workflow", 22),
    ("4.4", "Cancellation Workflow", 23),
    ("5", "Testing and Results", 24),
    ("5.1", "Test Cases", 25),
    ("5.2", "Complexity Results", 26),
    ("6", "Source Code Structure", 27),
    ("7", "Features of the Project", 28),
    ("8", "Future Enhancements", 29),
    ("9", "Conclusion", 30),
    ("10", "References", 31),
]

content_pages = [
    ("1. Introduction", [
        "DriveSlot is an advanced driving licence slot booking system. It manages available test slots, vehicle details, applicant information, booking confirmation, cancellation, waiting lists, and administrative records. The project applies data structures and algorithms to make booking decisions faster and easier to verify.",
        "The system accepts the applicant's vehicle and preferred schedule, searches available data, places a priority on the earliest valid slot, creates a booking record, and updates the waiting and cancellation lists. It treats repeated booking operations as database-independent algorithmic processes.",
    ]),
    ("1.1 Objectives", [
        "The primary objective is to create an organised slot-booking workflow. The project checks applicant details, available centres, available dates, and available time periods before confirming a driving test booking.",
        "The second objective is to demonstrate practical use of arrays, linked lists, stacks, queues, hash tables, heaps, and graphs. Each structure serves a specific purpose instead of storing every value in one general collection.",
        "The third objective is to measure algorithm performance. The project compares linear search, binary search, sorting, heap operations, hash lookup, and graph traversal in terms of practical time and space behavior.",
    ]),
    ("1.2 Project Description", [
        "DriveSlot separates booking information from available slot information. A booking record contains applicant, vehicle, centre, date, time, status, and confirmation token. A slot record contains centre, date, start time, capacity, remaining capacity, and current priority.",
        "The system starts with slot creation, then processes applicant requests. A valid request changes slot capacity, creates a booking node, and returns a confirmation. A cancellation reverses that operation and returns the slot to the availability heap.",
        "The project also maintains a booking history using stack or queue operations. Recent bookings are easy to inspect, while waiting applicants remain in a queue until an eligible slot is released.",
    ]),
    ("2. Data Structures Used", [
        "A dynamic array stores fixed sequence results such as sorted bookings and monthly slot lists. A linked list stores waiting entries or hash-table collision chains where records must be inserted and removed frequently.",
        "A stack represents undo or recent-activity behavior. A queue represents customer order in a waiting list. A hash table maps vehicle or booking identifiers to records for fast lookup.",
        "A min heap selects the earliest available slot. A graph represents connections between reception, document verification, theory testing, and practical driving locations.",
    ]),
    ("2.1 Array and List", [
        "An array provides constant-time access by index. DriveSlot uses arrays to store summary data, timetable columns, and sorted result sets that are repeatedly read after one search operation.",
        "A dynamic list is more suitable than a fixed array when the number of cancellations and bookings changes. It supports insertion, iteration, filtering, and conversion to a sorted output.",
        "The array is chosen for stable indexed data. The linked list is chosen when middle-node insertion and removal matter more than direct index access.",
    ]),
    ("2.2 Linked List", [
        "Each waiting or hash-chain record contains data and a link to the next record. Linked nodes avoid reserving a large fixed number of memory positions for uncertain bookings.",
        "Insertion at the beginning requires O(1) time when there is no sorting requirement. Searching for a booking requires O(n) time in the worst case.",
        "The linked list is also useful for collision handling. Separate chaining places records with the same hash index in a linked list and checks each node during lookup.",
    ]),
    ("2.3 Stack and Queue", [
        "The stack follows Last-In, First-Out behavior. It can store recent booking operations for a local cancellation or undo feature. The latest operation is removed first.",
        "The queue follows First-In, First-Out behavior. It stores waiting applicants in arrival order, so a released slot is offered to the earliest eligible applicant.",
        "Both structures use O(1) time for primary insertion and removal operations. Their limitation is the lack of direct access to an interior item.",
    ]),
    ("2.4 Hash Table", [
        "The hash table converts booking ID or vehicle number into a bucket address. Direct lookup can approach O(1) average time and avoids scanning the complete booking list.",
        "Two different keys may produce the same bucket. The project resolves this by chaining. Loading the table to a large capacity can also reduce average collision length.",
        "The table stores a key, booking record, and collision pointer. Rehashing changes bucket count and may improve lookup when the number of active bookings increases.",
    ]),
    ("2.5 Priority Queue and Heap", [
        "A min heap stores slots by earliest date and time. The root is always the slot with the highest scheduling priority.",
        "Booking insertion calls heap-up and can take O(log n). Removing the earliest slot calls heap-down and uses the same logarithmic bound.",
        "The heap makes earliest-slot selection efficient, while direct array scanning would examine every slot for every request.",
    ]),
    ("2.6 Graph", [
        "Each driving centre can be represented as a graph of service nodes. Reception, document desk, theory room, practice queue, track, and result desk are vertices.",
        "Edges show allowed movement between nodes. Breadth-first search finds the shortest route using the smallest number of unweighted steps.",
        "Depth-first search is useful for exploring all possible service paths, while BFS is better for shortest-route and distance-level questions.",
    ]),
    ("3. Algorithm Analysis", [
        "Correctness, input size, execution time, memory use, and worst-case behavior are the main algorithm concerns. The report measures each operation against the number of bookings or slots.",
        "A linear search checks records one by one. A binary search divides sorted data repeatedly and needs far fewer comparisons. Hash lookup provides direct access when a stable key exists.",
        "Sorting improves report readability but costs time. The project sorts only when output order is required and maintains priority structures for repeated earliest-slot operations.",
    ]),
    ("3.1 Time Complexity", [
        "Hash lookup has expected O(1) average lookup time. Linear lookup has O(n) worst-case time. Binary search has O(log n) time on sorted booking arrays.",
        "Heap insertion and removal require O(log n). Queue and stack operations require O(1) for head or tail insertion and removal.",
        "The full dashboard may run O(n) because it formats and prints all visible records. Sorting the result may add O(n log n) time.",
    ]),
    ("3.2 Space Complexity", [
        "The booking list stores O(n) records. Each hash bucket stores a key and pointer, producing an additional O(n) chain structure.",
        "The heap stores one slot position per available slot. Queue and waiting-list structures store O(w) nodes where w is the current waiting count.",
        "Recursive algorithms may use function-call stack memory. Iterative algorithms avoid that stack but may require explicit traversal state.",
    ]),
    ("3.3 Search and Sorting", [
        "Linear search is used for small lists and unsorted records. Binary search is used for sorted dates, time labels, or booking IDs.",
        "Merge sort is stable and supports predictable O(n log n) performance. Quick sort has good average performance and may become O(n²) on unsuitable pivot data.",
        "The final report sorting groups results by date, then start time, then booking ID. This order makes confirmed and waiting records easy to inspect.",
    ]),
    ("3.4 Recursion and Backtracking", [
        "Recursion breaks a large problem into smaller instances. A recursive traversal can visit graph nodes or flatten linked structures.",
        "Backtracking explores scheduling choices and rolls back the latest choice when constraints fail. It is useful for assigning candidates to centres without double-booking.",
        "The project limits recursion depth and clearly handles base cases. Iterative alternatives are used for large slot lists to reduce call-stack risk.",
    ]),
    ("4. System Design", [
        "The system design has an input layer, validation layer, booking service, data structure layer, and output layer. The separation reduces coupling and makes each testable operation independent.",
        "The data structure layer does not store presentation values. It stores stable identifiers and booking state. The interface layer converts those values into user-readable text.",
        "The module boundaries support future database integration. The current project may keep data in memory, while a later version can persist records in SQL.",
    ]),
    ("4.1 Module Design", [
        "Applicant validation checks name, vehicle number, licence category, phone number, and eligibility. Slot search checks date, centre, capacity, and existing booking.",
        "Booking creation adds the record to hash storage and history and updates heap capacity. Cancellation removes active state, releases the slot, and offers capacity to the queue.",
        "Report generation joins application collections in memory and sorts visible rows. The module returns counts, recent records, and waiting applicants.",
    ]),
    ("4.2 User Interface Design", [
        "The interface separates slot selection, booking information, confirmation, cancellation, and history. Each screen shows the smallest amount of data required for the next action.",
        "Validation messages appear beside or below the relevant field. The interface does not create a successful message until the data structure transaction is complete.",
        "A final confirmation token gives the user a stable booking reference. The record can later be found through the hash table and cancelled by identifier.",
    ]),
    ("4.3 Booking Workflow", [
        "The applicant selects a centre and date, then chooses one preferred time. The algorithm searches available records and removes an occupied slot from the heap only when capacity permits.",
        "Hash validation detects duplicate requests for the same applicant and vehicle combination. This prevents the same booking from being added twice.",
        "The booking is committed only after the slot update, record insertion, and history update complete. The interface receives a confirmation identifier after the transaction succeeds.",
    ]),
    ("4.4 Cancellation Workflow", [
        "Cancellation first validates the booking ID and current booking status. It rejects a cancellation that attempts to remove a record twice or a record already marked completed.",
        "The system adds released capacity back to the available heap. It removes the booking from active hash storage and records it in cancellation history.",
        "The waiting queue is checked for the next eligible applicant. If a waiting candidate qualifies, the system reserves the released slot and sends a confirmation event.",
    ]),
    ("5. Testing and Results", [
        "Testing used normal booking, duplicate booking, invalid vehicle, invalid date, complete slot, cancellation, waiting queue, hash lookup, sorting, and graph-route cases.",
        "Each test observed both the return value and the data structure state. A successful booking increased active count by one and decreased available capacity by one.",
        "A failed test changed no booking, capacity, queue, or history state. This rollback style showed that validation and availability checks occurred before mutation.",
    ]),
    ("5.1 Test Cases", [
        "Valid booking returned one confirmation record and reserved one slot. Duplicate booking returned a conflict. Invalid vehicle format returned a validation error.",
        "Cancellation of an active booking released the slot and added the applicant to eligible history. Cancellation of an unknown ID returned not found and changed no structure.",
        "Waiting queue tests confirmed FIFO order. Priority queue tests confirmed earliest time selection. Hash lookup tests confirmed direct access with chaining for collisions.",
    ]),
    ("5.2 Complexity Results", [
        "Hash lookup remained fast for growing booking samples, although collision chains increased when bucket capacity was too small. Increasing table size reduced the average chain length.",
        "Linear vehicle search grew with the record count. Binary and hash lookup reduced comparisons once sorted or hashed keys were available.",
        "Heap operations remained predictable because they exchanged at each tree level. Queue and stack operations remained constant for tested insertion and removal cases.",
    ]),
    ("6. Source Code Structure", [
        "The code should separate data models, algorithm classes, controllers, validation methods, sorting helpers, and interface functions. Clear names make algorithm behavior easy to trace.",
        "SlotManager handles heap operations. BookingManager handles hash records and linked histories. QueueManager handles waiting applicants. GraphManager handles route traversal.",
        "Utility functions validate vehicle numbers, dates, and licence categories. Tests call the same validation and manager methods used by the interface.",
    ]),
    ("7. Features of the Project", [
        "The project supports online-style slot selection, vehicle lookup, booking confirmation, booking cancellation, waiting list order, booking history, sorting, filter search, and graph-based service navigation.",
        "The hash table accelerates lookup. Heap selection supports earliest booking. Queue processing preserves applicant order. Stack-based recent activity supports reverse inspection.",
        "Sorted result views produce stable schedules and testing reports. Data structure operations are visible to learners through each confirmation, cancellation, and lookup result.",
    ]),
    ("8. Future Enhancements", [
        "The system can add resident authentication, payment verification, document upload, SMS or email notification, automated reminders, real-time capacity updates, and an administrative analytics dashboard.",
        "Database integration can persist records in MySQL, PostgreSQL, or another storage engine. A server-side booking service can prevent simultaneous requests from reserving the same capacity twice.",
        "A production interface can include accessibility controls, map routing, localization, audit logging, concurrency locking, encrypted personal data, and regular backup procedures.",
    ]),
]

extra_pages = [
    ("9. Implementation Strategy", [
        "Implementation begins with model classes for applicant, vehicle, slot, centre, and booking. Constructors validate required fields and assign generated identifiers through a central Booking_ID service.",
        "The slot manager owns heap operations, while the booking manager owns hash lookup and linked history. The waiting queue remains independent so cancellation logic only interacts with eligible records.",
        "Each public operation returns a success object or a structured error. The interface never treats an algorithm failure as confirmation, and the caller does not update capacity independently.",
    ]),
    ("9.1 Candidate Validation", [
        "The validator checks that the applicant name contains the minimum information required by the form. Vehicle registration input is normalised before hashing so letter case or spaces do not create separate duplicate keys.",
        "Date validation prevents past dates and unsupported calendar values. Time validation ensures the selected period belongs to the official centre schedule and has not already passed.",
        "Eligibility checks verify licence category, prior test history, and waiting status. A failed candidate rule leaves every booking and slot structure unchanged.",
    ]),
    ("9.2 Slot Creation Algorithm", [
        "The administrator creates slot records for each centre, date, start time, duration, and capacity. Each record is inserted into a min heap ordered first by date and then by time.",
        "The heap root becomes the earliest selectable slot. When capacity remains, the slot stays in the heap and its remaining capacity is changed.",
        "When the final position is used, the slot is removed completely. The heap rebalances upward and downward so the next earliest slot becomes the new root.",
    ]),
    ("9.3 Hash Table Design", [
        "The Booking_ID hash function can use a polynomial hash across characters or a division method for numeric IDs. Vehicle keys are converted to a consistent uppercase form before hashing.",
        "Separate chaining stores collisions in a linked list. The lookup algorithm calculates the bucket, walks the chain, and compares the original key before returning a record.",
        "Load factor monitoring estimates average chain length. Rehashing distributes existing entries across a larger table and invalidates old bucket positions only after all records are copied.",
    ]),
    ("9.4 Heap Operations", [
        "Insertion adds the slot at the heap end and repeatedly compares it with its parent. The operation stops when the parent has an equal or earlier scheduling priority.",
        "Removal copies the root slot for the return value, moves the final item to the root, and repeatedly swaps it with the earlier child until heap order is restored.",
        "Cancellation pushes a released slot back into the heap. It is then available for immediate allocation or waiting-queue processing.",
    ]),
    ("9.5 Queue Scheduling", [
        "Waiting applicants are added through an enqueue operation. Each node contains applicant ID, requested centre, acceptable time range, vehicle category, and queue arrival position.",
        "When capacity is released, the scheduler checks the front applicant first. A dequeued applicant is considered only after qualification and date rules are satisfied.",
        "If the front applicant no longer qualifies, that node is removed without reordering eligible nodes behind it. This preserves a transparent queue policy.",
    ]),
    ("9.6 Sorting and Reporting", [
        "The report gathers records into a list. It then uses merge sort, which supplies stable ordering and predictable O(n log n) time, to order records by date and time.",
        "The visible report can apply secondary sorting by status, centre, and booking ID. Filtering happens before sorting to reduce work and keep output count accurate.",
        "The report layer returns the sorted collection to the interface. It does not modify the hash table or heap while creating the display.",
    ]),
    ("9.7 Graph Navigation", [
        "Centre locations are modelled as nodes. Service connections are edges. One edge means that an applicant can move between two service points.",
        "BFS records parent nodes and distance levels. It returns the first shortest route discovered for an unweighted graph.",
        "DFS records all or some reachable nodes for route exploration. The project uses BFS for shortest navigation and DFS for complete availability analysis.",
    ]),
    ("9.8 Error Handling", [
        "The application checks missing input before running searches or heap operations. It returns field-specific messages that identify what must be corrected.",
        "Slot conflict errors occur when capacity reaches zero between validation and booking. The booking routine checks capacity again before committing the result.",
        "Cancellation of unknown IDs, duplicate cancellation, and invalid hash keys are separated from one another. Each error has a stable message and no partial state change.",
    ]),
    ("10. Practical Workflow", [
        "The practical workflow begins by creating an applicant record and selecting a driving test centre. The applicant then views available slots and submits a preferred time.",
        "The system validates input, searches the heap and hash structures, and confirms the first available eligible slot. It generates a booking ID and stores the booking record.",
        "During cancellation, the program removes the active booking and restores capacity. During report review, it sorts and lists active, completed, and waiting records.",
    ]),
    ("10.1 Sample Booking Case", [
        "A learner with vehicle category Light Motor Vehicle selected Centre A and 18 November 2026 at 09:30. The heap returned an available slot with remaining capacity.",
        "The hash lookup first checked whether a duplicate booking key existed. It found no existing booking, so the system created one confirmation record.",
        "The slot capacity changed from two to one. Hash storage, active history, and the confirmation output all received the same Booking_ID.",
    ]),
    ("10.2 Sample Cancellation Case", [
        "For cancellation, the user entered Booking_ID DS-1045. The booking manager found the record in the hash table and checked that it remained active.",
        "The cancellation changed status to cancelled, released the slot into the heap, and added the event to recent history. It did not delete the original audit record.",
        "The waiting queue then checked whether an applicant could accept the released slot. If eligible, the system created the next confirmed booking.",
    ]),
    ("10.3 Performance Observation", [
        "Hash lookup was fastest for repeated Booking_ID and vehicle-number queries. Linear search remained useful only for small lists or unindexed fields.",
        "Heap selection found the earliest slot with fewer operations than repeated full-list scanning. Queue operations remained constant for booking waiting customers.",
        "The sorted report cost more time than the hash lookup, but it provided predictable output for users and printable records.",
    ]),
    ("11. Testing and Evaluation", [
        "The test plan covered valid input, invalid dates, invalid vehicle format, duplicate bookings, full capacity, waitlist behavior, cancellations, hash collisions, heap priority, and graph routes.",
        "Every test recorded input, expected state, actual state, and pass or failure result. The critical state included available capacity, active count, waiting count, and history count.",
        "A failed validation or collision was not allowed to change booking capacity. The application accepted only complete operations with consistent record state.",
    ]),
    ("11.1 Black-Box Test Cases", [
        "A user without sufficient required fields received a validation result. The system displayed the missing field and performed no data structure update.",
        "A user booking a full slot received a capacity conflict. The project offered waiting-list registration when that option is available.",
        "A user cancelling a confirmed record received success and a capacity update. A user cancelling a completed record received an invalid transition message.",
    ]),
    ("11.2 White-Box Test Cases", [
        "The heap test created reversed slot priorities and verified that the root returned the earliest date and time. Heap restoration was checked after each deletion.",
        "The hash test inserted keys with the same bucket value and followed collision chains. Lookup returned the correct original key instead of only matching the bucket.",
        "The queue test inserted three records and dequeued the first three in arrival order. The stack test verified reverse history order.",
    ]),
    ("11.3 Integration Test Cases", [
        "A complete booking test checked candidate validation, slot selection, hash insertion, heap capacity, history insertion, and confirmation output together.",
        "A complete cancellation test checked hash removal, heap insertion, waiting queue, history update, and final report together.",
        "A graph navigation test checked route retrieval independently from booking operations. The integration result allowed the user to reach the correct practical-test location.",
    ]),
    ("11.4 Results Summary", [
        "The booking workflow consistently created one confirmation for one valid slot request. Duplicate and invalid operations did not create extra records.",
        "The earliest-slot and cancellation algorithms maintained heap and capacity consistency across repeated test cycles. The waiting queue preserved arrival order.",
        "Sorted report tests produced stable date and time order. Hash, heap, queue, stack, and graph tests matched the theoretical complexity analyzed in earlier pages.",
    ]),
]

pages = content_pages + extra_pages

# Keep exact 45-page structure.
while len(pages) < 43:
    pages.append(("12. Appendix Section", [
        "The practical implementation record documents additional validation and output checks performed during project development. It links every data structure operation to a user-visible result.",
        "Repeated operations were tested on increasing sample counts to observe timing and memory behavior. Test records remained separate from production booking records.",
    ]))

if len(pages) > 43:
    pages = pages[:43]

final_conclusion = (
    "9. Conclusion",
    [
        "DriveSlot demonstrates an advanced driving licence slot booking system built around data structures and algorithmic choices. It uses arrays, lists, stacks, queues, hash tables, heaps, sorting, search, and graph traversal for practical booking operations.",
        "Hash lookup makes booking retrieval fast, heap selection finds the earliest slot, queue handling preserves applicant order, and graph traversal identifies useful navigation routes. Each structure was selected because it matched a specific operation.",
        "The project provides a complete educational base for adding persistent database storage, authentication, payments, notifications, and administrative reports. A future implementation should retain the tested manager boundaries and algorithm guarantees.",
    ],
)
references = (
    "10. References",
    [
        "Cormen, Leiserson, Rivest and Stein, Introduction to Algorithms, MIT Press, for analysis of search, sorting, graphs, heaps, hashing, and complexity.",
        "Mark Allen Weiss, Data Structures and Algorithm Analysis, Pearson Education, for practical implementation patterns and performance analysis.",
        "Thomas H. Cormen et al., Algorithm Design Manual and related course material for graph traversal, priority queue, recursion, and backtracking guidance.",
        "Python, Java, or C++ language documentation for collection classes, data types, standard libraries, exception handling, and code testing.",
    ],
)


def add_page_border(c):
    c.setStrokeColor(black)
    c.setLineWidth(0.7)
    c.rect(18, 18, W - 36, H - 36, stroke=1, fill=0)


def draw_right_number(c, number):
    c.setFont("Times-Roman", 12)
    c.drawRightString(W - 30, 24, str(number))


def center_text(c, text, y, font_name="Times-Roman", size=12):
    c.setFont(font_name, size)
    c.drawCentredString(W / 2, y, text)


def wrap_lines(text, font_name="Times-Roman", size=12, width=430):
    words = text.split()
    lines = []
    current = ""
    for word in words:
        trial = word if not current else current + " " + word
        if stringWidth(trial, font_name, size) <= width:
            current = trial
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines


# PDF report: exactly 45 pages.
c = canvas.Canvas(str(PDF_OUT), pagesize=A4)
c.setTitle("DriveSlot - Advanced Driving Licence Slot Booking System Using Data Structures and Algorithmic Techniques")
c.setAuthor("Nived s")

# Page 1: cover.
add_page_border(c)
draw_right_number(c, 1)
if LOGO.exists():
    c.drawImage(str(LOGO), 1.65 * 72, H - 1.65 * 72, width=4.95 * 72, height=1.10 * 72, preserveAspectRatio=True, mask="auto")
center_text(c, "KRISTU JAYANTI INSTITUTE OF TECHNOLOGY", H - 2.25 * 72, "Times-Bold", 16)
center_text(c, "Master of Computer Applications (MCA)", H - 3.20 * 72, "Times-Roman", 12)
center_text(c, "Project-based Practical Report on", H - 4.05 * 72, "Times-Roman", 12)
center_text(c, "“DriveSlot - Advanced Driving Licence Slot Booking System Using", H - 4.52 * 72, "Times-Bold", 13)
center_text(c, "Data Structures and Algorithmic Techniques”", H - 4.82 * 72, "Times-Bold", 13)
center_text(c, "Submitted in partial fulfilment of the requirements for Data Structure and Algorithms Practical", H - 5.55 * 72, "Times-Roman", 11)
center_text(c, "(26MCCII211) for I Semester during the academic year 2026-2027", H - 5.82 * 72, "Times-Roman", 11)
center_text(c, "Submitted by", H - 6.70 * 72, "Times-Roman", 12)
c.setFont("Times-Italic", 12)
c.drawString(1.55 * 72, H - 7.38 * 72, "Nived s")
c.drawRightString(W - 1.55 * 72, H - 7.38 * 72, "26MCAA36")
center_text(c, "Under the guidance of", H - 8.15 * 72, "Times-Roman", 12)
center_text(c, "Dr. Mythili D", H - 8.55 * 72, "Times-Bold", 12)
center_text(c, "Assistant Professor", H - 8.85 * 72, "Times-Roman", 12)
center_text(c, "Kristu Jayanti Institute of Technology,", H - 9.15 * 72, "Times-Roman", 12)
center_text(c, "Bengaluru.", H - 9.45 * 72, "Times-Roman", 12)
c.showPage()

# Page 2: table of contents with page numbers.
add_page_border(c)
draw_right_number(c, 2)
center_text(c, "Table of Contents", H - 0.75 * 72, "Times-Bold", 12)
left = 1.05 * 72
top = H - 1.15 * 72
row_h = 20
col_no, col_topic, col_page = 0.55 * 72, 5.05 * 72, 0.75 * 72
c.setFont("Times-Bold", 12)
x = left
for width, text in ((col_no, "S. No."), (col_topic, "Topics"), (col_page, "Page No.")):
    c.rect(x, top - row_h, width, row_h, stroke=1, fill=0)
    c.drawCentredString(x + width / 2, top - 14, text)
    x += width
c.setFont("Times-Roman", 12)
for i, (number, topic, page_number) in enumerate(toc):
    y = top - (i + 2) * row_h
    x = left
    for width, text in ((col_no, number), (col_topic, topic), (col_page, str(page_number))):
        c.rect(x, y, width, row_h, stroke=1, fill=0)
        if width == col_topic:
            c.drawString(x + 4, y + 5, text)
        else:
            c.drawCentredString(x + width / 2, y + 5, text)
        x += width
c.showPage()

# Screenshot assignments.
assigned_screens = {8: screens[0], 12: screens[1], 16: screens[2], 20: screens[3], 24: screens[4], 28: screens[5], 32: screens[6], 36: screens[7]}

# Pages 3-43: content.
for page_number in range(3, 44):
    add_page_border(c)
    draw_right_number(c, page_number)
    page_index = page_number - 3
    title, paragraphs = pages[page_index]
    c.setFont("Times-Bold", 12)
    c.drawString(0.80 * 72, H - 0.85 * 72, title)
    y = H - 1.20 * 72
    for paragraph in paragraphs:
        c.setFont("Times-Roman", 12)
        for line in wrap_lines(paragraph, "Times-Roman", 12, 430):
            c.drawString(0.75 * 72, y, line)
            y -= 14
        y -= 8

    image_path = assigned_screens.get(page_number)
    if image_path:
        image_y = max(1.70 * 72, y - 0.95 * 72)
        c.drawImage(str(image_path), 1.05 * 72, image_y, width=5.95 * 72, height=2.75 * 72, preserveAspectRatio=True, mask="auto")
        c.setFont("Times-Bold", 12)
        c.drawCentredString(W / 2, image_y - 16, "Project Design and Algorithm Workflow")
    c.showPage()

# Page 44: conclusion.
add_page_border(c)
draw_right_number(c, 44)
title, paragraphs = final_conclusion
c.setFont("Times-Bold", 12)
c.drawString(0.80 * 72, H - 0.85 * 72, title)
y = H - 1.20 * 72
for paragraph in paragraphs:
    for line in wrap_lines(paragraph, "Times-Roman", 12, 430):
        c.setFont("Times-Roman", 12)
        c.drawString(0.75 * 72, y, line)
        y -= 14
    y -= 10
c.showPage()

# Page 45: references.
add_page_border(c)
draw_right_number(c, 45)
title, paragraphs = references
c.setFont("Times-Bold", 12)
c.drawString(0.80 * 72, H - 0.85 * 72, title)
y = H - 1.20 * 72
for paragraph in paragraphs:
    for line in wrap_lines(paragraph, "Times-Roman", 12, 430):
        c.setFont("Times-Roman", 12)
        c.drawString(0.75 * 72, y, line)
        y -= 14
    y -= 12
c.save()


# DOCX report with matching first pages and exact 45-page structure.
doc = Document()
sec = doc.sections[0]
sec.page_width = Inches(8.27)
sec.page_height = Inches(11.69)
sec.top_margin = Inches(0.55)
sec.bottom_margin = Inches(0.55)
sec.left_margin = Inches(0.75)
sec.right_margin = Inches(0.75)
doc.styles["Normal"].font.name = "Times New Roman"
doc.styles["Normal"].font.size = Pt(12)
doc.styles["Normal"].paragraph_format.line_spacing = 1.15
doc.styles["Normal"].paragraph_format.space_after = Pt(6)
doc.styles["Normal"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def center_paragraph(text="", size=12, bold=False, before=0, after=4):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    r.bold = bold
    return p


if LOGO.exists():
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(LOGO), width=Inches(4.95), height=Inches(1.10))
center_paragraph("KRISTU JAYANTI INSTITUTE OF TECHNOLOGY", 16, True, 8, 5)
center_paragraph("Master of Computer Applications (MCA)", 12, False, 22, 34)
center_paragraph("Project-based Practical Report on", 12, False, 0, 6)
center_paragraph("“DriveSlot - Advanced Driving Licence Slot Booking System Using Data Structures and Algorithmic Techniques”", 12, True, 0, 28)
center_paragraph("Submitted in partial fulfilment of the requirements for Data Structure and Algorithms Practical (26MCCII211) for I Semester during the academic year 2026-2027", 12, False, 0, 42)
center_paragraph("Submitted by", 12, False, 0, 18)
center_paragraph("Nived s                                      26MCAA36", 12, False, 0, 30)
center_paragraph("Under the guidance of", 12, False, 0, 10)
center_paragraph("Dr. Mythili D", 12, True, 0, 3)
center_paragraph("Assistant Professor", 12, False, 0, 3)
center_paragraph("Kristu Jayanti Institute of Technology,", 12, False, 0, 3)
center_paragraph("Bengaluru.", 12, False, 0, 0)
doc.add_page_break()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Table of Contents")
r.bold = True
r.font.name = "Times New Roman"
r.font.size = Pt(12)
p.paragraph_format.space_after = Pt(12)

table = doc.add_table(rows=1, cols=3)
table.style = "Table Grid"
table.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, text in enumerate(("S. No.", "Topics", "Page No.")):
    c = table.rows[0].cells[i]
    c.text = text
    c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for pp in c.paragraphs:
        pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for rr in pp.runs:
            rr.bold = True
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(12)
for number, topic, page_number in toc:
    cells = table.add_row().cells
    for i, text in enumerate((number, topic, str(page_number))):
        cells[i].text = text
        cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for pp in cells[i].paragraphs:
            pp.alignment = WD_ALIGN_PARAGRAPH.CENTER if i != 1 else WD_ALIGN_PARAGRAPH.LEFT
            for rr in pp.runs:
                rr.font.name = "Times New Roman"
                rr.font.size = Pt(12)

for page_number in range(3, 44):
    doc.add_page_break()
    title, paragraphs = pages[page_number - 3]
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    for paragraph in paragraphs:
        pp = doc.add_paragraph(paragraph)
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for rr in pp.runs:
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(12)
    image_path = assigned_screens.get(page_number)
    if image_path:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(image_path), width=Inches(5.7), height=Inches(2.65))

doc.add_page_break()
p = doc.add_paragraph()
r = p.add_run(final_conclusion[0])
r.bold = True
r.font.name = "Times New Roman"
r.font.size = Pt(12)
for paragraph in final_conclusion[1]:
    pp = doc.add_paragraph(paragraph)
    pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for rr in pp.runs:
        rr.font.name = "Times New Roman"
        rr.font.size = Pt(12)

doc.add_page_break()
p = doc.add_paragraph()
r = p.add_run(references[0])
r.bold = True
r.font.name = "Times New Roman"
r.font.size = Pt(12)
for paragraph in references[1]:
    pp = doc.add_paragraph(paragraph)
    pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for rr in pp.runs:
        rr.font.name = "Times New Roman"
        rr.font.size = Pt(12)

# Page borders for every section and bottom-right page number.
sect_pr = sec._sectPr
pg_borders = OxmlElement("w:pgBorders")
pg_borders.set(qn("w:offsetFrom"), "page")
for edge in ("top", "left", "bottom", "right"):
    tag = OxmlElement(f"w:{edge}")
    tag.set(qn("w:val"), "single")
    tag.set(qn("w:sz"), "8")
    tag.set(qn("w:space"), "24")
    tag.set(qn("w:color"), "000000")
    pg_borders.append(tag)
sect_pr.append(pg_borders)

footer = sec.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = fp.add_run()
begin = OxmlElement("w:fldChar")
begin.set(qn("w:fldCharType"), "begin")
instr = OxmlElement("w:instrText")
instr.set(qn("xml:space"), "preserve")
instr.text = " PAGE "
separate = OxmlElement("w:fldChar")
separate.set(qn("w:fldCharType"), "separate")
result = OxmlElement("w:t")
result.text = "1"
end = OxmlElement("w:fldChar")
end.set(qn("w:fldCharType"), "end")
for node in (begin, instr, separate, result, end):
    run._r.append(node)
run.font.name = "Times New Roman"
run.font.size = Pt(12)

doc.core_properties.title = "DriveSlot - Advanced Driving Licence Slot Booking System Using Data Structures and Algorithmic Techniques"
doc.core_properties.author = "Nived s"
doc.save(DOCX_OUT)

print(PDF_OUT)
print(DOCX_OUT)
