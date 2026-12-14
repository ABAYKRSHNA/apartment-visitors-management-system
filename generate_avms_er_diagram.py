from pathlib import Path
from PIL import Image, ImageDraw, ImageFont


BASE = Path(r"C:\Users\abayz\OneDrive\Desktop\Apartment Visitors Management System ADBMS")
OUTPUT = BASE / "AVMS_Proper_ER_Diagram.png"

W, H = 1800, 1250
img = Image.new("RGB", (W, H), "white")
draw = ImageDraw.Draw(img)

try:
    title_font = ImageFont.truetype("arialbd.ttf", 36)
    entity_font = ImageFont.truetype("arialbd.ttf", 24)
    field_font = ImageFont.truetype("arial.ttf", 19)
    small_font = ImageFont.truetype("arial.ttf", 17)
except Exception:
    title_font = entity_font = field_font = small_font = ImageFont.load_default()

BLUE = "#2455A4"
DARK = "#1F2937"
LIGHT = "#EEF4FF"
GREEN = "#DFF4EA"

entities = {
    "APARTMENT": (40, 170, [
        ("PK", "Apartment_ID"),
        ("", "Apartment_Name"),
        ("", "Address"),
    ]),
    "BLOCK": (340, 170, [
        ("PK", "Block_ID"),
        ("FK", "Apartment_ID"),
        ("", "Block_Name"),
    ]),
    "FLAT": (640, 170, [
        ("PK", "Flat_ID"),
        ("FK", "Block_ID"),
        ("", "Flat_Number"),
    ]),
    "RESIDENT": (940, 170, [
        ("PK", "Resident_ID"),
        ("FK", "Flat_ID"),
        ("", "Name"),
        ("", "Phone"),
    ]),
    "SECURITY_GUARD": (1240, 170, [
        ("PK", "Guard_ID"),
        ("", "Name"),
        ("UK", "Username"),
        ("", "Password_Hash"),
        ("", "Shift"),
    ]),
    "VISITOR": (40, 540, [
        ("PK", "Visitor_ID"),
        ("", "Name"),
        ("", "Phone"),
        ("", "ID_Type"),
        ("", "ID_Number"),
    ]),
    "VEHICLE": (340, 540, [
        ("PK", "Vehicle_ID"),
        ("FK", "Visitor_ID"),
        ("", "Vehicle_Number"),
        ("", "Vehicle_Type"),
    ]),
    "VISIT_RECORD": (940, 500, [
        ("PK", "Visit_ID"),
        ("FK", "Visitor_ID"),
        ("FK", "Resident_ID"),
        ("FK", "Guard_ID"),
        ("FK", "Vehicle_ID [optional]"),
        ("", "Pass_Token"),
        ("", "Entry_Time"),
        ("", "Exit_Time"),
        ("", "Purpose"),
        ("", "Gate_No"),
        ("", "Parking_Slot"),
        ("", "Expected_Duration_Hours"),
        ("", "Status"),
    ]),
}


def box(entity, x, y, fields):
    width = 260
    header_height = 46
    row_height = 30
    height = header_height + row_height * len(fields) + 16
    draw.rounded_rectangle((x, y, x + width, y + height), radius=10, fill=LIGHT, outline=BLUE, width=3)
    draw.rectangle((x, y, x + width, y + header_height), fill=BLUE, outline=BLUE)
    bbox = draw.textbbox((0, 0), entity, font=entity_font)
    draw.text((x + (width - (bbox[2] - bbox[0])) / 2, y + 10), entity, font=entity_font, fill="white")
    for i, (key, field_name) in enumerate(fields):
        yy = y + header_height + 12 + i * row_height
        if key:
            draw.text((x + 12, yy), key, font=small_font, fill="#B42318" if key != "UK" else "#087A55")
            draw.text((x + 58, yy), field_name, font=field_font, fill=DARK)
        else:
            draw.text((x + 58, yy), field_name, font=field_font, fill=DARK)
    return (x, y, x + width, y + height)


boxes = {}
for entity, (x, y, fields) in entities.items():
    boxes[entity] = box(entity, x, y, fields)


def line(points, label=None, label_pos=None, crow_left=True, crow_right=True):
    pts = [(int(x), int(y)) for x, y in points]
    draw.line(pts, fill=DARK, width=3)
    if label and label_pos:
        lx, ly = label_pos
        draw.rectangle((lx - 4, ly - 20, lx + 95, ly + 8), fill="white")
        draw.text((lx, ly - 18), label, font=small_font, fill=DARK)


def crow_end(x, y, direction):
    if direction == "right":
        draw.polygon([(x, y - 12), (x + 18, y), (x, y + 12)], fill="white", outline=DARK)
        draw.line((x, y - 12, x, y + 12), fill=DARK, width=3)
        draw.line((x - 1, y, x - 18, y), fill=DARK, width=3)
    else:
        draw.polygon([(x, y - 12), (x - 18, y), (x, y + 12)], fill="white", outline=DARK)
        draw.line((x, y - 12, x, y + 12), fill=DARK, width=3)
        draw.line((x + 1, y, x + 18, y), fill=DARK, width=3)


# Relationship lines
line([(300, 245), (340, 245)], "1 : M", (305, 260))
line([(600, 245), (640, 245)], "1 : M", (605, 260))
line([(900, 245), (940, 245)], "1 : M", (905, 260))
line([(300, 620), (340, 620)], "1 : M", (305, 635))
line([(1200, 255), (940 + 130, 500)], "1 : M", (1120, 360))
line([(1500, 255), (1200, 500)], "1 : M", (1360, 360))
line([(1200, 620), (940 + 130, 500)], "1 : M", (1200, 660))
line([(600, 620), (940, 620)], "0/1 : 0..M", (720, 635))

# Crow's-foot symbols
crow_end(300, 245, "right")
crow_end(340, 245, "left")
crow_end(600, 245, "right")
crow_end(640, 245, "left")
crow_end(900, 245, "right")
crow_end(940, 245, "left")
crow_end(300, 620, "right")
crow_end(340, 620, "left")
crow_end(940, 620, "left")
crow_end(600, 620, "right")

draw.text((45, 35), "TruGate Apartment Visitor Management System", font=title_font, fill=DARK)
draw.text((45, 82), "Entity Relationship Diagram (ERD) - Based on avms_db.sql", font=entity_font, fill=BLUE)
draw.text((45, 118), "PK = Primary Key   FK = Foreign Key   UK = Unique Key", font=small_font, fill=DARK)

draw.rounded_rectangle((40, 900, 1760, 1180), radius=12, fill="#FAFBFC", outline="#9CA3AF", width=2)
draw.text((70, 925), "Relationship Summary", font=entity_font, fill=BLUE)
summary = [
    "APARTMENT (1) ----< BLOCK (M) ----< FLAT (M) ----< RESIDENT (M)",
    "VISITOR (1) ----< VEHICLE (M)      RESIDENT (1) ----< VISIT_RECORD (M)",
    "SECURITY_GUARD (1) ----< VISIT_RECORD (M)      VISITOR (1) ----< VISIT_RECORD (M)",
    "VEHICLE (0..1) ----< VISIT_RECORD (M); Vehicle_ID is nullable in VISIT_RECORD",
    "VISIT_RECORD is the central transaction entity. It stores pass, entry, exit, purpose, gate, parking and status.",
]
for i, text in enumerate(summary):
    draw.text((70, 970 + i * 38), text, font=field_font, fill=DARK)

img.save(OUTPUT, quality=95)
print(OUTPUT)
