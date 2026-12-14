import os
import secrets
import uuid
import qrcode
import io
import base64
from functools import wraps
from datetime import datetime

from flask import Flask, render_template, request, redirect, url_for, flash, session
import mysql.connector
from mysql.connector import Error

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY") or secrets.token_hex(32)

# Database Configuration
DB_CONFIG = {
    "host": os.environ.get("DB_HOST", "localhost"),
    "user": os.environ.get("DB_USER", "root"),
    "password": os.environ.get("DB_PASSWORD", ""),
    "database": os.environ.get("DB_NAME", "avms_db"),
}

def get_db():
    return mysql.connector.connect(**DB_CONFIG)


def get_table_columns(table_name):
    conn = get_db()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute(f"SHOW COLUMNS FROM `{table_name}`")
        return [row["Field"] for row in cursor.fetchall()]
    finally:
        cursor.close()
        conn.close()


DEFAULT_GUARD_PASSWORD = "guard123"
DEFAULT_GUARDS = {
    "guard1": {"Guard_ID": 1, "Name": "Suresh", "Shift": "Gate 1"},
    "guard2": {"Guard_ID": 2, "Name": "Anil", "Shift": "Gate 2"},
    "gaurd": {"Guard_ID": 1, "Name": "Suresh", "Shift": "Gate 1"},
}


def get_guard_by_login(username, password):
    username = (username or "").strip()
    password = (password or "").strip()
    normalized_username = username.lower()

    default_guard = DEFAULT_GUARDS.get(normalized_username)
    if default_guard and password == DEFAULT_GUARD_PASSWORD:
        return {**default_guard, "Username": normalized_username}

    conn = get_db()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SHOW TABLES")
        tables = [row[next(iter(row.keys()))] for row in cursor.fetchall()]
        table_match = None

        for table_name in tables:
            normalized = table_name.lower().replace("_", "")
            if normalized in {"securityguard", "security_guard"}:
                table_match = table_name
                break

        if not table_match:
            return default_guard if default_guard and password == DEFAULT_GUARD_PASSWORD else None

        cursor.execute(f"SHOW COLUMNS FROM `{table_match}`")
        columns = [row["Field"] for row in cursor.fetchall()]

        def find_column(*aliases):
            alias_values = {alias.lower() for alias in aliases}
            for column in columns:
                if column.lower() in alias_values:
                    return column
            normalized_aliases = {alias.lower().replace("_", "").replace("-", "") for alias in aliases}
            for column in columns:
                normalized = column.lower().replace("_", "").replace("-", "")
                if normalized in normalized_aliases:
                    return column
            return None

        username_field = find_column("Username", "UserName", "user_name", "username", "Login", "Login_ID")
        password_field = find_column("Password_Hash", "Password", "password_hash", "password", "Pass_Hash", "Pwd")

        if username_field and password_field:
            cursor.execute(
                f"SELECT * FROM `{table_match}` WHERE `{username_field}` = %s AND `{password_field}` = %s",
                (username, password),
            )
            guard = cursor.fetchone()
            if guard:
                return guard

        phone_field = find_column("Phone", "Mobile", "phone_number")
        name_field = find_column("Name", "Full_Name", "full_name")

        if phone_field:
            cursor.execute(f"SELECT * FROM `{table_match}` WHERE `{phone_field}` = %s", (username,))
            guard = cursor.fetchone()
            if guard and password == DEFAULT_GUARD_PASSWORD:
                return guard

        if name_field:
            cursor.execute(f"SELECT * FROM `{table_match}` WHERE LOWER(`{name_field}`) = %s", (normalized_username,))
            guard = cursor.fetchone()
            if guard and password == DEFAULT_GUARD_PASSWORD:
                return guard

        if phone_field and password == DEFAULT_GUARD_PASSWORD:
            if name_field:
                cursor.execute(
                    f"SELECT * FROM `{table_match}` WHERE `{phone_field}` = %s OR LOWER(`{name_field}`) = %s",
                    (username, normalized_username),
                )
            else:
                cursor.execute(f"SELECT * FROM `{table_match}` WHERE `{phone_field}` = %s", (username,))
            guard = cursor.fetchone()
            if guard:
                return guard

        return None
    finally:
        cursor.close()
        conn.close()

# Authentication Decorator Guard
def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if "guard_id" not in session:
            flash("Clearance Denied: Please authenticate with security credentials.", "danger")
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated_function

# -------------------------------------------------------------
# AUTHENTICATION ROUTES
# -------------------------------------------------------------
@app.route("/login", methods=["GET", "POST"])
def login():
    if "guard_id" in session:
        return redirect(url_for("index"))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()

        try:
            guard = get_guard_by_login(username, password)
        except Exception as exc:
            flash(f"Login database error: {exc}", "danger")
            guard = None

        if guard:
            session["guard_id"] = guard["Guard_ID"]
            session["guard_name"] = guard["Name"]
            session["guard_gate"] = guard.get("Shift", "Gate 1")
            flash(f"Access Granted: Officer {guard['Name']} verified.", "success")
            return redirect(url_for("index"))
        else:
            flash("Invalid security username or password key.", "danger")

    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    flash("Security station logged out successfully.", "info")
    return redirect(url_for("login"))

# -------------------------------------------------------------
# DASHBOARD
# -------------------------------------------------------------
@app.route("/")
@login_required
def index():
    conn = get_db()
    cursor = conn.cursor(dictionary=True)

    visit_columns = get_table_columns("VISIT_RECORD")
    has_parking_slot = "Parking_Slot" in visit_columns
    duration_column = "Expected_Duration_Hours" if "Expected_Duration_Hours" in visit_columns else "Expected_Duration" if "Expected_Duration" in visit_columns else None

    selected_fields = [
        "vr.Visit_ID",
        "COALESCE(vr.Pass_Token, CONCAT('PASS-', vr.Visit_ID)) AS Pass_Token",
        "v.Name AS Visitor_Name",
        "v.Phone AS Visitor_Phone",
        "f.Flat_Number",
        "b.Block_Name",
        "vr.Gate_No",
        "vr.Parking_Slot AS Parking_Slot" if has_parking_slot else "NULL AS Parking_Slot",
        "vr.Entry_Time",
        "TIMESTAMPDIFF(MINUTE, vr.Entry_Time, NOW()) AS Minutes_Elapsed",
        f"COALESCE(vr.{duration_column}, 2) AS Expected_Duration_Hours" if duration_column else "2 AS Expected_Duration_Hours",
    ]

    cursor.execute(
        f"""
            SELECT 
                {', '.join(selected_fields)}
            FROM VISIT_RECORD vr
            JOIN VISITOR v ON vr.Visitor_ID = v.Visitor_ID
            JOIN RESIDENT r ON vr.Resident_ID = r.Resident_ID
            JOIN FLAT f ON r.Flat_ID = f.Flat_ID
            JOIN BLOCK b ON f.Block_ID = b.Block_ID
            WHERE vr.Exit_Time IS NULL AND vr.Status = 'Checked-In'
            ORDER BY vr.Visit_ID DESC
        """
    )
    active_visitors = cursor.fetchall()
    
    cursor.execute("SELECT COUNT(*) AS total FROM VISIT_RECORD")
    total_visits = cursor.fetchone()["total"]
    
    cursor.execute("SELECT COUNT(*) AS active FROM VISIT_RECORD WHERE Exit_Time IS NULL")
    active_count = cursor.fetchone()["active"]

    overstay_count = sum(
        1 for v in active_visitors 
        if v["Minutes_Elapsed"] > (v["Expected_Duration_Hours"] * 60)
    )

    cursor.close()
    conn.close()
    return render_template(
        "index.html", 
        visitors=active_visitors, 
        total_visits=total_visits, 
        active_count=active_count,
        overstay_count=overstay_count
    )

# -------------------------------------------------------------
# VISITOR CHECK-IN
# -------------------------------------------------------------
@app.route("/checkin", methods=["GET", "POST"])
@login_required
def checkin():
    if request.method == "POST":
        v_name = request.form.get("visitor_name", "").strip()
        v_phone = request.form.get("visitor_phone", "").strip()
        id_type = request.form.get("id_type")
        id_number = request.form.get("id_number", "").strip()

        r_id = request.form.get("resident_id")
        g_id = session.get("guard_id")
        v_num = request.form.get("vehicle_number") or None
        v_type = request.form.get("vehicle_type") or None
        purpose = request.form.get("purpose")
        gate_no = request.form.get("gate_no")
        parking_slot = request.form.get("parking_slot") or None
        duration = request.form.get("expected_duration") or 2

        pass_token = f"PASS-{datetime.now().strftime('%Y%m%d')}-{uuid.uuid4().hex[:6].upper()}"

        conn = get_db()
        cursor = conn.cursor(dictionary=True)
        try:
            conn.start_transaction()

            # 1. Visitor deduplication check
            cursor.execute("SELECT Visitor_ID FROM VISITOR WHERE Phone = %s", (v_phone,))
            existing_visitor = cursor.fetchone()

            if existing_visitor:
                v_id = existing_visitor["Visitor_ID"]
            else:
                cursor.execute(
                    "INSERT INTO VISITOR (Name, Phone, ID_Type, ID_Number) VALUES (%s, %s, %s, %s)",
                    (v_name, v_phone, id_type, id_number)
                )
                v_id = cursor.lastrowid

            # 2. Vehicle registration
            v_veh_id = None
            if v_num:
                vehicle_columns = get_table_columns("VEHICLE")
                if "Visitor_ID" in vehicle_columns:
                    cursor.execute(
                        "INSERT INTO VEHICLE (Visitor_ID, Vehicle_Number, Vehicle_Type) VALUES (%s, %s, %s)",
                        (v_id, v_num, v_type)
                    )
                else:
                    cursor.execute(
                        "INSERT INTO VEHICLE (Vehicle_Number, Vehicle_Type) VALUES (%s, %s)",
                        (v_num, v_type)
                    )
                v_veh_id = cursor.lastrowid

            # 3. Insert Visit Record
            visit_columns = get_table_columns("VISIT_RECORD")
            insert_columns = [
                "Pass_Token", "Visitor_ID", "Resident_ID", "Guard_ID", "Vehicle_ID",
                "Entry_Time", "Purpose", "Gate_No"
            ]
            insert_values = [pass_token, v_id, r_id, g_id, v_veh_id, datetime.now(), purpose, gate_no]

            if "Parking_Slot" in visit_columns:
                insert_columns.append("Parking_Slot")
                insert_values.append(parking_slot)

            duration_column = "Expected_Duration_Hours" if "Expected_Duration_Hours" in visit_columns else "Expected_Duration" if "Expected_Duration" in visit_columns else None
            if duration_column:
                insert_columns.append(duration_column)
                insert_values.append(duration)

            insert_columns.append("Status")
            insert_values.append("Checked-In")

            placeholders = ", ".join(["%s"] * len(insert_values))
            insert_query = f"INSERT INTO VISIT_RECORD ({', '.join(insert_columns)}) VALUES ({placeholders})"
            cursor.execute(insert_query, tuple(insert_values))
            new_visit_id = cursor.lastrowid

            conn.commit()
            flash(f"Visitor '{v_name}' registered successfully! Pass {pass_token} generated.", "success")
            return redirect(url_for("gatepass", visit_id=new_visit_id))

        except Error as err:
            conn.rollback()
            flash(f"Transaction Aborted (Rollback Executed): {err}", "danger")
            return redirect(url_for("checkin"))
        finally:
            cursor.close()
            conn.close()

    # Retrieve all 50+ residents dynamically mapped
    conn = get_db()
    cursor = conn.cursor(dictionary=True)
    cursor.execute("""
        SELECT 
            r.Resident_ID, 
            r.Name, 
            COALESCE(f.Flat_Number, '101') AS Flat_Number, 
            COALESCE(b.Block_Name, 'Main') AS Block_Name 
        FROM RESIDENT r 
        LEFT JOIN FLAT f ON r.Flat_ID = f.Flat_ID 
        LEFT JOIN BLOCK b ON f.Block_ID = b.Block_ID
        ORDER BY r.Name ASC
    """)
    residents = cursor.fetchall()
    cursor.close()
    conn.close()
    return render_template("checkin.html", residents=residents)

# -------------------------------------------------------------
# DIGITAL ACCESS PASS & QR CODE
# -------------------------------------------------------------
@app.route("/pass/<int:visit_id>")
@login_required
def gatepass(visit_id):
    conn = get_db()
    cursor = conn.cursor(dictionary=True)

    visit_columns = get_table_columns("VISIT_RECORD")
    parking_slot_sql = "vr.Parking_Slot AS Parking_Slot" if "Parking_Slot" in visit_columns else "NULL AS Parking_Slot"
    duration_column = "Expected_Duration_Hours" if "Expected_Duration_Hours" in visit_columns else "Expected_Duration" if "Expected_Duration" in visit_columns else None
    expected_duration_sql = f"COALESCE(vr.{duration_column}, 2) AS Expected_Duration_Hours" if duration_column else "2 AS Expected_Duration_Hours"

    cursor.execute(
        f"""
            SELECT 
                vr.*, 
                v.Name AS Visitor_Name, v.Phone AS Visitor_Phone, v.ID_Type, v.ID_Number,
                r.Name AS Resident_Name, 
                COALESCE(f.Flat_Number, '101') AS Flat_Number, 
                COALESCE(b.Block_Name, 'Main') AS Block_Name,
                g.Name AS Guard_Name,
                veh.Vehicle_Number,
                {parking_slot_sql},
                {expected_duration_sql}
            FROM VISIT_RECORD vr
            JOIN VISITOR v ON vr.Visitor_ID = v.Visitor_ID
            JOIN RESIDENT r ON vr.Resident_ID = r.Resident_ID
            LEFT JOIN FLAT f ON r.Flat_ID = f.Flat_ID
            LEFT JOIN BLOCK b ON f.Block_ID = b.Block_ID
            JOIN SECURITY_GUARD g ON vr.Guard_ID = g.Guard_ID
            LEFT JOIN VEHICLE veh ON vr.Vehicle_ID = veh.Vehicle_ID
            WHERE vr.Visit_ID = %s
        """,
        (visit_id,),
    )
    record = cursor.fetchone()
    cursor.close()
    conn.close()

    if not record:
        flash("Pass record not found.", "danger")
        return redirect(url_for("index"))

    # Generate real QR Code base64 string
    qr = qrcode.QRCode(box_size=6, border=2)
    qr_payload = f"TG|{record.get('Pass_Token')}|{record['Flat_Number']}|{record['Visitor_Name']}"
    qr.add_data(qr_payload)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")

    buffer = io.BytesIO()
    img.save(buffer, format="PNG")
    qr_base64 = base64.b64encode(buffer.getvalue()).decode()

    return render_template("pass.html", pass_data=record, qr_code=qr_base64)

# -------------------------------------------------------------
# VISITOR CHECK-OUT
# -------------------------------------------------------------
@app.route("/checkout/<int:visit_id>")
@login_required
def checkout(visit_id):
    conn = get_db()
    cursor = conn.cursor()
    try:
        cursor.callproc("CheckOutVisitor", [visit_id])
        conn.commit()
        flash(f"Visitor #{visit_id} checkout timestamp recorded successfully.", "info")
    except Error as err:
        flash(f"Checkout Failed: {err}", "danger")
    finally:
        cursor.close()
        conn.close()
    return redirect(url_for("index"))

# -------------------------------------------------------------
# AUDIT & REPORTS
# -------------------------------------------------------------
@app.route("/reports")
@login_required
def report():
    conn = get_db()
    cursor = conn.cursor(dictionary=True)
    query = """
        SELECT 
            vr.Visit_ID,
            COALESCE(vr.Pass_Token, CONCAT('PASS-', vr.Visit_ID)) AS Pass_Token,
            v.Name AS Visitor_Name,
            v.Phone AS Visitor_Phone,
            r.Name AS Resident_Host,
            COALESCE(f.Flat_Number, '101') AS Flat_Number,
            COALESCE(b.Block_Name, 'Main') AS Block_Name,
            g.Name AS Guard_Name,
            COALESCE(veh.Vehicle_Number, 'No Vehicle') AS Vehicle_Number,
            vr.Entry_Time,
            vr.Exit_Time,
            vr.Purpose,
            vr.Status
        FROM VISIT_RECORD vr
        JOIN VISITOR v ON vr.Visitor_ID = v.Visitor_ID
        JOIN RESIDENT r ON vr.Resident_ID = r.Resident_ID
        LEFT JOIN FLAT f ON r.Flat_ID = f.Flat_ID
        LEFT JOIN BLOCK b ON f.Block_ID = b.Block_ID
        JOIN SECURITY_GUARD g ON vr.Guard_ID = g.Guard_ID
        LEFT JOIN VEHICLE veh ON vr.Vehicle_ID = veh.Vehicle_ID
        ORDER BY vr.Visit_ID DESC
    """
    cursor.execute(query)
    logs = cursor.fetchall()

    cursor.execute("SELECT Purpose, COUNT(*) AS count FROM VISIT_RECORD GROUP BY Purpose")
    purpose_data = cursor.fetchall()

    cursor.close()
    conn.close()
    return render_template("report.html", logs=logs, purpose_data=purpose_data)

@app.route("/er-diagram")
@login_required
def er_diagram():
    return render_template("er_diagram.html")

if __name__ == "__main__":
    app.run(debug=True, port=5000)