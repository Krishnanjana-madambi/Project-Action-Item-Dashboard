from flask import Flask, render_template, request, redirect, session, url_for, jsonify, send_file
import sqlite3
import pandas as pd
import io
from datetime import datetime, date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

app = Flask(__name__)
app.secret_key = "dlrr_secret_2026"
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(hours=8)

# ── helpers ────────────────────────────────────────────────────────────────────
def rows_to_dict(cursor):
    columns = [col[0] for col in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]

def row_to_dict(cursor, row):
    if row is None: return None
    return dict(zip([col[0] for col in cursor.description], row))

def clean_date(val):
    if val is None: return ""
    if hasattr(val, "strftime"): return val.strftime("%Y-%m-%d")
    s = str(val).strip().split(" ")[0].split("T")[0]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
        try: return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except: continue
    return s

def logged_in(*roles):
    role = session.get("role")
    if not role: return False
    if roles and role not in roles: return False
    return True

def api_ok(*roles):
    role = session.get("role")
    if not role:
        return False, (jsonify({"error": "Not logged in"}), 401)
    if roles and role not in roles:
        return False, (jsonify({"error": "Unauthorized"}), 403)
    return True, None

# ===== FIXED: Now allows 30 working days =====
def get_allowed_dates():
    out, d = [], date.today()
    while len(out) < 30:  # Changed from 3 to 30
        if d.weekday() < 5: out.append(d.isoformat())
        d += timedelta(days=1)
    return out

def get_week_number(date_str):
    try:
        d = datetime.strptime(date_str, '%Y-%m-%d')
        return d.isocalendar()[1]
    except:
        return 0

def time_to_minutes(time_str):
    """Convert time string like '8:00 AM' to minutes since midnight"""
    import re
    match = re.match(r'(\d+):(\d+)\s*(AM|PM)', time_str.strip())
    if not match:
        return 0
    hours = int(match[1])
    minutes = int(match[2])
    ampm = match[3]
    if ampm == 'PM' and hours != 12:
        hours += 12
    if ampm == 'AM' and hours == 12:
        hours = 0
    return hours * 60 + minutes

def check_time_overlap(time_slot1, time_slot2):
    """Check if two time slots overlap"""
    try:
        parts1 = time_slot1.split(' – ')
        parts2 = time_slot2.split(' – ')
        if len(parts1) != 2 or len(parts2) != 2:
            return False
        
        start1 = time_to_minutes(parts1[0])
        end1 = time_to_minutes(parts1[1])
        start2 = time_to_minutes(parts2[0])
        end2 = time_to_minutes(parts2[1])
        
        return start1 < end2 and end1 > start2
    except:
        return False

def create_notification(emp_id, booking_id, notification_type, message):
    try:
        conn = sqlite3.connect("database.db")
        c = conn.cursor()
        c.execute("""
            INSERT INTO notifications (emp_id, booking_id, type, message, is_read, created_at)
            VALUES (?, ?, ?, ?, 0, CURRENT_TIMESTAMP)
        """, (emp_id, booking_id, notification_type, message))
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        print(f"Error creating notification: {str(e)}")
        return False

# ── DB init ────────────────────────────────────────────────────────────────────
def init_db():
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.executescript("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            role TEXT UNIQUE NOT NULL, password TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS td_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT, move_date TEXT, td_place TEXT
        );
        CREATE TABLE IF NOT EXISTS rd_achievements (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_name TEXT, emp_id TEXT, designation TEXT, department TEXT, doj TEXT,
            patent_title TEXT, patent_appno TEXT, patent_filing TEXT, patent_grant TEXT,
            patent_collaborators TEXT, patent_abstract TEXT,
            ach_title TEXT, ach_date TEXT, ach_category TEXT, ach_authority TEXT, ach_desc TEXT,
            doc_degree TEXT, doc_university TEXT, doc_thesis TEXT, doc_supervisor TEXT,
            doc_year TEXT, doc_field TEXT,
            for_country TEXT, for_purpose TEXT, for_from TEXT, for_to TEXT,
            for_agency TEXT, for_approval TEXT,
            pass_number TEXT, pass_issue TEXT, pass_expiry TEXT, pass_place TEXT, pass_type TEXT,
            fam_spouse TEXT, fam_emergency TEXT, fam_relation TEXT, fam_children TEXT,
            train_title TEXT, train_type TEXT, train_by TEXT, train_from TEXT, train_to TEXT,
            train_cert TEXT, train_location TEXT,
            prom_prev TEXT, prom_new TEXT, prom_date TEXT, prom_from TEXT, prom_to TEXT, prom_ref TEXT,
            spec_primary TEXT, spec_secondary TEXT, spec_skills TEXT, spec_exp TEXT, spec_areas TEXT,
            award_title TEXT, award_org TEXT, award_date TEXT, award_category TEXT, award_desc TEXT,
            submitted_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS meeting_bookings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_name    TEXT NOT NULL,
            emp_id      TEXT NOT NULL,
            hall        TEXT NOT NULL,
            booking_date TEXT NOT NULL,
            time_slot   TEXT NOT NULL,
            purpose     TEXT NOT NULL,
            attendees   INTEGER DEFAULT 0,
            notes       TEXT DEFAULT '',
            status      TEXT DEFAULT 'pending',
            submitted_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            is_read     INTEGER DEFAULT 0,
            week_number INTEGER DEFAULT 0
        );
        CREATE TABLE IF NOT EXISTS notifications (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id TEXT NOT NULL,
            booking_id INTEGER NOT NULL,
            type TEXT NOT NULL,
            message TEXT NOT NULL,
            is_read INTEGER DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (booking_id) REFERENCES meeting_bookings(id)
        );
        CREATE TABLE IF NOT EXISTS project_tasks (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            project      TEXT NOT NULL,
            sn           TEXT DEFAULT '',
            action_item  TEXT NOT NULL,
            pdc          TEXT DEFAULT '',
            assigned_date TEXT DEFAULT '',
            assignee     TEXT DEFAULT '',
            progress     REAL DEFAULT 0,
            status       TEXT DEFAULT 'Not Started',
            created_at   TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at   TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS contract_employees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_name TEXT NOT NULL,
            emp_id TEXT UNIQUE NOT NULL,
            designation TEXT DEFAULT '',
            department TEXT DEFAULT '',
            joining_date TEXT DEFAULT '',
            contract_end_date TEXT DEFAULT '',
            status TEXT DEFAULT 'Present',
            notes TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    
    c.execute("SELECT COUNT(*) FROM users")
    if c.fetchone()[0] == 0:
        c.executemany("INSERT INTO users (role, password) VALUES (?, ?)", [
            ("Admin",        "admin123"),
            ("Employee",     "emp123"),
            ("Division Head","div123"),
            ("GD",           "gd123"),
        ])
    
    # Add missing columns to meeting_bookings if they don't exist
    c.execute("PRAGMA table_info(meeting_bookings)")
    columns = [column[1] for column in c.fetchall()]
    if 'week_number' not in columns:
        c.execute("ALTER TABLE meeting_bookings ADD COLUMN week_number INTEGER DEFAULT 0")
    if 'is_read' not in columns:
        c.execute("ALTER TABLE meeting_bookings ADD COLUMN is_read INTEGER DEFAULT 0")
    
    conn.commit()
    conn.close()

def get_correct_status(progress, pdc_str):
    """Calculate status based on progress and PDC date"""
    p = float(progress) if progress else 0
    
    if p == 100:
        return 'Completed'
    if p == 0:
        return 'Not Started'
    if p > 0 and p < 100:
        if pdc_str and pdc_str != '':
            try:
                pdc = datetime.strptime(pdc_str, '%Y-%m-%d').date()
                today = date.today()
                if pdc < today:
                    return 'Delayed'
            except:
                pass
        return 'Ongoing'
    return 'Not Started'

# ══════════════════════════════════════════════════════════════════════════════
#  AUTH
# ══════════════════════════════════════════════════════════════════════════════
@app.route("/")
def home(): 
    return render_template("login.html")

@app.route("/login", methods=["POST"])
def login():
    role = request.form.get("role","").strip()
    pwd  = request.form.get("password","").strip()
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT * FROM users WHERE role=? AND password=?", (role, pwd))
    user = c.fetchone()
    conn.close()
    
    if user:
        session.permanent = True
        session["role"] = role
        if role == "Admin":
            return redirect(url_for("admin_dashboard"))
        elif role == "Employee":
            return redirect(url_for("employee_dashboard"))
        elif role == "GD":
            return redirect(url_for("gd_dashboard"))
        elif role == "Division Head":
            return redirect(url_for("division_dashboard"))
    
    return render_template("login.html", error="Invalid Role or Password")

@app.route("/logout")
def logout(): 
    session.clear()
    return redirect("/")

# ══════════════════════════════════════════════════════════════════════════════
#  DASHBOARDS
# ══════════════════════════════════════════════════════════════════════════════
@app.route("/admin")
def admin_dashboard():
    if not logged_in("Admin"): 
        return redirect("/")
    return render_template("dashboard_admin.html", role="Admin")

@app.route("/employee")
def employee_dashboard():
    if not logged_in("Employee"): 
        return redirect("/")
    return render_template("dashboard_employee.html", role="Employee")

@app.route("/gd")
def gd_dashboard():
    if not logged_in("GD"): 
        return redirect("/")
    return render_template("dashboard_gd.html", role="GD")

@app.route("/division")
def division_dashboard():
    if not logged_in("Division Head"): 
        return redirect("/")
    return render_template("dashboard_division.html", role="Division Head")

# ══════════════════════════════════════════════════════════════════════════════
#  TD ROUTES
# ══════════════════════════════════════════════════════════════════════════════
@app.route("/td_employee")
def td_employee():
    if not logged_in("Employee"): return redirect("/")
    return render_template("td_employee.html")

@app.route("/td_admin")
def td_admin():
    if not logged_in("Admin"): return redirect("/")
    return render_template("td_admin.html")

@app.route("/td_gd")
def td_gd():
    if not logged_in("GD"): return redirect("/")
    return render_template("td_gd.html")

@app.route("/upload_excel", methods=["POST"])
def upload_excel():
    ok, err = api_ok("Employee","Admin")
    if not ok: return err
    
    file = next((request.files[k] for k in request.files if request.files[k].filename), None)
    if not file: return jsonify({"error":"No file"}), 400
    
    try: 
        df = pd.read_excel(io.BytesIO(file.read()), dtype=str)
    except Exception as e: 
        return jsonify({"error":str(e)}), 400
    
    df.columns = [c.strip() for c in df.columns]
    col = {c.lower():c for c in df.columns}
    req = {k: col.get(k) for k in ("name","move date","td place")}
    miss = [k for k,v in req.items() if v is None]
    if miss: 
        return jsonify({"error":f"Missing columns: {miss}"}), 400
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    ins = []
    
    for _, row in df.iterrows():
        n = str(row[req["name"]]).strip()
        d = clean_date(row[req["move date"]])
        p = str(row[req["td place"]]).strip()
        if not n or n.lower() in ("nan","none","") or not d or not p: 
            continue
        c.execute("INSERT INTO td_records (name,move_date,td_place) VALUES (?,?,?)", (n,d,p))
        ins.append({"id":c.lastrowid,"name":n,"move_date":d,"td_place":p})
    
    conn.commit()
    conn.close()
    return jsonify({"success":True,"inserted":len(ins),"rows":ins}), 200

@app.route("/add_manual", methods=["POST"])
def add_manual():
    ok, err = api_ok("Employee","Admin")
    if not ok: return err
    
    d = request.get_json() if request.is_json else request.form
    n = (d.get("name") or "").strip()
    dt = clean_date(d.get("move_date",""))
    p = (d.get("td_place") or "").strip()
    
    if not n or not dt or not p: 
        return jsonify({"error":"All fields required"}), 400
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("INSERT INTO td_records (name,move_date,td_place) VALUES (?,?,?)", (n,dt,p))
    nid = c.lastrowid
    conn.commit()
    conn.close()
    
    return jsonify({"success":True,"row":{"id":nid,"name":n,"move_date":dt,"td_place":p}}), 200

@app.route("/get_data")
def get_data():
    ok, err = api_ok("Employee","Admin","GD")
    if not ok: return err
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT id,name,move_date,td_place FROM td_records ORDER BY id DESC")
    rows = c.fetchall()
    conn.close()
    
    return jsonify([{"id":r[0],"name":r[1],"move_date":r[2],"td_place":r[3]} for r in rows])

@app.route("/get_td_count")
def get_td_count():
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM td_records")
    count = c.fetchone()[0]
    conn.close()
    return jsonify({"count": count})

@app.route("/edit/<int:id>", methods=["POST"])
def edit(id):
    ok, err = api_ok("Admin")
    if not ok: return err
    
    d = request.get_json() if request.is_json else request.form
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("UPDATE td_records SET name=?,move_date=?,td_place=? WHERE id=?",
              ((d.get("name") or "").strip(), clean_date(d.get("move_date","")), 
               (d.get("td_place") or "").strip(), id))
    conn.commit()
    conn.close()
    return jsonify({"success":True}), 200

@app.route("/delete/<int:id>", methods=["POST"])
def delete(id):
    ok, err = api_ok("Admin")
    if not ok: return err
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("DELETE FROM td_records WHERE id=?", (id,))
    conn.commit()
    conn.close()
    return jsonify({"success":True}), 200

# ══════════════════════════════════════════════════════════════════════════════
#  R&D ROUTES
# ══════════════════════════════════════════════════════════════════════════════
@app.route("/rd_employee")
def rd_employee():
    if not logged_in("Employee"): return redirect("/")
    return render_template("rd_employee.html")

@app.route("/rd_submit", methods=["POST"])
def rd_submit():
    if not logged_in("Employee"): return redirect("/")
    
    d = request.form
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    
    c.execute("""INSERT INTO rd_achievements (
        emp_name,emp_id,designation,department,doj,
        patent_title,patent_appno,patent_filing,patent_grant,patent_collaborators,patent_abstract,
        ach_title,ach_date,ach_category,ach_authority,ach_desc,
        doc_degree,doc_university,doc_thesis,doc_supervisor,doc_year,doc_field,
        for_country,for_purpose,for_from,for_to,for_agency,for_approval,
        pass_number,pass_issue,pass_expiry,pass_place,pass_type,
        fam_spouse,fam_emergency,fam_relation,fam_children,
        train_title,train_type,train_by,train_from,train_to,train_cert,train_location,
        prom_prev,prom_new,prom_date,prom_from,prom_to,prom_ref,
        spec_primary,spec_secondary,spec_skills,spec_exp,spec_areas,
        award_title,award_org,award_date,award_category,award_desc
    ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
    (d.get("emp_name"),d.get("emp_id"),d.get("designation"),d.get("department"),d.get("doj"),
     d.get("patent_title"),d.get("patent_appno"),d.get("patent_filing"),d.get("patent_grant"),
     d.get("patent_collaborators"),d.get("patent_abstract"),
     d.get("ach_title"),d.get("ach_date"),d.get("ach_category"),d.get("ach_authority"),d.get("ach_desc"),
     d.get("doc_degree"),d.get("doc_university"),d.get("doc_thesis"),d.get("doc_supervisor"),
     d.get("doc_year"),d.get("doc_field"),
     d.get("for_country"),d.get("for_purpose"),d.get("for_from"),d.get("for_to"),
     d.get("for_agency"),d.get("for_approval"),
     d.get("pass_number"),d.get("pass_issue"),d.get("pass_expiry"),d.get("pass_place"),d.get("pass_type"),
     d.get("fam_spouse"),d.get("fam_emergency"),d.get("fam_relation"),d.get("fam_children"),
     d.get("train_title"),d.get("train_type"),d.get("train_by"),d.get("train_from"),d.get("train_to"),
     d.get("train_cert"),d.get("train_location"),
     d.get("prom_prev"),d.get("prom_new"),d.get("prom_date"),d.get("prom_from"),d.get("prom_to"),d.get("prom_ref"),
     d.get("spec_primary"),d.get("spec_secondary"),d.get("spec_skills"),d.get("spec_exp"),d.get("spec_areas"),
     d.get("award_title"),d.get("award_org"),d.get("award_date"),d.get("award_category"),d.get("award_desc")))
    
    conn.commit()
    conn.close()
    return redirect(url_for("employee_dashboard"))

@app.route("/rd_admin")
def rd_admin():
    if not logged_in("Admin"): return redirect("/")
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT * FROM rd_achievements ORDER BY submitted_at DESC")
    records = rows_to_dict(c)
    conn.close()
    
    return render_template("rd_admin.html", records=records)

@app.route("/rd_edit/<int:id>", methods=["GET","POST"])
def rd_edit(id):
    if not logged_in("Admin"): return redirect("/")
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    
    if request.method == "POST":
        d = request.form
        c.execute("""UPDATE rd_achievements SET 
            emp_name=?,emp_id=?,designation=?,department=?,doj=?,
            patent_title=?,patent_appno=?,patent_filing=?,patent_grant=?,patent_collaborators=?,patent_abstract=?,
            ach_title=?,ach_date=?,ach_category=?,ach_authority=?,ach_desc=?,
            doc_degree=?,doc_university=?,doc_thesis=?,doc_supervisor=?,doc_year=?,doc_field=?,
            for_country=?,for_purpose=?,for_from=?,for_to=?,for_agency=?,for_approval=?,
            pass_number=?,pass_issue=?,pass_expiry=?,pass_place=?,pass_type=?,
            fam_spouse=?,fam_emergency=?,fam_relation=?,fam_children=?,
            train_title=?,train_type=?,train_by=?,train_from=?,train_to=?,train_cert=?,train_location=?,
            prom_prev=?,prom_new=?,prom_date=?,prom_from=?,prom_to=?,prom_ref=?,
            spec_primary=?,spec_secondary=?,spec_skills=?,spec_exp=?,spec_areas=?,
            award_title=?,award_org=?,award_date=?,award_category=?,award_desc=?
            WHERE id=?""",
        (d.get("emp_name"),d.get("emp_id"),d.get("designation"),d.get("department"),d.get("doj"),
         d.get("patent_title"),d.get("patent_appno"),d.get("patent_filing"),d.get("patent_grant"),
         d.get("patent_collaborators"),d.get("patent_abstract"),
         d.get("ach_title"),d.get("ach_date"),d.get("ach_category"),d.get("ach_authority"),d.get("ach_desc"),
         d.get("doc_degree"),d.get("doc_university"),d.get("doc_thesis"),d.get("doc_supervisor"),
         d.get("doc_year"),d.get("doc_field"),
         d.get("for_country"),d.get("for_purpose"),d.get("for_from"),d.get("for_to"),
         d.get("for_agency"),d.get("for_approval"),
         d.get("pass_number"),d.get("pass_issue"),d.get("pass_expiry"),d.get("pass_place"),d.get("pass_type"),
         d.get("fam_spouse"),d.get("fam_emergency"),d.get("fam_relation"),d.get("fam_children"),
         d.get("train_title"),d.get("train_type"),d.get("train_by"),d.get("train_from"),d.get("train_to"),
         d.get("train_cert"),d.get("train_location"),
         d.get("prom_prev"),d.get("prom_new"),d.get("prom_date"),d.get("prom_from"),d.get("prom_to"),d.get("prom_ref"),
         d.get("spec_primary"),d.get("spec_secondary"),d.get("spec_skills"),d.get("spec_exp"),d.get("spec_areas"),
         d.get("award_title"),d.get("award_org"),d.get("award_date"),d.get("award_category"),d.get("award_desc"), id))
        conn.commit()
        conn.close()
        return redirect(url_for("rd_admin"))
    
    c.execute("SELECT * FROM rd_achievements WHERE id=?", (id,))
    record = row_to_dict(c, c.fetchone())
    conn.close()
    return render_template("rd_edit_admin.html", record=record)

@app.route("/rd_delete/<int:id>")
def rd_delete(id):
    if not logged_in("Admin"): return redirect("/")
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("DELETE FROM rd_achievements WHERE id=?", (id,))
    conn.commit()
    conn.close()
    return redirect(url_for("rd_admin"))

@app.route("/rd_gd")
def rd_gd():
    if not logged_in("GD"): return redirect("/")
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT * FROM rd_achievements ORDER BY submitted_at DESC")
    records = rows_to_dict(c)
    conn.close()
    
    return render_template("rd_gd.html", records=records)

# ══════════════════════════════════════════════════════════════════════════════
#  MEETING HALL ROUTES
# ══════════════════════════════════════════════════════════════════════════════
@app.route("/meeting_employee")
def meeting_employee():
    if not logged_in("Employee"): return redirect("/")
    return render_template("employee-meeting.html")

@app.route("/meeting_admin")
def meeting_admin():
    if not logged_in("Admin"): return redirect("/")
    return render_template("admin-meeting.html")

@app.route("/meeting_division")
def meeting_division():
    if not logged_in("Division Head"): return redirect("/")
    return render_template("division-head-meeting.html")

@app.route("/meeting_gd")
def meeting_gd():
    if not logged_in("GD"): return redirect("/")
    return render_template("gd-meeting.html")

@app.route("/meeting/book", methods=["POST"])
def meeting_book():
    d = request.get_json() if request.is_json else request.form
    
    emp_name = (d.get("emp_name") or "").strip()
    emp_id = (d.get("emp_id") or "").strip()
    hall = (d.get("hall") or "").strip()
    booking_date = (d.get("booking_date") or "").strip()
    time_slot = (d.get("time_slot") or "").strip()
    purpose = (d.get("purpose") or "").strip()
    attendees = int(d.get("attendees") or 0)
    notes = (d.get("notes") or "").strip()
    
    if not all([emp_name, emp_id, hall, booking_date, time_slot, purpose]):
        return jsonify({"error": "All required fields must be filled"}), 400
    
    allowed_dates = get_allowed_dates()
    if booking_date not in allowed_dates:
        return jsonify({"error": f"Date must be within next 30 working days"}), 400
    
    # Accept full hall names (6 halls)
    HALLS = ['A³ MDTC Conference Hall', 'D-LRR Conference Hall', 'Visualization Centre',
             'G-04 Conference Hall', 'D-LRR Internet PC Hall', 'Annexe']
    if hall not in HALLS:
        return jsonify({"error": "Invalid hall"}), 400
    
    if not emp_id.isdigit() or len(emp_id) != 4:
        return jsonify({"error": "Employee ID must be exactly 4 digits"}), 400
    
    week_number = get_week_number(booking_date)
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    
    # CHECK FOR TIME SLOT OVERLAP with existing APPROVED or PENDING bookings
    c.execute("""
        SELECT id, time_slot, status
        FROM meeting_bookings
        WHERE hall=? AND booking_date=? AND status IN ('pending', 'approved')
    """, (hall, booking_date))
    
    existing_bookings = c.fetchall()
    
    for existing in existing_bookings:
        existing_time_slot = existing[1]
        if check_time_overlap(time_slot, existing_time_slot):
            conn.close()
            return jsonify({"error": f"This time slot overlaps with an existing booking ({existing_time_slot}). Please choose a different time."}), 409
    
    c.execute("""
        INSERT INTO meeting_bookings (emp_name, emp_id, hall, booking_date, time_slot, purpose, attendees, notes, is_read, week_number, status)
        VALUES (?,?,?,?,?,?,?,?,0,?, 'pending')
    """, (emp_name, emp_id, hall, booking_date, time_slot, purpose, attendees, notes, week_number))
    
    new_id = c.lastrowid
    conn.commit()
    conn.close()
    
    return jsonify({
        "success": True,
        "id": new_id,
        "status": "pending",
        "message": "Booking request sent for approval",
        "week_number": week_number
    }), 200

@app.route("/meeting/slots")
def meeting_slots():
    booking_date = request.args.get("date","")
    if not booking_date:
        return jsonify({"date":"","bookings":[]}), 200
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT id,emp_name,emp_id,hall,time_slot,purpose,attendees,status FROM meeting_bookings WHERE booking_date=?", (booking_date,))
    rows = rows_to_dict(c)
    conn.close()
    
    return jsonify({"date": booking_date, "bookings": rows}), 200

@app.route("/meeting/my_bookings")
def meeting_my_bookings():
    emp_id = request.args.get("emp_id","")
    filter_date = request.args.get("date", "")
    
    if not emp_id: return jsonify([]), 200
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    
    if filter_date:
        c.execute("""
            SELECT id, hall, booking_date, time_slot, purpose, attendees, status, submitted_at, week_number, notes
            FROM meeting_bookings
            WHERE emp_id=? AND booking_date=?
            ORDER BY booking_date DESC, time_slot ASC
        """, (emp_id, filter_date))
    else:
        c.execute("""
            SELECT id, hall, booking_date, time_slot, purpose, attendees, status, submitted_at, week_number, notes
            FROM meeting_bookings
            WHERE emp_id=?
            ORDER BY booking_date DESC, time_slot ASC
        """, (emp_id,))
    
    rows = rows_to_dict(c)
    conn.close()
    return jsonify(rows), 200

@app.route("/meeting/pending")
def meeting_pending():
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT * FROM meeting_bookings WHERE status='pending' ORDER BY submitted_at ASC")
    rows = rows_to_dict(c)
    conn.close()
    
    return jsonify(rows), 200

@app.route("/meeting/all")
def meeting_all():
    status = request.args.get("status","")
    hall = request.args.get("hall","")
    from_d = request.args.get("from","")
    to_d = request.args.get("to","")
    
    query = "SELECT * FROM meeting_bookings WHERE 1=1"
    params = []
    
    if status: 
        query += " AND status=?"
        params.append(status)
    if hall: 
        query += " AND hall=?"
        params.append(hall)
    if from_d: 
        query += " AND booking_date>=?"
        params.append(from_d)
    if to_d: 
        query += " AND booking_date<=?"
        params.append(to_d)
    
    query += " ORDER BY submitted_at DESC"
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute(query, params)
    rows = rows_to_dict(c)
    conn.close()
    
    return jsonify(rows), 200

@app.route("/meeting/stats")
def meeting_stats():
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT status,COUNT(*) FROM meeting_bookings GROUP BY status")
    data = {row[0]:row[1] for row in c.fetchall()}
    c.execute("SELECT COUNT(*) FROM meeting_bookings")
    total = c.fetchone()[0]
    conn.close()
    
    return jsonify({"total":total,"pending":data.get("pending",0),
                    "approved":data.get("approved",0),"rejected":data.get("rejected",0)}), 200

@app.route("/meeting/approve/<int:id>", methods=["POST"])
def meeting_approve(id):
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT emp_id, emp_name, hall, booking_date, time_slot FROM meeting_bookings WHERE id=?", (id,))
    booking = c.fetchone()
    
    if booking:
        emp_id, emp_name, hall, booking_date, time_slot = booking
        c.execute("UPDATE meeting_bookings SET status='approved', is_read=1 WHERE id=?", (id,))
        conn.commit()
        message = f"✅ Your booking for {hall} on {booking_date} at {time_slot} has been APPROVED."
        create_notification(emp_id, id, "approved", message)
    
    conn.close()
    return jsonify({"success":True, "id":id, "status":"approved"}), 200

@app.route("/meeting/reject/<int:id>", methods=["POST"])
def meeting_reject(id):
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT emp_id, emp_name, hall, booking_date, time_slot FROM meeting_bookings WHERE id=?", (id,))
    booking = c.fetchone()
    
    if booking:
        emp_id, emp_name, hall, booking_date, time_slot = booking
        c.execute("UPDATE meeting_bookings SET status='rejected', is_read=1 WHERE id=?", (id,))
        conn.commit()
        message = f"❌ Your booking for {hall} on {booking_date} at {time_slot} has been REJECTED."
        create_notification(emp_id, id, "rejected", message)
    
    conn.close()
    return jsonify({"success":True, "id":id, "status":"rejected"}), 200

@app.route("/meeting/edit/<int:id>", methods=["POST"])
def meeting_edit(id):
    d = request.get_json() if request.is_json else request.form
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("""UPDATE meeting_bookings SET 
                emp_name=?,emp_id=?,hall=?,booking_date=?,time_slot=?,
                purpose=?,attendees=?,notes=?,status=?, week_number=? 
                WHERE id=?""",
              (d.get("emp_name",""), d.get("emp_id",""), d.get("hall",""),
               d.get("booking_date",""), d.get("time_slot",""),
               d.get("purpose",""), int(d.get("attendees") or 0),
               d.get("notes",""), d.get("status","pending"),
               get_week_number(d.get("booking_date","")), id))
    conn.commit()
    conn.close()
    return jsonify({"success":True}), 200

@app.route("/meeting/delete/<int:id>", methods=["POST"])
def meeting_delete(id):
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("DELETE FROM notifications WHERE booking_id=?", (id,))
    c.execute("DELETE FROM meeting_bookings WHERE id=?", (id,))
    conn.commit()
    conn.close()
    return jsonify({"success":True}), 200

@app.route("/meeting/unread_count")
def unread_count():
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM meeting_bookings WHERE is_read=0 AND status='pending'")
    unread = c.fetchone()[0]
    conn.close()
    return jsonify({"unread": unread}), 200

@app.route("/meeting/mark_all_read", methods=["POST"])
def mark_all_read():
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("UPDATE meeting_bookings SET is_read=1 WHERE status='pending'")
    conn.commit()
    conn.close()
    return jsonify({"success": True}), 200

@app.route("/meeting/export_excel")
def export_excel():
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT * FROM meeting_bookings ORDER BY submitted_at DESC")
    rows = rows_to_dict(c)
    conn.close()
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "All Meeting Bookings"
    
    headers = ['ID', 'Employee Name', 'Employee ID', 'Hall', 'Booking Date', 'Time Slot',
               'Purpose', 'Attendees', 'Notes', 'Status', 'Submitted At']
    
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
    
    for row_idx, booking in enumerate(rows, 2):
        ws.cell(row=row_idx, column=1, value=booking['id'])
        ws.cell(row=row_idx, column=2, value=booking['emp_name'])
        ws.cell(row=row_idx, column=3, value=booking['emp_id'])
        ws.cell(row=row_idx, column=4, value=booking['hall'])
        ws.cell(row=row_idx, column=5, value=booking['booking_date'])
        ws.cell(row=row_idx, column=6, value=booking['time_slot'])
        ws.cell(row=row_idx, column=7, value=booking['purpose'])
        ws.cell(row=row_idx, column=8, value=booking['attendees'])
        ws.cell(row=row_idx, column=9, value=booking.get('notes', ''))
        ws.cell(row=row_idx, column=10, value=booking['status'].upper())
        ws.cell(row=row_idx, column=11, value=booking['submitted_at'])
    
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[column_letter].width = min(max_length + 2, 50)
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return send_file(
        output,
        as_attachment=True,
        download_name=f"all_meeting_bookings_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route("/meeting/notifications")
def get_notifications():
    emp_id = request.args.get("emp_id", "")
    if not emp_id:
        return jsonify({"notifications": []}), 200
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("""
        SELECT id, booking_id, type, message, is_read, created_at
        FROM notifications
        WHERE emp_id = ?
        ORDER BY created_at DESC
        LIMIT 50
    """, (emp_id,))
    
    notifications = []
    for row in c.fetchall():
        notifications.append({
            "id": row[0],
            "booking_id": row[1],
            "type": row[2],
            "message": row[3],
            "is_read": bool(row[4]),
            "created_at": row[5]
        })
    conn.close()
    return jsonify({"notifications": notifications}), 200

@app.route("/meeting/notifications/unread_count")
def get_unread_notification_count():
    emp_id = request.args.get("emp_id", "")
    if not emp_id:
        return jsonify({"unread_count": 0}), 200
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM notifications WHERE emp_id = ? AND is_read = 0", (emp_id,))
    count = c.fetchone()[0]
    conn.close()
    return jsonify({"unread_count": count}), 200

@app.route("/meeting/notifications/mark_read/<int:notification_id>", methods=["POST"])
def mark_notification_read(notification_id):
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("UPDATE notifications SET is_read = 1 WHERE id = ?", (notification_id,))
    conn.commit()
    conn.close()
    return jsonify({"success": True}), 200

@app.route("/meeting/notifications/mark_all_read", methods=["POST"])
def mark_all_notifications_read():
    emp_id = request.args.get("emp_id", "")
    if not emp_id:
        return jsonify({"error": "Employee ID required"}), 400
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("UPDATE notifications SET is_read = 1 WHERE emp_id = ?", (emp_id,))
    conn.commit()
    conn.close()
    return jsonify({"success": True}), 200

@app.route("/meeting/notification_booking/<int:booking_id>")
def get_notification_booking(booking_id):
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("""
        SELECT id, hall, booking_date, time_slot, purpose, attendees, status, submitted_at, notes
        FROM meeting_bookings
        WHERE id = ?
    """, (booking_id,))
    row = c.fetchone()
    conn.close()
    
    if row:
        return jsonify({
            "id": row[0],
            "hall": row[1],
            "booking_date": row[2],
            "time_slot": row[3],
            "purpose": row[4],
            "attendees": row[5],
            "status": row[6],
            "submitted_at": row[7],
            "notes": row[8] or ""
        }), 200
    return jsonify({"error": "Booking not found"}), 404

@app.route("/meeting/export_employee_week_excel")
def export_employee_week_excel():
    """Export employee's weekly bookings as Excel"""
    emp_id = request.args.get("emp_id", "")
    week_num = request.args.get("week", "")
    
    if not emp_id:
        return jsonify({"error": "Employee ID required"}), 400
    if not week_num:
        return jsonify({"error": "Week number required"}), 400
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("""
        SELECT * FROM meeting_bookings
        WHERE emp_id=? AND week_number=?
        ORDER BY booking_date DESC, time_slot ASC
    """, (emp_id, week_num))
    rows = rows_to_dict(c)
    conn.close()
    
    if not rows:
        return jsonify({"error": f"No bookings found for Week {week_num}"}), 404
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Week_{week_num}_Bookings"
    
    headers = ['ID', 'Hall', 'Booking Date', 'Time Slot', 'Purpose', 'Attendees', 'Status', 'Notes', 'Submitted At']
    
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
    
    for row_idx, booking in enumerate(rows, 2):
        ws.cell(row=row_idx, column=1, value=booking['id'])
        ws.cell(row=row_idx, column=2, value=booking['hall'])
        ws.cell(row=row_idx, column=3, value=booking['booking_date'])
        ws.cell(row=row_idx, column=4, value=booking['time_slot'])
        ws.cell(row=row_idx, column=5, value=booking['purpose'])
        ws.cell(row=row_idx, column=6, value=booking['attendees'])
        ws.cell(row=row_idx, column=7, value=booking['status'].upper())
        ws.cell(row=row_idx, column=8, value=booking.get('notes', ''))
        ws.cell(row=row_idx, column=9, value=booking['submitted_at'])
    
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[column_letter].width = min(max_length + 2, 50)
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return send_file(
        output,
        as_attachment=True,
        download_name=f"week_{week_num}_bookings_{emp_id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

# ══════════════════════════════════════════════════════════════════════════════
#  PROJECT STATUS ROUTES
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/project_employee")
def project_employee():
    if not logged_in("Employee"): 
        return redirect("/")
    return render_template("project_employee.html")

@app.route("/project_admin")
def project_admin():
    if not logged_in("Admin"): 
        return redirect("/")
    return render_template("project_admin.html")

@app.route("/project_gd")
def project_gd():
    if not logged_in("GD"): 
        return redirect("/")
    return render_template("project_gd.html")

@app.route("/project/all")
def project_all():
    """Get all project tasks from database"""
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT * FROM project_tasks ORDER BY project, id ASC")
    rows = rows_to_dict(c)
    conn.close()
    return jsonify(rows), 200

@app.route("/project/save", methods=["POST"])
def project_save():
    """Save project tasks to database (replaces all tasks for a project)"""
    try:
        data = request.get_json()
        if not data:
            return jsonify({"error": "No data provided"}), 400
        
        project = (data.get("project") or "").strip()
        tasks = data.get("tasks", [])
        
        if not project:
            return jsonify({"error": "Project name required"}), 400
        
        conn = sqlite3.connect("database.db")
        c = conn.cursor()
        
        c.execute("BEGIN TRANSACTION")
        
        # Delete all existing tasks for this project
        c.execute("DELETE FROM project_tasks WHERE project=?", (project,))
        
        # Insert new tasks
        inserted = 0
        for task in tasks:
            progress = float(task.get("progress", 0))
            pdc = task.get("pdc", "")
            status = get_correct_status(progress, pdc)
            
            c.execute("""INSERT INTO project_tasks 
                         (project, sn, action_item, pdc, assigned_date, assignee, progress, status)
                         VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                      (project,
                       str(task.get("sn", "")),
                       str(task.get("action_item", "")),
                       str(task.get("pdc", "")),
                       str(task.get("assigned_date", "")),
                       str(task.get("assignee", "")),
                       progress,
                       status))
            inserted += 1
        
        conn.commit()
        conn.close()
        
        return jsonify({"success": True, "saved": inserted}), 200
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

@app.route("/project/edit/<int:id>", methods=["POST"])
def project_edit(id):
    """Edit a single task"""
    try:
        data = request.get_json() if request.is_json else request.form
        
        progress = float(data.get("progress", 0))
        pdc = data.get("pdc", "")
        status = get_correct_status(progress, pdc)
        
        conn = sqlite3.connect("database.db")
        c = conn.cursor()
        c.execute("""UPDATE project_tasks
                     SET sn=?, action_item=?, pdc=?, assigned_date=?, assignee=?, 
                         progress=?, status=?, updated_at=CURRENT_TIMESTAMP
                     WHERE id=?""",
                  (str(data.get("sn", "")),
                   str(data.get("action_item", "")),
                   str(data.get("pdc", "")),
                   str(data.get("assigned_date", "")),
                   str(data.get("assignee", "")),
                   progress,
                   status,
                   id))
        conn.commit()
        conn.close()
        
        return jsonify({"success": True}), 200
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/project/delete/<int:id>", methods=["POST"])
def project_delete(id):
    """Delete a single task"""
    try:
        conn = sqlite3.connect("database.db")
        c = conn.cursor()
        c.execute("DELETE FROM project_tasks WHERE id=?", (id,))
        conn.commit()
        conn.close()
        return jsonify({"success": True}), 200
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/project/import", methods=["POST"])
def project_import():
    """Import tasks from Excel file for a specific project"""
    try:
        project = request.form.get("project", "").strip()
        file = request.files.get("file")
        
        if not project or not file:
            return jsonify({"error": "Project name and file required"}), 400
        
        df = pd.read_excel(io.BytesIO(file.read()))
        
        tasks = []
        for _, row in df.iterrows():
            sn = str(row.get('S/N', row.get('SN', ''))).strip()
            action_item = str(row.get('Action Item', row.get('ActionItem', ''))).strip()
            pdc = clean_date(row.get('PDC', ''))
            assigned_date = clean_date(row.get('Assigned Date', row.get('AssignedDate', '')))
            assignee = str(row.get('Assignee', '')).strip()
            progress = float(str(row.get('Progress (%)', row.get('Progress', 0))).replace('%', ''))
            
            if action_item and assignee:
                status = get_correct_status(progress, pdc)
                tasks.append({
                    'sn': sn,
                    'action_item': action_item,
                    'pdc': pdc,
                    'assigned_date': assigned_date,
                    'assignee': assignee,
                    'progress': progress,
                    'status': status
                })
        
        if not tasks:
            return jsonify({"error": "No valid tasks found in Excel"}), 400
        
        conn = sqlite3.connect("database.db")
        c = conn.cursor()
        
        c.execute("BEGIN TRANSACTION")
        c.execute("DELETE FROM project_tasks WHERE project=?", (project,))
        
        for task in tasks:
            c.execute("""INSERT INTO project_tasks 
                         (project, sn, action_item, pdc, assigned_date, assignee, progress, status)
                         VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                      (project, task['sn'], task['action_item'], task['pdc'],
                       task['assigned_date'], task['assignee'], task['progress'], task['status']))
        
        conn.commit()
        conn.close()
        
        return jsonify({"success": True, "imported": len(tasks)}), 200
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

@app.route("/api/td/dashboard-count")
def td_dashboard_count():
    """Get TD count for dashboard display"""
    if not logged_in():
        return jsonify({"error": "Unauthorized"}), 403
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM td_records")
    count = c.fetchone()[0]
    conn.close()
    
    return jsonify({
        "count": count,
        "timestamp": datetime.now().isoformat()
    })

# ══════════════════════════════════════════════════════════════════════════════

# ============================================================
# MEETING HALL API ENDPOINTS FOR DASHBOARDS
# ============================================================

@app.route("/api/meeting/today-status")
def api_meeting_today_status():
    """Get today's meeting hall status for dashboards"""
    if not logged_in():
        return jsonify({"error": "Unauthorized"}), 403
    
    today = date.today().isoformat()
    time_slots = ["8:30 – 10:30", "10:30 – 12:30", "1:30 – 3:30", "3:30 – 5:30"]
    HALLS = ['A³ MDTC Conference Hall', 'D-LRR Conference Hall', 'Visualization Centre',
             'G-04 Conference Hall', 'D-LRR Internet PC Hall', 'Annexe']
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    
    result = {
        "date": today,
        "halls": {}
    }
    
    for hall in HALLS:
        c.execute("""
            SELECT time_slot, status, emp_name 
            FROM meeting_bookings 
            WHERE hall=? AND booking_date=? AND status='approved'
        """, (hall, today))
        booked_slots = c.fetchall()
        
        result["halls"][hall] = {
            "booked": len(booked_slots),
            "free": len(time_slots) - len(booked_slots)
        }
    
    conn.close()
    return jsonify(result)

@app.route("/api/meeting/today-count")
def api_meeting_today_count():
    """Get count of approved meetings for today"""
    if not logged_in():
        return jsonify({"error": "Unauthorized"}), 403
    
    today = date.today().isoformat()
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("""
        SELECT COUNT(*) FROM meeting_bookings 
        WHERE booking_date=? AND status='approved'
    """, (today,))
    count = c.fetchone()[0]
    conn.close()
    
    return jsonify({"count": count})

@app.route("/api/meeting/employee-notifications")
def api_meeting_employee_notifications():
    """Get notifications for employee dashboard"""
    if not logged_in("Employee"):
        return jsonify({"error": "Unauthorized"}), 403
    
    emp_id = request.args.get("emp_id", "")
    if not emp_id:
        return jsonify([])
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    
    c.execute("""
        SELECT id, hall, booking_date, time_slot, purpose, status, submitted_at
        FROM meeting_bookings 
        WHERE emp_id=? 
        ORDER BY submitted_at DESC 
        LIMIT 5
    """, (emp_id,))
    
    bookings = c.fetchall()
    conn.close()
    
    notifications = []
    for b in bookings:
        notifications.append({
            "id": b[0],
            "hall": b[1],
            "date": b[2],
            "time": b[3],
            "purpose": b[4],
            "status": b[5],
            "submitted_at": b[6]
        })
    
    return jsonify(notifications)

@app.route("/api/meeting/admin-pending")
def api_meeting_admin_pending():
    """Get pending approvals for admin dashboard"""
    if not logged_in("Admin"):
        return jsonify({"error": "Unauthorized"}), 403
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    
    c.execute("""
        SELECT id, emp_name, hall, booking_date, time_slot, purpose
        FROM meeting_bookings 
        WHERE status='pending'
        ORDER BY submitted_at ASC
        LIMIT 5
    """)
    
    pending = c.fetchall()
    conn.close()
    
    result = []
    for p in pending:
        result.append({
            "id": p[0],
            "emp_name": p[1],
            "hall": p[2],
            "date": p[3],
            "time": p[4],
            "purpose": p[5]
        })
    
    return jsonify(result)

@app.route("/api/meeting/gd-stats")
def api_meeting_gd_stats():
    """Get meeting statistics for GD dashboard"""
    if not logged_in("GD"):
        return jsonify({"error": "Unauthorized"}), 403
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    
    c.execute("SELECT COUNT(*) FROM meeting_bookings WHERE status='approved'")
    approved = c.fetchone()[0]
    
    c.execute("SELECT COUNT(*) FROM meeting_bookings WHERE status='pending'")
    pending = c.fetchone()[0]
    
    c.execute("SELECT COUNT(*) FROM meeting_bookings WHERE status='rejected'")
    rejected = c.fetchone()[0]
    
    c.execute("SELECT COUNT(*) FROM meeting_bookings")
    total = c.fetchone()[0]
    
    conn.close()
    
    return jsonify({
        "approved": approved,
        "pending": pending,
        "rejected": rejected,
        "total": total
    })

@app.route("/rd_achievements/count")
def rd_achievements_count():
    """Get total R&D achievements count"""
    if not logged_in():
        return jsonify({"error": "Unauthorized"}), 403
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM rd_achievements")
    count = c.fetchone()[0]
    conn.close()
    
    return jsonify({"count": count})

@app.route("/api/ongoing_projects_count")
def ongoing_projects_count():
    """Get count of ongoing projects/tasks"""
    if not logged_in():
        return jsonify({"error": "Unauthorized"}), 403
    
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM project_tasks WHERE status='Ongoing'")
    count = c.fetchone()[0]
    conn.close()
    
    return jsonify({"count": count})

# ══════════════════════════════════════════════════════════════════════════════
#  CONTRACT EMPLOYEES ROUTES
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/contract_employee")
def contract_employee():
    if not logged_in("Employee"): 
        return redirect("/")
    return render_template("contract_employee.html", role="Employee")

@app.route("/contract_admin")
def contract_admin():
    if not logged_in("Admin"): 
        return redirect("/")
    return render_template("contract_admin.html", role="Admin")

@app.route("/contract_gd")
def contract_gd():
    if not logged_in("GD"): 
        return redirect("/")
    return render_template("contract_gd.html", role="GD")

@app.route("/contract/all")
def contract_all():
    """Get all contract employees from database"""
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT * FROM contract_employees ORDER BY id DESC")
    rows = rows_to_dict(c)
    conn.close()
    return jsonify(rows), 200

@app.route("/contract/add", methods=["POST"])
def contract_add():
    """Add a new contract employee"""
    try:
        d = request.get_json() if request.is_json else request.form
        
        emp_name = (d.get("emp_name") or "").strip()
        emp_id = (d.get("emp_id") or "").strip()
        designation = (d.get("designation") or "").strip()
        department = (d.get("department") or "").strip()
        joining_date = (d.get("joining_date") or "").strip()
        contract_end_date = (d.get("contract_end_date") or "").strip()
        status = (d.get("status") or "Present").strip()
        notes = (d.get("notes") or "").strip()
        
        if not emp_name or not emp_id:
            return jsonify({"error": "Employee Name and ID are required"}), 400
        
        conn = sqlite3.connect("database.db")
        c = conn.cursor()
        
        # Check if emp_id already exists
        c.execute("SELECT id FROM contract_employees WHERE emp_id=?", (emp_id,))
        if c.fetchone():
            conn.close()
            return jsonify({"error": f"Employee ID {emp_id} already exists"}), 409
        
        c.execute("""
            INSERT INTO contract_employees 
            (emp_name, emp_id, designation, department, joining_date, contract_end_date, status, notes)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (emp_name, emp_id, designation, department, joining_date, contract_end_date, status, notes))
        
        new_id = c.lastrowid
        conn.commit()
        conn.close()
        
        return jsonify({"success": True, "id": new_id, "message": "Employee added successfully"}), 200
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/contract/edit/<int:id>", methods=["POST"])
def contract_edit(id):
    """Edit a contract employee"""
    try:
        d = request.get_json() if request.is_json else request.form
        
        conn = sqlite3.connect("database.db")
        c = conn.cursor()
        
        c.execute("""
            UPDATE contract_employees SET
                emp_name=?, emp_id=?, designation=?, department=?,
                joining_date=?, contract_end_date=?, status=?, notes=?
            WHERE id=?
        """, (
            (d.get("emp_name") or "").strip(),
            (d.get("emp_id") or "").strip(),
            (d.get("designation") or "").strip(),
            (d.get("department") or "").strip(),
            (d.get("joining_date") or "").strip(),
            (d.get("contract_end_date") or "").strip(),
            (d.get("status") or "Present").strip(),
            (d.get("notes") or "").strip(),
            id
        ))
        
        conn.commit()
        conn.close()
        
        return jsonify({"success": True, "message": "Employee updated successfully"}), 200
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/contract/delete/<int:id>", methods=["POST"])
def contract_delete(id):
    """Delete a contract employee"""
    try:
        conn = sqlite3.connect("database.db")
        c = conn.cursor()
        c.execute("DELETE FROM contract_employees WHERE id=?", (id,))
        conn.commit()
        conn.close()
        return jsonify({"success": True}), 200
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/contract/upload", methods=["POST"])
def contract_upload():
    """Upload contract employees from Excel"""
    try:
        file = request.files.get("file")
        if not file:
            return jsonify({"error": "No file uploaded"}), 400
        
        df = pd.read_excel(io.BytesIO(file.read()))
        
        # Map columns
        col_map = {}
        for col in df.columns:
            col_lower = col.lower().strip()
            if 'name' in col_lower:
                col_map['emp_name'] = col
            elif 'id' in col_lower and 'employee' in col_lower:
                col_map['emp_id'] = col
            elif 'designation' in col_lower:
                col_map['designation'] = col
            elif 'department' in col_lower:
                col_map['department'] = col
            elif 'joining' in col_lower:
                col_map['joining_date'] = col
            elif 'contract' in col_lower and 'end' in col_lower:
                col_map['contract_end_date'] = col
            elif 'status' in col_lower:
                col_map['status'] = col
            elif 'note' in col_lower:
                col_map['notes'] = col
        
        conn = sqlite3.connect("database.db")
        c = conn.cursor()
        
        inserted = 0
        errors = []
        
        for idx, row in df.iterrows():
            try:
                emp_name = str(row.get(col_map.get('emp_name', ''))).strip()
                emp_id = str(row.get(col_map.get('emp_id', ''))).strip()
                
                if not emp_name or not emp_id or emp_name.lower() in ('nan', 'none', ''):
                    continue
                
                # Check if emp_id already exists
                c.execute("SELECT id FROM contract_employees WHERE emp_id=?", (emp_id,))
                if c.fetchone():
                    errors.append(f"Row {idx+2}: Employee ID {emp_id} already exists")
                    continue
                
                designation = str(row.get(col_map.get('designation', ''))).strip()
                department = str(row.get(col_map.get('department', ''))).strip()
                joining_date = clean_date(row.get(col_map.get('joining_date', '')))
                contract_end_date = clean_date(row.get(col_map.get('contract_end_date', '')))
                status = str(row.get(col_map.get('status', 'Present'))).strip()
                notes = str(row.get(col_map.get('notes', ''))).strip()
                
                if status not in ['Present', 'Absent', 'On Leave']:
                    status = 'Present'
                
                c.execute("""
                    INSERT INTO contract_employees 
                    (emp_name, emp_id, designation, department, joining_date, contract_end_date, status, notes)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """, (emp_name, emp_id, designation, department, joining_date, contract_end_date, status, notes))
                
                inserted += 1
                
            except Exception as e:
                errors.append(f"Row {idx+2}: {str(e)}")
        
        conn.commit()
        conn.close()
        
        return jsonify({
            "success": True,
            "inserted": inserted,
            "errors": errors,
            "message": f"Uploaded {inserted} employees successfully"
        }), 200
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/contract/stats")
def contract_stats():
    """Get contract employee statistics"""
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    
    c.execute("SELECT COUNT(*) FROM contract_employees")
    total = c.fetchone()[0]
    
    c.execute("SELECT COUNT(*) FROM contract_employees WHERE status='Present'")
    present = c.fetchone()[0]
    
    c.execute("SELECT COUNT(*) FROM contract_employees WHERE status='Absent'")
    absent = c.fetchone()[0]
    
    c.execute("SELECT COUNT(*) FROM contract_employees WHERE status='On Leave'")
    on_leave = c.fetchone()[0]
    
    conn.close()
    
    return jsonify({
        "total": total,
        "present": present,
        "absent": absent,
        "on_leave": on_leave
    }), 200

@app.route("/contract/count")
def contract_count():
    """Get total contract employees count for dashboard"""
    conn = sqlite3.connect("database.db")
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM contract_employees")
    count = c.fetchone()[0]
    conn.close()
    return jsonify({"count": count})

if __name__ == "__main__":
    init_db()
    app.run(debug=True, port=5055)