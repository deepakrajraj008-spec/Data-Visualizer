from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify, send_file
from werkzeug.security import generate_password_hash, check_password_hash
from functools import wraps
import sqlite3, os, io, csv
from datetime import datetime
from openpyxl import Workbook, load_workbook

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-this-secret-key-before-deployment")
DB_PATH = os.path.join(os.path.dirname(__file__), "marks_dashboard.db")

def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn

def init_db():
    with db() as con:
        con.execute("""CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL
        )""")
        con.execute("""CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            roll_number TEXT NOT NULL UNIQUE,
            branch TEXT DEFAULT '',
            semester TEXT DEFAULT '',
            created_at TEXT NOT NULL
        )""")
        con.execute("""CREATE TABLE IF NOT EXISTS marks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL REFERENCES students(id) ON DELETE CASCADE,
            subject TEXT NOT NULL,
            marks REAL NOT NULL,
            max_marks REAL NOT NULL,
            UNIQUE(student_id, subject)
        )""")
        # First-run local demo account. Change it immediately after login.
        if not con.execute("SELECT id FROM users LIMIT 1").fetchone():
            con.execute("INSERT INTO users(username,password_hash) VALUES(?,?)",
                        ("admin", generate_password_hash("Admin@123")))
        con.commit()

def login_required(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapped

def student_record(row, con):
    marks = con.execute("SELECT subject, marks, max_marks FROM marks WHERE student_id=? ORDER BY subject",
                        (row["id"],)).fetchall()
    obtained = sum(m["marks"] for m in marks)
    maximum = sum(m["max_marks"] for m in marks)
    pct = (obtained / maximum * 100) if maximum else 0
    return {
        "id": row["id"], "name": row["name"], "roll_number": row["roll_number"],
        "branch": row["branch"], "semester": row["semester"],
        "subjects": [dict(m) for m in marks], "total": round(obtained, 2),
        "max_total": round(maximum, 2), "percentage": round(pct, 2),
        "grade": grade(pct), "status": "Pass" if pct >= 33 else "Needs Improvement"
    }

def grade(p):
    if p >= 90: return "A+"
    if p >= 80: return "A"
    if p >= 70: return "B"
    if p >= 60: return "C"
    if p >= 50: return "D"
    if p >= 33: return "E"
    return "F"

def all_records():
    with db() as con:
        rows = con.execute("SELECT * FROM students ORDER BY id DESC").fetchall()
        return [student_record(r, con) for r in rows]

@app.route("/")
def home():
    return redirect(url_for("dashboard") if session.get("user_id") else url_for("login"))

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        with db() as con:
            user = con.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()
        if user and check_password_hash(user["password_hash"], password):
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            return redirect(url_for("dashboard"))
        flash("Username or password is incorrect.", "error")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/dashboard")
@login_required
def dashboard():
    return render_template("dashboard.html", username=session.get("username"))

@app.route("/api/students", methods=["GET", "POST"])
@login_required
def students_api():
    if request.method == "GET":
        records = all_records()
        sort = request.args.get("sort", "newest")
        if sort == "highest": records.sort(key=lambda x: x["percentage"], reverse=True)
        elif sort == "lowest": records.sort(key=lambda x: x["percentage"])
        elif sort == "name": records.sort(key=lambda x: x["name"].lower())
        elif sort == "roll": records.sort(key=lambda x: x["roll_number"].lower())
        return jsonify(records)
    data = request.get_json(silent=True) or {}
    name = str(data.get("name", "")).strip()
    roll = str(data.get("roll_number", "")).strip()
    if not name or not roll:
        return jsonify(error="Student name and roll number are required."), 400
    subjects = data.get("subjects", [])
    if not isinstance(subjects, list) or not subjects:
        return jsonify(error="Add at least one subject and its marks."), 400
    try:
        cleaned = []
        for s in subjects:
            subject = str(s.get("subject", "")).strip()
            marks, maximum = float(s.get("marks", 0)), float(s.get("max_marks", 100))
            if not subject or maximum <= 0 or marks < 0 or marks > maximum:
                raise ValueError("Check subject names and marks. Marks must be between 0 and maximum marks.")
            cleaned.append((subject, marks, maximum))
        if len({x[0].lower() for x in cleaned}) != len(cleaned):
            raise ValueError("Subject names must be unique for each student.")
    except (TypeError, ValueError) as e:
        return jsonify(error=str(e) or "Invalid marks."), 400
    try:
        with db() as con:
            cur = con.execute("INSERT INTO students(name,roll_number,branch,semester,created_at) VALUES(?,?,?,?,?)",
                (name, roll, str(data.get("branch","")).strip(), str(data.get("semester","")).strip(), datetime.now().isoformat(timespec="seconds")))
            sid = cur.lastrowid
            con.executemany("INSERT INTO marks(student_id,subject,marks,max_marks) VALUES(?,?,?,?)",
                            [(sid, *s) for s in cleaned])
            con.commit()
        return jsonify(message="Student added successfully.", id=sid), 201
    except sqlite3.IntegrityError:
        return jsonify(error="This roll number already exists, or a subject is duplicated."), 409

@app.route("/api/students/<int:sid>", methods=["PUT", "DELETE"])
@login_required
def student_detail(sid):
    if request.method == "DELETE":
        with db() as con:
            cur = con.execute("DELETE FROM students WHERE id=?", (sid,))
            con.commit()
        if cur.rowcount == 0: return jsonify(error="Student not found."), 404
        return jsonify(message="Student deleted.")
    data = request.get_json(silent=True) or {}
    name, roll = str(data.get("name","")).strip(), str(data.get("roll_number","")).strip()
    subjects = data.get("subjects", [])
    if not name or not roll or not subjects:
        return jsonify(error="Name, roll number and at least one subject are required."), 400
    try:
        cleaned = []
        for s in subjects:
            subject = str(s.get("subject","")).strip()
            marks, maximum = float(s.get("marks",0)), float(s.get("max_marks",100))
            if not subject or maximum <= 0 or marks < 0 or marks > maximum: raise ValueError("Invalid subject marks.")
            cleaned.append((subject, marks, maximum))
        with db() as con:
            con.execute("UPDATE students SET name=?,roll_number=?,branch=?,semester=? WHERE id=?",
                (name, roll, str(data.get("branch","")).strip(), str(data.get("semester","")).strip(), sid))
            con.execute("DELETE FROM marks WHERE student_id=?", (sid,))
            con.executemany("INSERT INTO marks(student_id,subject,marks,max_marks) VALUES(?,?,?,?)",
                            [(sid, *s) for s in cleaned])
            con.commit()
        return jsonify(message="Student updated.")
    except sqlite3.IntegrityError:
        return jsonify(error="Roll number already belongs to another student."), 409
    except ValueError as e:
        return jsonify(error=str(e)), 400

@app.route("/api/import", methods=["POST"])
@login_required
def import_file():
    f = request.files.get("file")
    if not f or not f.filename.lower().endswith((".xlsx", ".csv")):
        return jsonify(error="Upload an .xlsx or .csv file."), 400
    try:
        if f.filename.lower().endswith(".csv"):
            rows = list(csv.DictReader(io.StringIO(f.stream.read().decode("utf-8-sig"))))
        else:
            wb = load_workbook(f, data_only=True, read_only=True)
            ws = wb.active
            values = list(ws.iter_rows(values_only=True))
            if not values: return jsonify(error="The spreadsheet is empty."), 400
            headers = [str(x).strip() if x is not None else "" for x in values[0]]
            rows = [dict(zip(headers, r)) for r in values[1:] if any(x is not None for x in r)]
        # Expected columns: name, roll_number, branch, semester, subject, marks, max_marks
        required = {"name","roll_number","subject","marks"}
        if not rows or not required.issubset({str(k).strip().lower() for k in rows[0]}):
            return jsonify(error="Missing columns. Use the provided Excel template."), 400
        grouped = {}
        for raw in rows:
            r = {str(k).strip().lower(): v for k,v in raw.items()}
            key = str(r.get("roll_number","")).strip()
            if not key: continue
            grouped.setdefault(key, {"name":str(r.get("name","")).strip(),"roll_number":key,
                "branch":str(r.get("branch","") or "").strip(),"semester":str(r.get("semester","") or "").strip(),"subjects":[]})
            grouped[key]["subjects"].append({"subject":str(r.get("subject","")).strip(),"marks":float(r.get("marks",0)),
                "max_marks":float(r.get("max_marks") or 100)})
        count = 0
        for item in grouped.values():
            if not item["name"] or not item["subjects"]: continue
            with db() as con:
                existing = con.execute("SELECT id FROM students WHERE roll_number=?", (item["roll_number"],)).fetchone()
                if existing:
                    sid = existing["id"]
                    con.execute("UPDATE students SET name=?,branch=?,semester=? WHERE id=?",
                        (item["name"],item["branch"],item["semester"],sid))
                    con.execute("DELETE FROM marks WHERE student_id=?", (sid,))
                else:
                    cur = con.execute("INSERT INTO students(name,roll_number,branch,semester,created_at) VALUES(?,?,?,?,?)",
                        (item["name"],item["roll_number"],item["branch"],item["semester"],datetime.now().isoformat(timespec="seconds")))
                    sid = cur.lastrowid
                for s in item["subjects"]:
                    if not s["subject"] or s["max_marks"] <= 0 or s["marks"] < 0 or s["marks"] > s["max_marks"]:
                        raise ValueError("Invalid marks in spreadsheet.")
                con.executemany("INSERT INTO marks(student_id,subject,marks,max_marks) VALUES(?,?,?,?)",
                    [(sid,s["subject"],s["marks"],s["max_marks"]) for s in item["subjects"]])
                con.commit()
            count += 1
        return jsonify(message=f"Imported or updated {count} student records.")
    except Exception as e:
        return jsonify(error=f"Import failed: {e}"), 400

@app.route("/api/template")
@login_required
def template():
    wb = Workbook()
    ws = wb.active
    ws.title = "Marks Data"
    ws.append(["name","roll_number","branch","semester","subject","marks","max_marks"])
    ws.append(["Aarav Kumar","CSE001","CSE","4","Mathematics","78","100"])
    ws.append(["Aarav Kumar","CSE001","CSE","4","DSA","85","100"])
    out = io.BytesIO()
    wb.save(out); out.seek(0)
    return send_file(out, as_attachment=True, download_name="marks_import_template.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/api/export")
@login_required
def export():
    records = all_records()
    wb = Workbook()
    ws = wb.active
    ws.title = "Student Marks"
    ws.append(["Name","Roll Number","Branch","Semester","Subject","Marks","Maximum Marks","Percentage","Grade"])
    for r in records:
        for s in r["subjects"]:
            ws.append([r["name"],r["roll_number"],r["branch"],r["semester"],s["subject"],s["marks"],s["max_marks"],r["percentage"],r["grade"]])
    out = io.BytesIO(); wb.save(out); out.seek(0)
    return send_file(out, as_attachment=True, download_name="marks_report.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/api/change-password", methods=["POST"])
@login_required
def change_password():
    data = request.get_json(silent=True) or {}
    old, new = data.get("old_password",""), data.get("new_password","")
    if len(new) < 8: return jsonify(error="New password must be at least 8 characters."), 400
    with db() as con:
        user = con.execute("SELECT * FROM users WHERE id=?", (session["user_id"],)).fetchone()
        if not check_password_hash(user["password_hash"], old):
            return jsonify(error="Current password is incorrect."), 400
        con.execute("UPDATE users SET password_hash=? WHERE id=?",(generate_password_hash(new),session["user_id"]))
        con.commit()
    return jsonify(message="Password updated successfully.")

if __name__ == "__main__":
    init_db()
    app.run(debug=True)
