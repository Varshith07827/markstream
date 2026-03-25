import os
import re
import sqlite3
from functools import wraps
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.drawing.image import Image as XLImage
from io import BytesIO

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from flask import (
    Flask,
    flash,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from werkzeug.security import check_password_hash, generate_password_hash

def _eval_row(row_list):
    """Shared helper to process a row of marks from Excel."""
    def clean_val(v):
        if v is None: return ""
        s = str(v).strip()
        if s.upper() == "NONE" or s.startswith("="):
            return ""
        return v

    row_list = [clean_val(v) for v in row_list]
    while len(row_list) < 8:
        row_list.append("")
    row_list = row_list[:8]
    try:
        m1 = float(row_list[2]) if row_list[2] != "" else 0
    except (TypeError, ValueError):
        m1 = 0
    try:
        m2 = float(row_list[4]) if row_list[4] != "" else 0
    except (TypeError, ValueError):
        m2 = 0
    try:
        a = float(row_list[6]) if row_list[6] != "" else 0
    except (TypeError, ValueError):
        a = 0
    
    # Recalculate totals
    t1 = round(m1 / 30 * 20) if m1 else 0
    t2 = round(m2 / 30 * 20) if m2 else 0
    
    # Update internal totals if they were empty/formulas
    if row_list[3] == "": row_list[3] = t1
    if row_list[5] == "": row_list[5] = t2
    
    # Always recalculate aggregate to avoid formula display
    n1 = float(row_list[3]) if row_list[3] != "" else 0
    n2 = float(row_list[5]) if row_list[5] != "" else 0
    row_list[7] = round((n1 + n2) / 2 + a, 2)
    
    return row_list

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-secret-change-in-production")
app.config["DATABASE"] = os.path.join(app.root_path, "exam_portal.db")
app.config["EXCEL_DIR"] = os.path.join(app.root_path, "excels")
Path(app.config["EXCEL_DIR"]).mkdir(exist_ok=True)


def get_db():
    conn = sqlite3.connect(app.config["DATABASE"])
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_db()
    conn.executescript("""
        CREATE TABLE IF NOT EXISTS user (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('admin', 'teacher'))
        );
        CREATE TABLE IF NOT EXISTS class_info (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            year TEXT NOT NULL,
            start_pin INTEGER NOT NULL,
            end_pin INTEGER NOT NULL,
            skip_numbers TEXT DEFAULT '',
            additional_numbers TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS subject (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            class TEXT NOT NULL,
            year TEXT NOT NULL,
            class_id INTEGER,
            teacher_id INTEGER,
            excel_path TEXT NOT NULL,
            sem INTEGER,
            subject_type TEXT DEFAULT 'theory',
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            is_oe INTEGER DEFAULT 0,
            oe_group_id INTEGER,
            FOREIGN KEY (class_id) REFERENCES class_info(id),
            FOREIGN KEY (teacher_id) REFERENCES user(id)
        );
        CREATE TABLE IF NOT EXISTS oe_group (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            sem INTEGER NOT NULL,
            class_ids TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS oe_student (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            group_id INTEGER NOT NULL,
            subject_id INTEGER NOT NULL,
            pin INTEGER NOT NULL,
            class_id INTEGER,
            UNIQUE (group_id, pin),
            FOREIGN KEY (group_id) REFERENCES oe_group(id) ON DELETE CASCADE,
            FOREIGN KEY (subject_id) REFERENCES subject(id) ON DELETE CASCADE
        );
    """)
    # Schema Migration: Ensure subject.teacher_id is nullable
    cur = conn.execute("PRAGMA table_info(subject)")
    columns = {r['name']: r['notnull'] for r in cur.fetchall()}
    if columns.get('teacher_id') == 1: # 1 means NOT NULL
        print("Migrating subject table to remove NOT NULL from teacher_id...")
        conn.executescript("""
            CREATE TABLE subject_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                class TEXT NOT NULL,
                year TEXT NOT NULL,
                class_id INTEGER,
                teacher_id INTEGER, -- Nullable now
                excel_path TEXT NOT NULL,
                sem INTEGER,
                subject_type TEXT DEFAULT 'theory',
                is_oe INTEGER DEFAULT 0,
                oe_group_id INTEGER,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (class_id) REFERENCES class_info(id),
                FOREIGN KEY (teacher_id) REFERENCES user(id)
            );
            INSERT INTO subject_new (id, name, class, year, class_id, teacher_id, excel_path, sem, subject_type, is_oe, oe_group_id, created_at)
            SELECT id, name, class, year, class_id, teacher_id, excel_path, sem, subject_type, COALESCE(is_oe, 0), NULL, created_at FROM subject;
            DROP TABLE subject;
            ALTER TABLE subject_new RENAME TO subject;
        """)
    
    conn.execute("""
        CREATE TABLE IF NOT EXISTS subject_access (
            subject_id INTEGER NOT NULL,
            teacher_id INTEGER NOT NULL,
            PRIMARY KEY (subject_id, teacher_id),
            FOREIGN KEY (subject_id) REFERENCES subject(id) ON DELETE CASCADE,
            FOREIGN KEY (teacher_id) REFERENCES user(id)
        )
    """)
    cur = conn.execute("SELECT COUNT(*) FROM subject_access")
    if cur.fetchone()[0] == 0:
        for row in conn.execute("SELECT id, teacher_id FROM subject WHERE teacher_id IS NOT NULL"):
            conn.execute(
                "INSERT OR IGNORE INTO subject_access (subject_id, teacher_id) VALUES (?, ?)",
                (row["id"], row["teacher_id"]),
            )
    conn.commit()
    cur = conn.execute("SELECT COUNT(*) FROM user")
    if cur.fetchone()[0] == 0:
        conn.execute(
            "INSERT INTO user (username, password_hash, role) VALUES (?, ?, ?)",
            ("ADMIN", generate_password_hash("ADMIN@1234"), "admin"),
        )
        conn.commit()

    # Schema Migration: Ensure class_info doesn't have unique constraint
    cur = conn.execute("PRAGMA index_list(class_info)")
    indexes = [r['name'] for r in cur.fetchall()]
    if 'idx_class_unique' in indexes or any('unique' in i.lower() for i in indexes):
        print("Migrating class_info table to remove unique constraint...")
        conn.executescript("""
            DROP INDEX IF EXISTS idx_class_unique;
            CREATE TABLE class_info_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                year TEXT NOT NULL,
                start_pin INTEGER NOT NULL,
                end_pin INTEGER NOT NULL,
                skip_numbers TEXT DEFAULT '',
                additional_numbers TEXT DEFAULT ''
            );
            INSERT INTO class_info_new (id, name, year, start_pin, end_pin, skip_numbers, additional_numbers)
            SELECT id, name, year, start_pin, end_pin, skip_numbers, '' FROM class_info;
            DROP TABLE class_info;
            ALTER TABLE class_info_new RENAME TO class_info;
        """)

    # Schema Migration: Ensure class_info.additional_numbers exists
    cur = conn.execute("PRAGMA table_info(class_info)")
    cols = [r['name'] for r in cur.fetchall()]
    if 'additional_numbers' not in cols:
        print("Adding additional_numbers column to class_info...")
        conn.execute("ALTER TABLE class_info ADD COLUMN additional_numbers TEXT DEFAULT ''")

    cur = conn.execute("PRAGMA table_info(subject)")
    subject_cols = [r["name"] for r in cur.fetchall()]
    if "is_oe" not in subject_cols:
        conn.execute("ALTER TABLE subject ADD COLUMN is_oe INTEGER DEFAULT 0")
    if "oe_group_id" not in subject_cols:
        conn.execute("ALTER TABLE subject ADD COLUMN oe_group_id INTEGER")

    conn.close()


def login_required(role=None):
    def decorator(f):
        @wraps(f)
        def wrapped(*args, **kwargs):
            if "user_id" not in session:
                flash("Please log in.", "warning")
                return redirect(url_for("login"))
            if role and session.get("role") != role:
                flash("Access denied.", "danger")
                return redirect(url_for("index"))
            return f(*args, **kwargs)
        return wrapped
    return decorator


def slug(s):
    return re.sub(r"[^a-z0-9]+", "_", s.lower().strip())


MAX_PINS_PER_CLASS = 5000


def _parse_numbers_text(text, max_range=10000):
    """
    Parses comma-separated PINs and ranges (e.g., '101, 105-110').
    Returns a set of integers.
    """
    nums = set()
    if not text:
        return nums
    for part in str(text).replace(" ", "").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, _, b = part.partition("-")
            a, b = a.strip(), b.strip()
            if a.isdigit() and b.isdigit():
                lo, hi = int(a), int(b)
                if lo > hi:
                    lo, hi = hi, lo
                if (hi - lo + 1) > max_range:
                    raise ValueError(f"Range {lo}-{hi} too large (max {max_range}).")
                nums.update(range(lo, hi + 1))
        elif part.isdigit():
            nums.add(int(part))
    return nums


def get_pin_list(start_pin, end_pin, skip_text, add_text=""):
    start_pin = int(start_pin)
    end_pin = int(end_pin)
    if start_pin > end_pin:
        primary_range = set()
    else:
        raw_count = end_pin - start_pin + 1
        if raw_count > MAX_PINS_PER_CLASS:
            raise ValueError(f"Primary range too large ({raw_count}). Max {MAX_PINS_PER_CLASS}.")
        primary_range = set(range(start_pin, end_pin + 1))

    skip = _parse_numbers_text(skip_text)
    add = _parse_numbers_text(add_text)
    
    final_set = (primary_range - skip) | add
    return sorted(list(final_set))


def make_excel_path(year, class_name, subject_name, subject_type="theory"):
    safe_subject = slug(subject_name) or "subject"
    safe_class = slug(class_name) or "class"
    normalized = (subject_type or "").strip().lower()
    if normalized == "theory":
        suffix = "_theory"
    else:
        suffix = "_lab"
    filename = f"{year}_{safe_class}_{safe_subject}{suffix}.xlsx"
    return os.path.join(app.config["EXCEL_DIR"], filename)


def make_oe_excel_path(group_id, subject_name):
    safe_subject = slug(subject_name) or "subject"
    filename = f"oe_{group_id}_{safe_subject}.xlsx"
    return os.path.join(app.config["EXCEL_DIR"], filename)


def _parse_id_list(text):
    if not text:
        return []
    return [int(t) for t in str(text).split(",") if t.strip().isdigit()]


def _collect_class_pins(class_rows):
    pins = []
    seen = set()
    for cls in class_rows:
        pin_list = get_pin_list(
            cls["start_pin"],
            cls["end_pin"],
            cls["skip_numbers"] or "",
            cls["additional_numbers"] or "",
        )
        for pin in pin_list:
            if pin in seen:
                continue
            seen.add(pin)
            label = f"{pin} ({cls['name']} {cls['year']})"
            pins.append({"pin": pin, "label": label, "class_id": cls["id"]})
    return pins


def _load_oe_context(conn):
    teachers = conn.execute(
        "SELECT id, username FROM user WHERE role = 'teacher' ORDER BY username"
    ).fetchall()
    classes_rows = conn.execute(
        "SELECT id, name, year, start_pin, end_pin, skip_numbers, additional_numbers FROM class_info ORDER BY year DESC, name"
    ).fetchall()
    # Convert to dicts and add available semesters for each class
    classes = []
    for cls_row in classes_rows:
        cls = dict(cls_row)
        sems = conn.execute(
            "SELECT DISTINCT sem FROM subject WHERE class_id = ? AND is_oe = 0 ORDER BY sem",
            (cls["id"],)
        ).fetchall()
        cls["available_sems"] = sorted([s["sem"] for s in sems])
        classes.append(cls)
    oe_groups = conn.execute(
        "SELECT id, name, sem, class_ids, created_at FROM oe_group ORDER BY created_at DESC"
    ).fetchall()
    class_map = {c["id"]: c for c in classes}
    group_data = []
    for grp in oe_groups:
        class_ids = _parse_id_list(grp["class_ids"])
        class_rows = [class_map[cid] for cid in class_ids if cid in class_map]
        all_pins = _collect_class_pins(class_rows)
        assigned = conn.execute(
            "SELECT pin, subject_id FROM oe_student WHERE group_id = ?",
            (grp["id"],),
        ).fetchall()
        assigned_map = {row["pin"]: row["subject_id"] for row in assigned}
        subjects = conn.execute(
            "SELECT s.id, s.name, s.subject_type, s.teacher_id, COALESCE(u.username, 'Unassigned') AS teacher_name "
            "FROM subject s LEFT JOIN user u ON s.teacher_id = u.id "
            "WHERE s.is_oe = 1 AND s.oe_group_id = ? ORDER BY s.name",
            (grp["id"],),
        ).fetchall()
        subject_blocks = []
        for sub in subjects:
            assigned_pins = sorted([row["pin"] for row in assigned if row["subject_id"] == sub["id"]])
            available_pins = [
                p for p in all_pins
                if assigned_map.get(p["pin"]) in (None, sub["id"])
            ]
            subject_blocks.append({
                "id": sub["id"],
                "name": sub["name"],
                "subject_type": sub["subject_type"],
                "teacher_id": sub["teacher_id"],
                "teacher_name": sub["teacher_name"],
                "assigned_pins": assigned_pins,
                "available_pins": available_pins,
            })
        group_data.append({
            "id": grp["id"],
            "name": grp["name"],
            "sem": grp["sem"],
            "class_ids": class_ids,
            "class_labels": [f"{c['name']} ({c['year']})" for c in class_rows],
            "subjects": subject_blocks,
            "total_pins": len(all_pins),
        })
    return teachers, classes, group_data


EXCEL_HEADERS = ["SNo", "PIN Number", "Mid-1", "Mid-1_Total", "Mid-2", "Mid-2_Total", "Assignment", "Total Marks"]


def _row_formulas(r):
    """Excel formulas for row r (1-based). C=Mid-1, D=Mid-1_Total, E=Mid-2, F=Mid-2_Total, G=Assignment, H=Total."""
    return (
        f"=ROUND(C{r}/30*20,0)",
        f"=ROUND(E{r}/30*20,0)",
        f"=ROUND((D{r}+F{r})/2+G{r},2)",
    )


def create_excel_file(filepath, pin_list):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Marks"
    ws.append(EXCEL_HEADERS)
    for sno, pin in enumerate(pin_list, start=1):
        row_num = ws.max_row + 1
        f_mid1_t, f_mid2_t, f_total = _row_formulas(row_num)
        ws.append([sno, pin, "", f_mid1_t, "", f_mid2_t, "", f_total])
    wb.save(filepath)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        if not username or not password:
            flash("Enter username and password.", "danger")
            return render_template("login.html")
        conn = get_db()
        row = conn.execute(
            "SELECT id, password_hash, role FROM user WHERE username = ?",
            (username,),
        ).fetchone()
        conn.close()
        if row and check_password_hash(row["password_hash"], password):
            session["user_id"] = row["id"]
            session["username"] = username
            session["role"] = row["role"]
            if row["role"] == "admin":
                return redirect(url_for("admin_dashboard"))
            return redirect(url_for("teacher_dashboard"))
        flash("Invalid login.", "danger")
    return render_template("login.html")


@app.route("/register", methods=["GET", "POST"])
@login_required(role="admin")
def register():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        full_name = request.form.get("full_name", "").strip()
        role = request.form.get("role", "teacher")
        if not username or not full_name:
            flash("Enter username and name.", "danger")
            return redirect(url_for("register"))
        
        # Password generation: First 4 letters of name + 1234
        clean_name = re.sub(r"[^a-zA-Z]", "", full_name)
        base_pw = clean_name[:4] if len(clean_name) >= 4 else clean_name
        password = f"{base_pw}1234"
        
        if role not in ("admin", "teacher"):
            role = "teacher"
        conn = get_db()
        if conn.execute("SELECT id FROM user WHERE username = ?", (username,)).fetchone():
            conn.close()
            flash("Username already taken.", "danger")
            return redirect(url_for("register"))
        conn.execute(
            "INSERT INTO user (username, password_hash, role) VALUES (?, ?, ?)",
            (username, generate_password_hash(password), role),
        )
        conn.commit()
        conn.close()
        flash(f"User {username} created. Password: {password}", "success")
        return redirect(url_for("admin_dashboard"))
    return render_template("register.html")


@app.route("/change_password", methods=["GET", "POST"])
@login_required()
def change_password():
    if request.method == "POST":
        old_pw = request.form.get("old_password", "")
        new_pw = request.form.get("new_password", "")
        confirm_pw = request.form.get("confirm_password", "")
        
        if not old_pw or not new_pw:
            flash("Fill all fields.", "danger")
            return render_template("change_password.html")
        
            flash("Passwords do not match.", "danger")
            return render_template("change_password.html")
            
        conn = get_db()
        user = conn.execute("SELECT password_hash FROM user WHERE id = ?", (session["user_id"],)).fetchone()
        if not user or not check_password_hash(user["password_hash"], old_pw):
            conn.close()
            flash("Incorrect old password.", "danger")
            return render_template("change_password.html")
            
        conn.execute("UPDATE user SET password_hash = ? WHERE id = ?", (generate_password_hash(new_pw), session["user_id"]))
        conn.commit()
        conn.close()
        flash("Password changed.", "success")
        return redirect(url_for("index"))
    return render_template("change_password.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("index"))


@app.route("/admin")
@login_required(role="admin")
def admin_dashboard():
    conn = get_db()
    subjects = conn.execute("""
        SELECT s.id, s.name, s.class, s.year, s.sem, s.subject_type, s.is_oe, s.excel_path, s.created_at,
               COALESCE(u.username, 'No Instructor Assigned') AS teacher_name,
               og.name as oe_group_name
        FROM subject s
        LEFT JOIN user u ON s.teacher_id = u.id
        LEFT JOIN oe_group og ON s.oe_group_id = og.id
        ORDER BY COALESCE(s.is_oe, 0), s.created_at DESC
    """).fetchall()
    users = conn.execute("SELECT id, username, role FROM user ORDER BY role, username").fetchall()
    conn.close()
    return render_template("admin.html", subjects=subjects, users=users)


@app.route("/admin/user/delete/<int:user_id>", methods=["POST"])
@login_required(role="admin")
def admin_delete_user(user_id):
    if user_id == session.get("user_id"):
        flash("You cannot delete your own account.", "danger")
        return redirect(url_for("admin_dashboard"))
    
    conn = get_db()
    conn.execute("DELETE FROM user WHERE id = ?", (user_id,))
    # Also delete subject access
    conn.execute("DELETE FROM subject_access WHERE teacher_id = ?", (user_id,))
    conn.commit()
    conn.close()
    flash("User deleted.", "success")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/classes")
@login_required(role="admin")
def admin_classes():
    conn = get_db()
    classes = conn.execute("SELECT * FROM class_info ORDER BY year DESC, name").fetchall()
    conn.close()
    return render_template("admin_classes.html", classes=classes)


@app.route("/admin/oe", methods=["GET", "POST"])
@login_required(role="admin")
def admin_oe_manage():
    if request.method == "POST":
        action = request.form.get("action", "").strip()
        if action == "oe_group_create":
            group_name = request.form.get("oe_group_name", "").strip()
            group_sem = request.form.get("oe_group_sem", type=int)
            class_ids = request.form.getlist("oe_class_ids")
            class_ids = [int(cid) for cid in class_ids if str(cid).isdigit()]
            if not group_name or group_sem is None or not class_ids:
                flash("Provide OE name, sem, and at least one class.", "danger")
                return redirect(url_for("admin_oe_manage"))
            class_ids_text = ",".join(str(cid) for cid in sorted(set(class_ids)))
            conn = get_db()
            conn.execute(
                "INSERT INTO oe_group (name, sem, class_ids) VALUES (?, ?, ?)",
                (group_name, group_sem, class_ids_text),
            )
            conn.commit()
            conn.close()
            flash("OE group created.", "success")
            return redirect(url_for("admin_oe_manage"))

        if action == "oe_subject_add":
            group_id = request.form.get("oe_group_id", type=int)
            name = request.form.get("oe_subject_name", "").strip()
            subject_type = request.form.get("oe_subject_type", "theory").strip().lower()
            teacher_id = request.form.get("oe_teacher_id", type=int)
            if subject_type not in ("theory", "lab"):
                subject_type = "theory"
            if not group_id or not name:
                flash("Provide OE group and subject name.", "danger")
                return redirect(url_for("admin_oe_manage"))
            conn = get_db()
            group = conn.execute(
                "SELECT id, name, sem FROM oe_group WHERE id = ?",
                (group_id,),
            ).fetchone()
            if not group:
                conn.close()
                flash("OE group not found.", "danger")
                return redirect(url_for("admin_oe_manage"))
            excel_path = make_oe_excel_path(group_id, name)
            if os.path.exists(excel_path):
                conn.close()
                flash("OE subject already exists.", "danger")
                return redirect(url_for("admin_oe_manage"))
            try:
                create_excel_file(excel_path, [])
                cur = conn.execute(
                    "INSERT INTO subject (name, class, year, class_id, teacher_id, excel_path, sem, subject_type, is_oe, oe_group_id) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (name, "OE", group["name"], None, teacher_id, excel_path, group["sem"], subject_type, 1, group_id),
                )
                subject_id = cur.lastrowid
                if teacher_id:
                    conn.execute(
                        "INSERT OR IGNORE INTO subject_access (subject_id, teacher_id) VALUES (?, ?)",
                        (subject_id, teacher_id),
                    )
                conn.commit()
                conn.close()
                flash("OE subject added.", "success")
                return redirect(url_for("admin_oe_manage"))
            except Exception:
                if os.path.exists(excel_path):
                    try:
                        os.remove(excel_path)
                    except OSError:
                        pass
                conn.close()
                flash("Error adding OE subject.", "danger")
                return redirect(url_for("admin_oe_manage"))

        if action == "oe_assign_students":
            group_id = request.form.get("oe_group_id", type=int)
            subject_id = request.form.get("oe_subject_id", type=int)
            pins = request.form.getlist("oe_pins")
            pins = [int(p) for p in pins if str(p).isdigit()]
            if not group_id or not subject_id:
                flash("Select OE group and subject.", "danger")
                return redirect(url_for("admin_oe_manage"))
            conn = get_db()
            group = conn.execute(
                "SELECT id, class_ids FROM oe_group WHERE id = ?",
                (group_id,),
            ).fetchone()
            subject = conn.execute(
                "SELECT id, excel_path FROM subject WHERE id = ? AND is_oe = 1 AND oe_group_id = ?",
                (subject_id, group_id),
            ).fetchone()
            if not group or not subject:
                conn.close()
                flash("OE group or subject not found.", "danger")
                return redirect(url_for("admin_oe_manage"))
            class_ids = _parse_id_list(group["class_ids"])
            class_rows = conn.execute(
                "SELECT id, name, year, start_pin, end_pin, skip_numbers, additional_numbers FROM class_info WHERE id IN ({seq})".format(
                    seq=",".join(["?"] * len(class_ids)) if class_ids else "NULL"
                ),
                class_ids,
            ).fetchall()
            all_pins = _collect_class_pins(class_rows)
            pin_class_map = {p["pin"]: p["class_id"] for p in all_pins}
            assigned = conn.execute(
                "SELECT pin, subject_id FROM oe_student WHERE group_id = ?",
                (group_id,),
            ).fetchall()
            assigned_map = {row["pin"]: row["subject_id"] for row in assigned}
            allowed = {p["pin"] for p in all_pins if assigned_map.get(p["pin"]) in (None, subject_id)}
            filtered_pins = [p for p in pins if p in allowed]

            conn.execute("DELETE FROM oe_student WHERE subject_id = ?", (subject_id,))
            for pin in sorted(set(filtered_pins)):
                conn.execute(
                    "INSERT OR IGNORE INTO oe_student (group_id, subject_id, pin, class_id) VALUES (?, ?, ?, ?)",
                    (group_id, subject_id, pin, pin_class_map.get(pin)),
                )
            conn.commit()

            create_excel_file(subject["excel_path"], sorted(set(filtered_pins)))
            conn.close()
            flash("OE students assigned.", "success")
            return redirect(url_for("admin_oe_manage"))

        if action == "oe_teacher_update":
            group_id = request.form.get("oe_group_id", type=int)
            subject_id = request.form.get("oe_subject_id", type=int)
            teacher_id = request.form.get("oe_teacher_id", type=int)
            if not group_id or not subject_id:
                flash("Select OE group and subject.", "danger")
                return redirect(url_for("admin_oe_manage"))
            conn = get_db()
            subject = conn.execute(
                "SELECT id, is_oe, oe_group_id FROM subject WHERE id = ?",
                (subject_id,),
            ).fetchone()
            if not subject or not subject["is_oe"] or subject["oe_group_id"] != group_id:
                conn.close()
                flash("OE subject not found.", "danger")
                return redirect(url_for("admin_oe_manage"))
            if teacher_id:
                teacher = conn.execute(
                    "SELECT id FROM user WHERE id = ? AND role = 'teacher'",
                    (teacher_id,),
                ).fetchone()
                if not teacher:
                    conn.close()
                    flash("Invalid teacher selected.", "danger")
                    return redirect(url_for("admin_oe_manage"))
            conn.execute("UPDATE subject SET teacher_id = ? WHERE id = ?", (teacher_id if teacher_id else None, subject_id))
            if teacher_id:
                conn.execute(
                    "INSERT OR IGNORE INTO subject_access (subject_id, teacher_id) VALUES (?, ?)",
                    (subject_id, teacher_id),
                )
            conn.commit()
            conn.close()
            flash("Teacher assigned to OE subject.", "success")
            return redirect(url_for("admin_oe_manage"))

    conn = get_db()
    teachers, classes, group_data = _load_oe_context(conn)
    conn.close()
    return render_template(
        "oe_manage.html",
        teachers=teachers,
        classes=classes,
        oe_groups=group_data,
    )


@app.route("/admin/class/<int:class_id>/delete", methods=["POST"])
@login_required(role="admin")
def admin_delete_class(class_id):
    conn = get_db()
    # Check if any subjects are associated with this class
    subjects = conn.execute("SELECT id FROM subject WHERE class_id = ?", (class_id,)).fetchall()
    if subjects:
        conn.close()
        flash("Cannot delete class with subjects.", "danger")
        return redirect(url_for("admin_classes"))
        
    conn.execute("DELETE FROM class_info WHERE id = ?", (class_id,))
    conn.commit()
    conn.close()
    flash("Class deleted.", "success")
    return redirect(url_for("admin_classes"))


@app.route("/admin/subjects")
@login_required(role="admin")
def admin_subjects():
    conn = get_db()
    # Fetch subjects with primary teacher name and class year (including OE subjects)
    subjects = conn.execute("""
        SELECT s.*, 
               COALESCE(u.username, 'No Instructor Assigned') as teacher_name,
               c.name as class_desc, c.year as class_year,
               og.name as oe_group_name
        FROM subject s
        LEFT JOIN user u ON s.teacher_id = u.id
        LEFT JOIN class_info c ON s.class_id = c.id
        LEFT JOIN oe_group og ON s.oe_group_id = og.id
        ORDER BY COALESCE(s.is_oe, 0), s.created_at DESC
    """).fetchall()
    conn.close()
    return render_template("admin_subjects.html", subjects=subjects)


@app.route("/admin/subject/<int:subject_id>/delete", methods=["POST"])
@login_required(role="admin")
def admin_delete_subject(subject_id):
    conn = get_db()
    # Check if subject exists
    sub = conn.execute("SELECT name, excel_path FROM subject WHERE id = ?", (subject_id,)).fetchone()
    if not sub:
        conn.close()
        flash("Subject not found.", "danger")
        return redirect(url_for("admin_subjects"))
    
    # Optional: Delete the Excel file? 
    # For now, we will keep the file for safety/archive, but remove all DB pointers
    
    # Cleanup access logs
    conn.execute("DELETE FROM subject_access WHERE subject_id = ?", (subject_id,))
    # Delete subject
    conn.execute("DELETE FROM subject WHERE id = ?", (subject_id,))
    
    conn.commit()
    conn.close()
    flash(f"Subject '{sub['name']}' deleted.", "success")
    return redirect(url_for("admin_subjects"))


@app.route("/admin/teachers")
@login_required(role="admin")
def admin_teachers():
    conn = get_db()
    # Get all teachers and count their assigned subjects
    teachers = conn.execute("""
        SELECT u.id, u.username, 
               (SELECT COUNT(*) FROM subject_access sa WHERE sa.teacher_id = u.id) as subject_count
        FROM user u
        WHERE u.role = 'teacher'
        ORDER BY u.username
    """).fetchall()
    conn.close()
    return render_template("admin_teachers.html", teachers=teachers)


@app.route("/admin/teacher/<int:teacher_id>/profile", methods=["GET", "POST"])
@login_required(role="admin")
def admin_teacher_profile(teacher_id):
    conn = get_db()
    teacher = conn.execute("SELECT id, username FROM user WHERE id = ? AND role = 'teacher'", (teacher_id,)).fetchone()
    if not teacher:
        conn.close()
        flash("Teacher not found.", "danger")
        return redirect(url_for("admin_teachers"))
        
    if request.method == "POST":
        action = request.form.get("action")
        subject_id = request.form.get("subject_id", type=int)
        if action == "revoke" and subject_id:
            # Check if this is the primary teacher for the subject
            sub = conn.execute("SELECT teacher_id FROM subject WHERE id = ?", (subject_id,)).fetchone()
            
            # Remove from subject_access
            conn.execute("DELETE FROM subject_access WHERE subject_id = ? AND teacher_id = ?", (subject_id, teacher_id))
            
            # If they were the primary, update subject table to null or another teacher
            if sub and sub["teacher_id"] == teacher_id:
                other = conn.execute(
                    "SELECT teacher_id FROM subject_access WHERE subject_id = ? AND teacher_id != ? LIMIT 1",
                    (subject_id, teacher_id)
                ).fetchone()
                new_primary = other["teacher_id"] if other else None
                conn.execute("UPDATE subject SET teacher_id = ? WHERE id = ?", (new_primary, subject_id))
            
            conn.commit()
            flash(f"Access removed.", "success")
            
        conn.close()
        return redirect(url_for("admin_teacher_profile", teacher_id=teacher_id))

    # Get subject logs for this teacher
    subjects = conn.execute("""
        SELECT s.id, s.name, s.class, s.year, s.sem, s.subject_type, s.is_oe,
               (s.teacher_id = ?) as is_primary
        FROM subject s
        JOIN subject_access sa ON s.id = sa.subject_id
        WHERE sa.teacher_id = ?
        ORDER BY s.year DESC, s.sem DESC
    """, (teacher_id, teacher_id)).fetchall()
    conn.close()
    return render_template("teacher_profile.html", teacher=teacher, subjects=subjects)


@app.route("/admin/subject/<int:subject_id>/access", methods=["GET", "POST"])
@login_required(role="admin")
def admin_subject_access(subject_id):
    conn = get_db()
    sub = conn.execute("""
        SELECT s.id, s.name, s.class, s.year, s.sem, s.subject_type, s.is_oe, s.teacher_id, s.excel_path, 
               COALESCE(u.username, 'No Instructor Assigned') as teacher_name
        FROM subject s
        LEFT JOIN user u ON s.teacher_id = u.id
        WHERE s.id = ?
    """, (subject_id,)).fetchone()
    if not sub:
        conn.close()
        flash("Subject not found.", "danger")
        return redirect(url_for("admin_dashboard"))
    
    excel_path = sub["excel_path"]
    rows = []
    if os.path.exists(excel_path):
        try:
            wb = openpyxl.load_workbook(excel_path, read_only=True)
            ws = wb.active
            for row in ws.iter_rows(min_row=2, values_only=True):
                row_list = list(row) if row else []
                rows.append(_eval_row(row_list))
            wb.close()
        except Exception as e:
            print(f"Error loading Excel in admin view: {e}")

    if request.method == "POST":
        action = request.form.get("action")
        teacher_id = request.form.get("teacher_id", type=int)
        if action == "grant" and teacher_id:
            conn.execute(
                "INSERT OR IGNORE INTO subject_access (subject_id, teacher_id) VALUES (?, ?)",
                (subject_id, teacher_id),
            )
            conn.commit()
            flash("Access added.", "success")
        elif action == "revert" and teacher_id:
            conn.execute(
                "DELETE FROM subject_access WHERE subject_id = ? AND teacher_id = ?",
                (subject_id, teacher_id),
            )
            if sub["teacher_id"] == teacher_id:
                other = conn.execute(
                    "SELECT teacher_id FROM subject_access WHERE subject_id = ? AND teacher_id != ? LIMIT 1",
                    (subject_id, teacher_id),
                ).fetchone()
                new_primary = other["teacher_id"] if other else None
                conn.execute("UPDATE subject SET teacher_id = ? WHERE id = ?", (new_primary, subject_id))
            conn.commit()
            flash("Access removed.", "success")
        conn.close()
        return redirect(url_for("admin_subject_access", subject_id=subject_id))
    allocated = conn.execute("""
        SELECT u.id, u.username
        FROM subject_access sa
        JOIN user u ON sa.teacher_id = u.id
        WHERE sa.subject_id = ?
        ORDER BY u.username
    """, (subject_id,)).fetchall()
    teachers = conn.execute(
        "SELECT id, username FROM user WHERE role = 'teacher' ORDER BY username"
    ).fetchall()
    conn.close()
    allocated_ids = {r["id"] for r in allocated}
    available = [t for t in teachers if t["id"] not in allocated_ids]
    
    show_marks = request.args.get("show_marks", type=int)
    
    return render_template(
        "subject_access.html",
        subject=sub,
        allocated=allocated,
        available=available,
        rows=rows,
        auto_show_marks=show_marks,
    )


@app.route("/admin/class/create", methods=["GET", "POST"])
@login_required(role="admin")
def admin_create_class():
    if request.method == "POST":
        name = request.form.get("class_name", "").strip()
        year = request.form.get("year", "").strip()
        start_pin = request.form.get("start_pin", type=int)
        end_pin = request.form.get("end_pin", type=int)
        skip_numbers = request.form.get("skip_numbers", "").strip()
        additional_numbers = request.form.get("additional_numbers", "").strip()
        if not name or not year or start_pin is None or end_pin is None:
            flash("All fields required.", "danger")
            return redirect(url_for("admin_create_class"))
        if start_pin > end_pin:
            flash("Invalid PIN range.", "danger")
            return redirect(url_for("admin_create_class"))
        if end_pin - start_pin + 1 > MAX_PINS_PER_CLASS:
            flash(f"Range too large.", "danger")
            return redirect(url_for("admin_create_class"))
        conn = get_db()
        conn.execute(
            "INSERT INTO class_info (name, year, start_pin, end_pin, skip_numbers, additional_numbers) VALUES (?, ?, ?, ?, ?, ?)",
            (name, year, start_pin, end_pin, skip_numbers, additional_numbers),
        )
        conn.commit()
        conn.close()
        flash("Class added.", "success")
        return redirect(url_for("admin_classes"))
    return render_template("create_class.html")


@app.route("/admin/subject/create", methods=["GET", "POST"])
@login_required(role="admin")
def admin_create_subject():
    if request.method == "POST":
        name = request.form.get("subject_name", "").strip()
        class_id = request.form.get("class_id", type=int)
        teacher_ids = request.form.getlist("teacher_id")
        teacher_ids = [int(tid) for tid in teacher_ids if tid and str(tid).isdigit()]
        sem = request.form.get("sem", type=int)
        subject_type = request.form.get("subject_type", "theory").strip().lower()
        if subject_type not in ("theory", "lab"):
            subject_type = "theory"
        if not name or not class_id or sem is None:
            flash("All fields required.", "danger")
            return redirect(url_for("admin_create_subject"))
        
        # teacher_ids is optional now
        teacher_id = teacher_ids[0] if teacher_ids else None
        
        conn = get_db()
        cls = conn.execute(
            "SELECT id, name, year, start_pin, end_pin, skip_numbers, additional_numbers FROM class_info WHERE id = ?",
            (class_id,),
        ).fetchone()
        conn.close()
        if not cls:
            flash("Invalid class.", "danger")
            return redirect(url_for("admin_create_subject"))
        excel_path = make_excel_path(cls["year"], cls["name"], name, subject_type)
        if os.path.exists(excel_path):
            flash("Subject already exists.", "danger")
            return redirect(url_for("admin_create_subject"))
        try:
            pin_list = get_pin_list(cls["start_pin"], cls["end_pin"], cls["skip_numbers"] or "", cls["additional_numbers"] or "")
            create_excel_file(excel_path, pin_list)
            conn = get_db()
            cur = conn.execute(
                "INSERT INTO subject (name, class, year, class_id, teacher_id, excel_path, sem, subject_type, is_oe) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0)",
                (name, cls["name"], cls["year"], class_id, teacher_id, excel_path, sem, subject_type),
            )
            subject_id = cur.lastrowid
            if teacher_ids:
                for tid in teacher_ids:
                    conn.execute(
                        "INSERT OR IGNORE INTO subject_access (subject_id, teacher_id) VALUES (?, ?)",
                        (subject_id, tid),
                    )
            conn.commit()
            conn.close()
            flash("Subject added.", "success")
            return redirect(url_for("admin_subjects"))
        except Exception as e:
            if os.path.exists(excel_path):
                try:
                    os.remove(excel_path)
                except OSError:
                    pass
            flash(f"Error adding subject.", "danger")
            return redirect(url_for("admin_subjects"))
    conn = get_db()
    teachers = conn.execute(
        "SELECT id, username FROM user WHERE role = 'teacher' ORDER BY username"
    ).fetchall()
    classes = conn.execute(
        "SELECT id, name, year, start_pin, end_pin, skip_numbers, additional_numbers FROM class_info ORDER BY year DESC, name"
    ).fetchall()
    conn.close()
    return render_template(
        "create_subject.html",
        teachers=teachers,
        classes=classes,
    )


def _sheet_name(name):
    """Excel sheet name: max 31 chars, no : \\ / ? * [ ]"""
    s = re.sub(r'[\:\\/?*\[\]]', "_", str(name)[:31])
    return s or "Sheet"


@app.route("/admin/report/generate", methods=["GET", "POST"])
@login_required(role="admin")
def admin_generate_report():
    if request.method == "POST":
        class_id = request.form.get("class_id", type=int)
        sem = request.form.get("sem", type=int)
        report_type = request.form.get("report_type", "full").strip().lower()
        report_format = request.form.get("report_format", "pdf").strip().lower()
        subject_id = request.form.get("subject_id", type=int)
        if class_id is None or sem is None:
            flash("Select class and sem.", "danger")
            return redirect(url_for("admin_generate_report"))
        if report_format not in ("pdf", "xlsx"):
            report_format = "pdf"
        conn = get_db()
        if report_type == "subject":
            if not subject_id:
                conn.close()
                flash("Select a subject for the consolidated report.", "danger")
                return redirect(url_for("admin_generate_report"))
            subjects = conn.execute(
                "SELECT id, name, excel_path, COALESCE(subject_type, 'theory') AS subject_type FROM subject WHERE id = ? AND class_id = ? AND sem = ?",
                (subject_id, class_id, sem),
            ).fetchall()
        else:
            subjects = conn.execute(
                "SELECT id, name, excel_path, COALESCE(subject_type, 'theory') AS subject_type FROM subject WHERE class_id = ? AND sem = ? ORDER BY CASE WHEN COALESCE(subject_type, 'theory') = 'theory' THEN 0 ELSE 1 END, name",
                (class_id, sem),
            ).fetchall()
        cls = conn.execute("SELECT name, year FROM class_info WHERE id = ?", (class_id,)).fetchone()
        conn.close()
        if not subjects:
            flash("No subjects found for this class and sem.", "warning")
            return redirect(url_for("admin_generate_report"))
        subject_data = []
        for sub in subjects:
            if not os.path.exists(sub["excel_path"]):
                subject_data.append((sub["name"], [], sub["subject_type"] or "theory"))
                continue
            src = openpyxl.load_workbook(sub["excel_path"], read_only=True, data_only=True)
            src_ws = src.active
            rows = list(src_ws.iter_rows(values_only=True))
            src.close()
            subject_data.append((sub["name"], rows, sub["subject_type"] or "theory"))
        if not subject_data or all(not rows for _n, rows, _t in subject_data):
            flash("No Excel data found for the selected class and sem.", "warning")
            return redirect(url_for("admin_generate_report"))
        max_rows = max(len(rows) for _n, rows, _t in subject_data if rows)
        out = openpyxl.Workbook()
        ws = out.active
        ws.title = "Report"
        cls_name = slug(cls["name"]) if cls else "class"
        class_name = cls["name"] if cls else ""
        year = cls["year"] if cls else ""

        def _cell(v):
            return "" if v is None else v

        def _safe_float(v, default=0.0):
            try:
                return float(v) if v not in (None, "") else default
            except (TypeError, ValueError):
                return default

        def _fill_formula_values(r):
            r = list(r)[:8] if r else [""] * 8
            while len(r) < 8:
                r.append("")
            m1 = _safe_float(r[2])
            m2 = _safe_float(r[4])
            a = _safe_float(r[6])
            if r[3] in (None, ""):
                r[3] = round(m1 / 30 * 20)
            if r[5] in (None, ""):
                r[5] = round(m2 / 30 * 20)
            if r[7] in (None, ""):
                t1 = r[3] if isinstance(r[3], (int, float)) else round(m1 / 30 * 20)
                t2 = r[5] if isinstance(r[5], (int, float)) else round(m2 / 30 * 20)
                r[7] = round((t1 + t2) / 2 + a, 2)
            return r

        def _build_pdf(table_data, title, subtitle_lines):
            buf = BytesIO()
            doc = SimpleDocTemplate(
                buf,
                pagesize=landscape(A4),
                leftMargin=24,
                rightMargin=24,
                topMargin=24,
                bottomMargin=24,
            )
            styles = getSampleStyleSheet()
            story = []
            if title:
                story.append(Paragraph(title, styles["Title"]))
            for line in subtitle_lines:
                story.append(Paragraph(line, styles["Normal"]))
            if subtitle_lines:
                story.append(Spacer(1, 12))
            table = Table(table_data, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]))
            story.append(table)
            doc.build(story)
            buf.seek(0)
            return buf

        if report_format == "pdf":
            subtitle = [f"Class: {class_name}", f"Semester: {sem}", f"Year: {year}"]
            if report_type == "final":
                header = ["S.No", "PIN Number"] + [n for n, _r, _t in subject_data]
                table_data = [header]
                for row_idx in range(1, max_rows):
                    sno, pin = "", ""
                    totals = []
                    for _sub_name, rows, _ in subject_data:
                        r = rows[row_idx] if row_idx < len(rows) else []
                        r = _fill_formula_values(r)
                        if not totals:
                            sno, pin = _cell(r[0]), _cell(r[1])
                        totals.append(_cell(r[7]) if len(r) > 7 else "")
                    table_data.append([sno, pin] + totals)
                title = "Final Transcript Report"
                buf = _build_pdf(table_data, title, subtitle)
                filename = f"final_report_{cls_name}_sem{sem}.pdf"
            elif report_type == "subject":
                sub_name = subject_data[0][0]
                header = [
                    "S.No",
                    "PIN Number",
                    "Mid-1",
                    "Mid-1 Total",
                    "Mid-2",
                    "Mid-2 Total",
                    "Assignment",
                    "Total Marks",
                ]
                table_data = [header]
                rows = subject_data[0][1]
                for row_idx in range(1, max_rows):
                    r = rows[row_idx] if row_idx < len(rows) else []
                    r = _fill_formula_values(r)
                    table_data.append([
                        _cell(r[0]), _cell(r[1]), _cell(r[2]), _cell(r[3]),
                        _cell(r[4]), _cell(r[5]), _cell(r[6]), _cell(r[7]),
                    ])
                title = "Subject Consolidated Report"
                subtitle = [f"Subject: {sub_name}"] + subtitle
                buf = _build_pdf(table_data, title, subtitle)
                filename = f"subject_report_{cls_name}_sem{sem}.pdf"
            else:
                header = ["S.No", "PIN Number"]
                for sub_name, _r, _t in subject_data:
                    header.extend([
                        f"{sub_name} Mid-1",
                        f"{sub_name} Mid-1 Total",
                        f"{sub_name} Mid-2",
                        f"{sub_name} Mid-2 Total",
                        f"{sub_name} Assignment",
                        f"{sub_name} Total",
                    ])
                table_data = [header]
                for row_idx in range(1, max_rows):
                    out_row = []
                    sno, pin = "", ""
                    for _sub_name, rows, _ in subject_data:
                        r = rows[row_idx] if row_idx < len(rows) else []
                        r = _fill_formula_values(r)
                        if not out_row:
                            sno, pin = _cell(r[0]), _cell(r[1])
                        out_row.extend([
                            _cell(r[2]), _cell(r[3]), _cell(r[4]),
                            _cell(r[5]), _cell(r[6]), _cell(r[7]),
                        ])
                    table_data.append([sno, pin] + out_row)
                title = "Comprehensive Academic Report"
                buf = _build_pdf(table_data, title, subtitle)
                filename = f"report_{cls_name}_sem{sem}.pdf"

            return send_file(buf, as_attachment=True, download_name=filename, mimetype="application/pdf")

        if report_type == "final":
            num_cols = 2 + len(subject_data)
            header_rows = 4
            icon_cols = 2
            second_header_row = header_rows + 1
            subject_names_row = header_rows + 2
            table_start_row = header_rows + 3
            theory_count = sum(1 for _n, _r, st in subject_data if (st or "").strip().lower() == "theory")
            lab_count = len(subject_data) - theory_count
            ws.merge_cells(start_row=1, start_column=1, end_row=header_rows, end_column=icon_cols)
            ws.merge_cells(start_row=1, start_column=icon_cols + 1, end_row=header_rows, end_column=num_cols)
            h1 = app.config.get("REPORT_HEADER_LINE1", "GAYATRI VIDYA PARISHAD COLLEGE FOR DEGREE AND PG COURSES (A)")
            h2 = app.config.get("REPORT_HEADER_LINE2", "ENGINEERING AND TECHNOLOGY PROGRAM (GVPT-292), RUSHIKONDA, VISAKHAPATNAM-530045")
            h3 = app.config.get("REPORT_HEADER_LINE3", "{class_name} SEMESTER {sem}").format(class_name=class_name, sem=sem)
            h4 = app.config.get("REPORT_HEADER_LINE4", "SESSIONAL MARKS for the Academic Year {year} ({class_name})").format(year=year, class_name=class_name)
            header_text = "\n".join([h1, h2, h3, h4])
            text_cell = ws.cell(row=1, column=icon_cols + 1, value=header_text)
            text_cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            text_cell.font = Font(bold=True)
            for r in range(1, header_rows + 1):
                ws.row_dimensions[r].height = 18
            ws.column_dimensions["A"].width = 10
            ws.column_dimensions["B"].width = 10
            icon_path = os.path.join(app.root_path, "static", "icon.png")
            if os.path.isfile(icon_path):
                try:
                    logo = XLImage(icon_path)
                    logo.width = 64
                    logo.height = 64
                    ws.add_image(logo, "A1")
                except Exception:
                    pass
            if theory_count > 0:
                ws.merge_cells(start_row=second_header_row, start_column=3, end_row=second_header_row, end_column=2 + theory_count)
                c = ws.cell(row=second_header_row, column=3, value="Theory")
                c.alignment = Alignment(horizontal="center")
                c.font = Font(bold=True)
            if lab_count > 0:
                ws.merge_cells(start_row=second_header_row, start_column=3 + theory_count, end_row=second_header_row, end_column=num_cols)
                c = ws.cell(row=second_header_row, column=3 + theory_count, value="Lab")
                c.alignment = Alignment(horizontal="center")
                c.font = Font(bold=True)
            ws.cell(row=subject_names_row, column=1, value="S.No").alignment = Alignment(horizontal="center")
            ws.cell(row=subject_names_row, column=2, value="PIN Number").alignment = Alignment(horizontal="center")
            for col_idx, (sub_name, _, _) in enumerate(subject_data, start=3):
                cell = ws.cell(row=subject_names_row, column=col_idx, value=sub_name)
                cell.alignment = Alignment(horizontal="center")
            for row_idx in range(1, max_rows):
                sno, pin = "", ""
                totals = []
                for sub_name, rows, _ in subject_data:
                    r = rows[row_idx] if row_idx < len(rows) else []
                    r = _fill_formula_values(r)
                    if not totals:
                        sno, pin = _cell(r[0]), _cell(r[1])
                    totals.append(_cell(r[7]) if len(r) > 7 else "")
                out_row = table_start_row + (row_idx - 1)
                ws.cell(row=out_row, column=1, value=sno)
                ws.cell(row=out_row, column=2, value=pin)
                for c, val in enumerate(totals, start=3):
                    ws.cell(row=out_row, column=c, value=val)
            filename = f"final_report_{cls_name}_sem{sem}.xlsx"
        elif report_type == "subject":
            ws.cell(row=1, column=1, value="S.No")
            ws.cell(row=1, column=2, value="PIN Number")
            headers = ["Mid-1", "Mid-1_Total", "Mid-2", "Mid-2_Total", "Assignment", "Total Marks"]
            for idx, h in enumerate(headers, start=3):
                ws.cell(row=1, column=idx, value=h)
            rows = subject_data[0][1]
            for row_idx in range(1, max_rows):
                r = rows[row_idx] if row_idx < len(rows) else []
                r = _fill_formula_values(r)
                ws.append([
                    _cell(r[0]), _cell(r[1]), _cell(r[2]), _cell(r[3]),
                    _cell(r[4]), _cell(r[5]), _cell(r[6]), _cell(r[7]),
                ])
            filename = f"subject_report_{cls_name}_sem{sem}.xlsx"
        else:
            ws.cell(row=1, column=1, value="S.No")
            ws.cell(row=1, column=2, value="PIN Number")
            sub_headers = ["Mid-1", "Mid-1_Total", "Mid-2", "Mid-2_Total", "Assignment", "Total Marks"]
            col = 3
            for sub_name, rows, _ in subject_data:
                start_col = col
                end_col = col + 5
                ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
                cell = ws.cell(row=1, column=start_col, value=sub_name)
                cell.alignment = Alignment(horizontal="center")
                for h in sub_headers:
                    ws.cell(row=2, column=col, value=h)
                    col += 1
            ws.cell(row=2, column=1, value="S.No")
            ws.cell(row=2, column=2, value="PIN Number")
            for row_idx in range(1, max_rows):
                out_row = []
                sno, pin = "", ""
                for sub_name, rows, _ in subject_data:
                    r = rows[row_idx] if row_idx < len(rows) else []
                    r = _fill_formula_values(r)
                    if not out_row:
                        sno, pin = _cell(r[0]), _cell(r[1])
                    out_row.extend([
                        _cell(r[2]), _cell(r[3]), _cell(r[4]),
                        _cell(r[5]), _cell(r[6]), _cell(r[7]),
                    ])
                ws.append([sno, pin] + out_row)
            filename = f"report_{cls_name}_sem{sem}.xlsx"

        buf = BytesIO()
        out.save(buf)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name=filename, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    conn = get_db()
    classes_rows = conn.execute(
        "SELECT id, name, year FROM class_info ORDER BY year DESC, name"
    ).fetchall()
    # Convert to dicts and add available semesters for each class
    classes = []
    for cls_row in classes_rows:
        cls = dict(cls_row)
        sems = conn.execute(
            "SELECT DISTINCT sem FROM subject WHERE class_id = ? ORDER BY sem",
            (cls["id"],)
        ).fetchall()
        cls["available_sems"] = sorted([s["sem"] for s in sems])
        classes.append(cls)
    subjects = conn.execute(
        "SELECT id, name, class_id, sem FROM subject ORDER BY name"
    ).fetchall()
    conn.close()
    return render_template("generate_report.html", classes=classes, subjects=subjects)


@app.route("/teacher")
@login_required(role="teacher")
def teacher_dashboard():
    conn = get_db()
    subjects = conn.execute("""
        SELECT DISTINCT s.id, s.name, s.class, s.year, s.sem, s.subject_type, s.is_oe, s.excel_path, s.created_at
        FROM subject s
        WHERE s.teacher_id = ? OR EXISTS (
            SELECT 1 FROM subject_access sa WHERE sa.subject_id = s.id AND sa.teacher_id = ?
        )
        ORDER BY s.year DESC, s.name
    """, (session["user_id"], session["user_id"])).fetchall()
    conn.close()
    return render_template("teacher_dashboard.html", subjects=subjects)


@app.route("/teacher/subject/<int:subject_id>/marks", methods=["GET", "POST"])
@login_required(role="teacher")
def teacher_marks(subject_id):
    conn = get_db()
    sub = conn.execute(
        "SELECT id, name, class, year, excel_path, teacher_id, class_id FROM subject WHERE id = ?",
        (subject_id,),
    ).fetchone()
    has_access = False
    if sub:
        has_access = sub["teacher_id"] == session["user_id"] or conn.execute(
            "SELECT 1 FROM subject_access WHERE subject_id = ? AND teacher_id = ?",
            (subject_id, session["user_id"]),
        ).fetchone() is not None
    conn.close()
    if not sub or not has_access:
        flash("Subject not found or access denied.", "danger")
        return redirect(url_for("teacher_dashboard"))
    excel_path = sub["excel_path"]
    if request.method == "POST":
        pins = request.form.getlist("pin")
        mid1 = request.form.getlist("mid_1")
        mid2 = request.form.getlist("mid_2")
        assignment = request.form.getlist("assignment")
        n = max(len(pins), len(mid1), len(mid2), len(assignment))

        def safe_float(val, default=0.0):
            try:
                return float((val or "").strip()) if val else default
            except (ValueError, TypeError):
                return default

        # Validate marks before saving
        errors = []
        for i in range(n):
            pin = (pins[i] if i < len(pins) else "").strip()
            m1_str = (mid1[i] if i < len(mid1) else "").strip()
            m2_str = (mid2[i] if i < len(mid2) else "").strip()
            asm_str = (assignment[i] if i < len(assignment) else "").strip()
            
            if m1_str:
                m1 = safe_float(m1_str)
                if m1 < 0 or m1 > 30:
                    errors.append(f"Row {i+1} ({pin}): Mid-I must be between 0 and 30")
            
            if m2_str:
                m2 = safe_float(m2_str)
                if m2 < 0 or m2 > 30:
                    errors.append(f"Row {i+1} ({pin}): Mid-II must be between 0 and 30")
            
            if asm_str:
                asm = safe_float(asm_str)
                if asm < 0 or asm > 10:
                    errors.append(f"Row {i+1} ({pin}): Assignment must be between 0 and 10")
        
        if errors:
            flash("Please enter correct marks. " + " | ".join(errors[:3]), "danger")
            return redirect(url_for("teacher_marks", subject_id=subject_id))

        try:
            wb = openpyxl.load_workbook(excel_path)
            ws = wb.active
            for i in range(n):
                row = i + 2
                f_mid1_t, f_mid2_t, f_total = _row_formulas(row)
                
                m1_val = safe_float(mid1[i] if i < len(mid1) else "")
                m2_val = safe_float(mid2[i] if i < len(mid2) else "")
                asm_val = safe_float(assignment[i] if i < len(assignment) else "")

                ws.cell(row=row, column=1, value=i + 1)
                ws.cell(row=row, column=2, value=(pins[i] if i < len(pins) else "").strip())
                ws.cell(row=row, column=3, value=m1_val if m1_val else "")
                ws.cell(row=row, column=4, value=f_mid1_t)
                ws.cell(row=row, column=5, value=m2_val if m2_val else "")
                ws.cell(row=row, column=6, value=f_mid2_t)
                ws.cell(row=row, column=7, value=asm_val if asm_val else "")
                ws.cell(row=row, column=8, value=f_total)
            wb.save(excel_path)
            flash("Marks saved to Excel.", "success")
        except Exception as e:
            flash(f"Error saving: {e}", "danger")
        return redirect(url_for("teacher_marks", subject_id=subject_id))
    if not os.path.exists(excel_path):
        pin_list = []
        if sub.get("class_id"):
            conn = get_db()
            cls = conn.execute(
                "SELECT start_pin, end_pin, skip_numbers, additional_numbers FROM class_info WHERE id = ?",
                (sub["class_id"],),
            ).fetchone()
            conn.close()
            if cls:
                pin_list = get_pin_list(cls["start_pin"], cls["end_pin"], cls["skip_numbers"] or "", cls["additional_numbers"] or "")
        create_excel_file(excel_path, pin_list)
    wb = openpyxl.load_workbook(excel_path, read_only=True)
    ws = wb.active
    data = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        row_list = list(row) if row else []
        data.append(_eval_row(row_list))
    wb.close()
    return render_template(
        "teacher_marks.html",
        subject=sub,
        rows=data,
    )


@app.route("/teacher/subject/<int:subject_id>/download")
@login_required(role="teacher")
def teacher_download_excel(subject_id):
    conn = get_db()
    sub = conn.execute(
        "SELECT excel_path, teacher_id FROM subject WHERE id = ?", (subject_id,)
    ).fetchone()
    has_access = False
    if sub:
        has_access = sub["teacher_id"] == session["user_id"] or conn.execute(
            "SELECT 1 FROM subject_access WHERE subject_id = ? AND teacher_id = ?",
            (subject_id, session["user_id"]),
        ).fetchone() is not None
    conn.close()
    if not sub or not has_access:
        flash("Access denied.", "danger")
        return redirect(url_for("teacher_dashboard"))
    return send_file(
        sub["excel_path"],
        as_attachment=True,
        download_name=os.path.basename(sub["excel_path"]),
    )


# Initialize DB on import (needed for gunicorn)
init_db()

if __name__ == "__main__":
    app.run(debug=False, host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), threaded=True)
