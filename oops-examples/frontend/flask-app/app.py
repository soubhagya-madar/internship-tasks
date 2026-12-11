from flask import (
    Flask, render_template, request, redirect,
    url_for, session, flash, jsonify, send_file
)
import sqlite3
import uuid
import os
import re
import logging
import csv
import qrcode

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

from io import StringIO, BytesIO
from functools import wraps
from datetime import datetime, date, timedelta

from werkzeug.security import generate_password_hash, check_password_hash
from flask_wtf.csrf import CSRFProtect

# ---------------- REPORTLAB PDF IMPORTS ----------------

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import (
    getSampleStyleSheet,
    ParagraphStyle
)
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    Image
)

from xml.sax.saxutils import escape



# ---------------- LOGGING CONFIGURATION ----------------

logging.basicConfig(
    filename="app.log",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)


# ---------------- FLASK CONFIGURATION ----------------

app = Flask(__name__)

app.secret_key = os.environ.get(
    "FLASK_SECRET_KEY",
    "book-my-seat-local-secret-key"
)

csrf = CSRFProtect(app)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATABASE = os.path.join(BASE_DIR, "users.db")


# ---------------- DATABASE CONNECTION ----------------

def connect_db():
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn



# ---------------- ADMIN ACCESS CHECK ----------------

def admin_required(function):

    @wraps(function)
    def wrapper(*args, **kwargs):

        if "user_id" not in session:
            return redirect(url_for("admin_login"))

        if session.get("role") != "admin":
            flash("Admin access required.", "error")
            return redirect(url_for("workspaces"))

        return function(*args, **kwargs)

    return wrapper





# ---------------- CREATE TABLES ----------------

def create_table():

    conn = connect_db()
    cursor = conn.cursor()

    try:

        # ---------------- USERS ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'user',
                is_active INTEGER NOT NULL DEFAULT 1
            )
        """)

        # ---------------- WORKSPACES ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS workspaces (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                workspace_name TEXT NOT NULL,
                location TEXT NOT NULL,
                is_active INTEGER NOT NULL DEFAULT 1,
                description TEXT,
                facilities TEXT,
                image TEXT
            )
        """)
                # ---------------- WORKSPACE BRANCHES ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS workspace_branches (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                workspace_id INTEGER NOT NULL,
                location TEXT NOT NULL,
                address TEXT,
                city TEXT,
                status TEXT NOT NULL DEFAULT 'Pending',
                is_primary INTEGER NOT NULL DEFAULT 0,
                submitted_by INTEGER,
                reviewed_by INTEGER,
                reviewed_at TEXT,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,

                FOREIGN KEY (workspace_id) REFERENCES workspaces(id),
                FOREIGN KEY (submitted_by) REFERENCES users(id),
                FOREIGN KEY (reviewed_by) REFERENCES users(id),

                UNIQUE(workspace_id, location)
            )
        """)
                # ---------------- ADD REJECTION REASON COLUMN ----------------

        branch_columns = [
            column["name"]
            for column in cursor.execute(
                "PRAGMA table_info(workspace_branches)"
            ).fetchall()
        ]

        if "rejection_reason" not in branch_columns:
            cursor.execute("""
                ALTER TABLE workspace_branches
                ADD COLUMN rejection_reason TEXT
            """)
        
                # ---------------- MIGRATE EXISTING LOCATIONS ----------------
        # Keep every existing workspace location as its primary branch.

        cursor.execute("""
            INSERT OR IGNORE INTO workspace_branches (
                workspace_id,
                location,
                city,
                status,
                is_primary
            )
            SELECT
                id,
                location,
                location,
                'Approved',
                1
            FROM workspaces
        """)

        # ---------------- WORKSPACE OWNER ASSIGNMENTS ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS workspace_owners (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                owner_id INTEGER NOT NULL,
                workspace_id INTEGER NOT NULL,

                FOREIGN KEY (owner_id) REFERENCES users(id),
                FOREIGN KEY (workspace_id) REFERENCES workspaces(id),

                UNIQUE(owner_id, workspace_id)
            )
        """)

        # ---------------- OPERATOR APPLICATIONS ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS owner_applications (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                phone TEXT NOT NULL,
                password TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'Pending',
                reviewed_by INTEGER,
                reviewed_at TEXT,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,

                FOREIGN KEY (reviewed_by) REFERENCES users(id)
            )
        """)

        # ---------------- OPERATOR APPLICATIONS ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS owner_applications (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                phone TEXT NOT NULL,
                password TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'Pending',
                reviewed_by INTEGER,
                reviewed_at TEXT,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,

                FOREIGN KEY (reviewed_by) REFERENCES users(id)
            )
        """)

        # ---------------- ADD OPERATOR REJECTION REASON ----------------

        application_columns = [
            column["name"]
            for column in cursor.execute(
                "PRAGMA table_info(owner_applications)"
            ).fetchall()
        ]

        if "rejection_reason" not in application_columns:
            cursor.execute("""
                ALTER TABLE owner_applications
                ADD COLUMN rejection_reason TEXT
            """)

        # ---------------- SEATS ----------------

        # ---------------- SEATS ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS seats (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                workspace_id INTEGER NOT NULL,
                seat_number TEXT NOT NULL,
                status TEXT DEFAULT 'Available',
                is_active INTEGER NOT NULL DEFAULT 1,

                FOREIGN KEY (workspace_id) REFERENCES workspaces(id)
            )
        """)

        # ---------------- BOOKINGS ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS bookings (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                seat_id INTEGER NOT NULL,
                booking_date TEXT NOT NULL,
                status TEXT DEFAULT 'Booked',

                FOREIGN KEY (user_id) REFERENCES users(id),
                FOREIGN KEY (seat_id) REFERENCES seats(id)
            )
        """)

        # ==================================================
        # NEW TABLE: WORKSPACE TIME SLOTS
        # Each workspace can have its own time slots.
        # ==================================================

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS time_slots (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                workspace_id INTEGER NOT NULL,
                slot_name TEXT NOT NULL,
                start_time TEXT NOT NULL,
                end_time TEXT NOT NULL,
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,

                FOREIGN KEY (workspace_id) REFERENCES workspaces(id)
            )
        """)

        # ==================================================
        # NEW TABLE: WORKSPACE BOOKING DATES
        # Owners can open or close individual dates.
        # ==================================================

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS workspace_booking_dates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                workspace_id INTEGER NOT NULL,
                booking_date TEXT NOT NULL,
                is_open INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,

                FOREIGN KEY (workspace_id) REFERENCES workspaces(id)
            )
        """)

               # ---------------- DATABASE MIGRATIONS ----------------

        migrations = {

            "users": [
                ("role", "TEXT NOT NULL DEFAULT 'user'"),
                ("is_active", "INTEGER NOT NULL DEFAULT 1")
            ],

            "workspaces": [
                ("is_active", "INTEGER NOT NULL DEFAULT 1"),
                ("description", "TEXT"),
                ("facilities", "TEXT"),
                ("image", "TEXT")
            ],

            "seats": [
                ("is_active", "INTEGER NOT NULL DEFAULT 1"),
                ("branch_id", "INTEGER")
            ],

            "time_slots": [
                ("branch_id", "INTEGER")
            ],

            "workspace_booking_dates": [
                ("branch_id", "INTEGER")
            ],

            "bookings": [
                ("booking_reference", "TEXT"),
                ("contact_name", "TEXT"),
                ("contact_phone", "TEXT"),
                ("contact_email", "TEXT"),
                ("reservation_date", "TEXT"),
                ("slot_number", "INTEGER"),
                ("check_in_time", "TEXT"),
                ("check_out_time", "TEXT"),
                ("checked_in_by", "TEXT"),
                ("checked_out_by", "TEXT"),
                ("time_slot_id", "INTEGER"),
                ("slot_name", "TEXT"),
                ("slot_start_time", "TEXT"),
                ("slot_end_time", "TEXT")
            ]
        }

        for table_name, columns_to_add in migrations.items():

            existing_columns = {
                row["name"]
                for row in cursor.execute(
                    f"PRAGMA table_info({table_name})"
                ).fetchall()
            }

            for column_name, column_definition in columns_to_add:

                if column_name not in existing_columns:

                    cursor.execute(
                        f"ALTER TABLE {table_name} "
                        f"ADD COLUMN {column_name} {column_definition}"
                    )

        # ---------------- ASSIGN EXISTING RECORDS TO PRIMARY BRANCH ----------------

        cursor.execute("""
            UPDATE seats
            SET branch_id = (
                SELECT id
                FROM workspace_branches
                WHERE workspace_id = seats.workspace_id
                  AND is_primary = 1
            )
            WHERE branch_id IS NULL
        """)

        cursor.execute("""
            UPDATE time_slots
            SET branch_id = (
                SELECT id
                FROM workspace_branches
                WHERE workspace_id = time_slots.workspace_id
                  AND is_primary = 1
            )
            WHERE branch_id IS NULL
        """)

        cursor.execute("""
            UPDATE workspace_booking_dates
            SET branch_id = (
                SELECT id
                FROM workspace_branches
                WHERE workspace_id = workspace_booking_dates.workspace_id
                  AND is_primary = 1
            )
            WHERE branch_id IS NULL
        """)


        # ---------------- BACKFILL OLD BOOKING TIMES ----------------
        # Preserve the original fixed-slot information for old bookings.

        cursor.execute("""
            UPDATE bookings
            SET
                slot_name = CASE slot_number
                    WHEN 1 THEN 'Morning'
                    WHEN 2 THEN 'Afternoon'
                    WHEN 3 THEN 'Evening'
                    ELSE slot_name
                END,

                slot_start_time = CASE slot_number
                    WHEN 1 THEN '09:00'
                    WHEN 2 THEN '12:00'
                    WHEN 3 THEN '15:00'
                    ELSE slot_start_time
                END,

                slot_end_time = CASE slot_number
                    WHEN 1 THEN '12:00'
                    WHEN 2 THEN '15:00'
                    WHEN 3 THEN '18:00'
                    ELSE slot_end_time
                END

            WHERE time_slot_id IS NULL
              AND slot_number IN (1, 2, 3)
              AND (
                  slot_name IS NULL
                  OR slot_start_time IS NULL
                  OR slot_end_time IS NULL
              )
        """)
        # ---------------- ONE OWNER PER WORKSPACE ----------------

        cursor.execute("""
    CREATE UNIQUE INDEX IF NOT EXISTS unique_workspace_owner
    ON workspace_owners(workspace_id)
""")

                       # ---------------- BRANCH-BASED UNIQUE SEAT ----------------

        cursor.execute("""
            DROP INDEX IF EXISTS unique_workspace_seat
        """)

        cursor.execute("""
            DROP INDEX IF EXISTS idx_unique_workspace_seat
        """)

        cursor.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS unique_branch_seat
            ON seats(branch_id, seat_number)
        """)

               # ---------------- BRANCH-BASED TIME SLOT INDEXES ----------------

        cursor.execute("""
            DROP INDEX IF EXISTS unique_workspace_slot_name
        """)

        cursor.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS unique_branch_slot_name
            ON time_slots(branch_id, slot_name)
        """)

        cursor.execute("""
            DROP INDEX IF EXISTS idx_time_slots_workspace
        """)

        cursor.execute("""
            CREATE INDEX IF NOT EXISTS idx_time_slots_branch
            ON time_slots(branch_id, is_active)
        """)

               # ---------------- BRANCH-BASED BOOKING DATE INDEX ----------------

        cursor.execute("""
            DROP INDEX IF EXISTS unique_workspace_booking_date
        """)

        cursor.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS unique_branch_booking_date
            ON workspace_booking_dates(branch_id, booking_date)
        """)

        # ---------------- DYNAMIC BOOKING INDEX ----------------

        cursor.execute("""
            CREATE INDEX IF NOT EXISTS idx_bookings_time_slot
            ON bookings(time_slot_id)
        """)
        # ---------------- UNIQUE DYNAMIC SEAT BOOKING ----------------

        cursor.execute("""
    CREATE UNIQUE INDEX IF NOT EXISTS unique_seat_date_time_slot
    ON bookings(seat_id, reservation_date, time_slot_id)
    WHERE status = 'Booked'
    AND reservation_date IS NOT NULL
    AND time_slot_id IS NOT NULL
""")

        # Remove older indexes that may prevent
        # booking a seat in a different time slot.

        cursor.execute("""
            DROP INDEX IF EXISTS one_active_booking_per_seat
        """)

        cursor.execute("""
            DROP INDEX IF EXISTS unique_active_seat_booking
        """)

        cursor.execute("""
            DROP INDEX IF EXISTS idx_one_active_booking
        """)

        # One active booking per seat, date and legacy slot.

        cursor.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS unique_seat_date_slot
            ON bookings(seat_id, reservation_date, slot_number)
            WHERE status = 'Booked'
            AND reservation_date IS NOT NULL
            AND slot_number IS NOT NULL
        """)

        
        # ---------------- SAMPLE WORKSPACES ----------------

        workspace_count = cursor.execute(
            "SELECT COUNT(*) FROM workspaces"
        ).fetchone()[0]

        if workspace_count == 0:

            sample_workspaces = [
                ("Tech Workspace", "Bangalore"),
                ("Training Room", "Belagavi"),
                ("Meeting Room", "Mysore")
            ]

            cursor.executemany("""
                INSERT INTO workspaces (workspace_name, location)
                VALUES (?, ?)
            """, sample_workspaces)

        # ---------------- ENSURE PRIMARY BRANCHES ----------------

        cursor.execute("""
            INSERT OR IGNORE INTO workspace_branches (
                workspace_id,
                location,
                city,
                status,
                is_primary
            )
            SELECT
                id,
                location,
                location,
                'Approved',
                1
            FROM workspaces
        """)

        # ---------------- SAMPLE SEATS ----------------

        workspaces_list = cursor.execute("""
            SELECT
                w.id,
                wb.id AS branch_id
            FROM workspaces w
            JOIN workspace_branches wb
                ON wb.workspace_id = w.id
            WHERE wb.is_primary = 1
        """).fetchall()

        for workspace in workspaces_list:

            for number in range(1, 6):

                cursor.execute("""
                    INSERT OR IGNORE INTO seats
                    (workspace_id, branch_id, seat_number, status)
                    VALUES (?, ?, ?, 'Available')
                """, (
                    workspace["id"],
                    workspace["branch_id"],
                    f"A{number}"
                ))


        # ---------------- STARTER TIME SLOTS ----------------
        # Give existing workspaces their current three slots.
        # Owners can manage these later.

        starter_slots = [
            ("Morning", "09:00", "12:00"),
            ("Afternoon", "12:00", "15:00"),
            ("Evening", "15:00", "18:00")
        ]

        for workspace in workspaces_list:

            for slot in starter_slots:

                cursor.execute("""
                    INSERT OR IGNORE INTO time_slots (
                        workspace_id,
                        branch_id,
                        slot_name,
                        start_time,
                        end_time
                    )
                    VALUES (?, ?, ?, ?, ?)
                """, (
                    workspace["id"],
                    workspace["branch_id"],
                    slot[0],
                    slot[1],
                    slot[2]
                ))
                        # ---------------- DEBUG SEAT COPY ----------------

        print("\n---------- SEAT COPY CHECK ----------")

        print("Approved non-primary branches:")

        branches = cursor.execute("""
            SELECT id, workspace_id, location, status, is_primary
            FROM workspace_branches
            WHERE status = 'Approved'
              AND is_primary = 0
        """).fetchall()

        for row in branches:
            print(dict(row))

        print("\nSeat table columns:")

        columns = cursor.execute("""
            PRAGMA table_info(seats)
        """).fetchall()

        for column in columns:
            print(dict(column))

        print("\nSeat table indexes:")

        indexes = cursor.execute("""
            PRAGMA index_list(seats)
        """).fetchall()

        for index in indexes:
            print(dict(index))

        print("------------------------------------\n")
                # ---------------- INDEX COLUMN CHECK ----------------

        print("\n---------- INDEX COLUMN CHECK ----------")

        for index_name in ["unique_branch_seat", "idx_unique_workspace_seat"]:

            index_columns = cursor.execute(
                f"PRAGMA index_info({index_name})"
            ).fetchall()

            print(index_name, [row["name"] for row in index_columns])

        print("----------------------------------------\n")
                        # ---------------- COPY SEATS TO APPROVED BRANCHES ----------------
        # Every approved branch gets its own seats.
        # Seat availability and bookings remain independent.

        cursor.execute("""
            INSERT OR IGNORE INTO seats (
                workspace_id,
                branch_id,
                seat_number,
                status,
                is_active
            )
            SELECT
                s.workspace_id,
                branch.id,
                s.seat_number,
                'Available',
                s.is_active
            FROM workspace_branches branch

            JOIN workspace_branches primary_branch
                ON primary_branch.workspace_id = branch.workspace_id
                AND primary_branch.is_primary = 1

            JOIN seats s
                ON s.branch_id = primary_branch.id

            WHERE branch.status = 'Approved'
              AND branch.is_primary = 0
        """)

        # ---------------- COPY TIME SLOTS TO APPROVED BRANCHES ----------------

        cursor.execute("""
            INSERT OR IGNORE INTO time_slots (
                workspace_id,
                branch_id,
                slot_name,
                start_time,
                end_time,
                is_active
            )
            SELECT
                ts.workspace_id,
                branch.id,
                ts.slot_name,
                ts.start_time,
                ts.end_time,
                ts.is_active
            FROM workspace_branches branch

            JOIN workspace_branches primary_branch
                ON primary_branch.workspace_id = branch.workspace_id
                AND primary_branch.is_primary = 1

            JOIN time_slots ts
                ON ts.branch_id = primary_branch.id

            WHERE branch.status = 'Approved'
              AND branch.is_primary = 0
        """)

        conn.commit()

        print("Database created successfully")

    except Exception:

        conn.rollback()
        logging.exception("Database setup failed")
        raise

    finally:

        conn.close()



# ---------------- REGISTER ----------------

@app.route("/register", methods=["GET", "POST"])
def register():

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not name or not email or not password:
            flash("Please fill all fields.", "error")
            return redirect(url_for("register"))

        if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
            flash("Please enter a valid email address.", "error")
            return redirect(url_for("register"))

        if len(password) < 6:
            flash("Password must contain at least 6 characters.", "error")
            return redirect(url_for("register"))

        hashed_password = generate_password_hash(password)
        conn = connect_db()

        try:

            existing_user = conn.execute("""
                SELECT id FROM users
                WHERE LOWER(email) = LOWER(?)
            """, (email,)).fetchone()

            if existing_user:
                flash("Email already registered. Please login.", "error")
                return redirect(url_for("user_login"))

            conn.execute("""
                INSERT INTO users (name, email, password, role, is_active)
                VALUES (?, ?, ?, 'user', 1)
            """, (name, email, hashed_password))

            conn.commit()
            flash("Registration successful. Please login.", "success")

        except sqlite3.IntegrityError:
            conn.rollback()
            flash("Email already registered.", "error")

        finally:
            conn.close()

        return redirect(url_for("user_login"))

    return render_template("register.html")



# ---------------- USER LOGIN ----------------

@app.route("/user-login", methods=["GET", "POST"])
def user_login():

    if request.method == "POST":

        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not email or not password:
            flash("Please enter both email and password.", "error")
            return render_template("user_login.html")

        conn = connect_db()

        try:
            user = conn.execute("""
                SELECT *
                FROM users
                WHERE LOWER(email) = LOWER(?)
                AND role = 'user'
            """, (email,)).fetchone()

        except sqlite3.Error:
            logging.exception("Database error during user login")
            flash("Unable to login. Please try again.", "error")
            return render_template("user_login.html")

        finally:
            conn.close()

        if user is None or not check_password_hash(user["password"], password):
            flash("Invalid email or password.", "error")
            return render_template("user_login.html")

        if "is_active" in user.keys() and user["is_active"] != 1:
            flash("Your account is inactive. Please contact the administrator.", "error")
            return render_template("user_login.html")

        session.clear()
        session["user_id"] = user["id"]
        session["user_name"] = user["name"]
        session["role"] = user["role"]

        logging.info("User login successful: ID %s", user["id"])

        return redirect(url_for("workspaces"))

    return render_template("user_login.html")


# ---------------- ADMIN LOGIN ----------------

@app.route("/admin-login", methods=["GET", "POST"])
def admin_login():

    if request.method == "POST":

        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not email or not password:
            flash("Please enter both email and password.", "error")
            return render_template("admin_login.html")

        conn = connect_db()

        try:
            user = conn.execute("""
                SELECT *
                FROM users
                WHERE LOWER(email) = LOWER(?)
                AND role = 'admin'
            """, (email,)).fetchone()

        except sqlite3.Error:
            logging.exception("Database error during admin login")
            flash("Unable to login. Please try again.", "error")
            return render_template("admin_login.html")

        finally:
            conn.close()

        if user is None or not check_password_hash(user["password"], password):
            flash("Invalid admin email or password.", "error")
            return render_template("admin_login.html")

        if "is_active" in user.keys() and user["is_active"] != 1:
            flash("Your account is inactive.", "error")
            return render_template("admin_login.html")

        session.clear()
        session["user_id"] = user["id"]
        session["user_name"] = user["name"]
        session["role"] = user["role"]

        logging.info("Admin login successful: ID %s", user["id"])

        return redirect(url_for("admin_dashboard"))

    return render_template("admin_login.html")

# ---------------- OWNER LOGIN ----------------

@app.route("/owner-login", methods=["GET", "POST"])
def owner_login():

    if request.method == "POST":

        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not email or not password:
            flash("Please enter both email and password.", "error")
            return render_template("owner_login.html")

        conn = connect_db()

        try:
            owner = conn.execute("""
                SELECT *
                FROM users
                WHERE LOWER(email) = LOWER(?)
                AND role = 'owner'
            """, (email,)).fetchone()

        except sqlite3.Error:
            logging.exception("Database error during owner login")
            flash("Unable to login. Please try again.", "error")
            return render_template("owner_login.html")

        finally:
            conn.close()

        if owner is None or not check_password_hash(
            owner["password"], password
        ):
            flash("Invalid owner email or password.", "error")
            return render_template("owner_login.html")

        if "is_active" in owner.keys() and owner["is_active"] != 1:
            flash(
                "Your account is inactive. Please contact the administrator.",
                "error"
            )
            return render_template("owner_login.html")

        session.clear()
        session["user_id"] = owner["id"]
        session["user_name"] = owner["name"]
        session["role"] = owner["role"]

        logging.info("Workspace Owner login successful: ID %s", owner["id"])

        return redirect(url_for("owner_dashboard"))

    return render_template("owner_login.html")

# ---------------- OPERATOR REGISTRATION ----------------

@app.route("/operator-register", methods=["GET", "POST"])
def operator_register():

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        phone = request.form.get("phone", "").strip()
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        # ---------------- VALIDATION ----------------

        if not all([name, email, phone, password, confirm_password]):
            flash("Please fill in all fields.", "error")
            return render_template("operator_register.html")

        if password != confirm_password:
            flash("Passwords do not match.", "error")
            return render_template("operator_register.html")

        if len(password) < 6:
            flash("Password must contain at least 6 characters.", "error")
            return render_template("operator_register.html")

        # ---------------- SAVE APPLICATION ----------------

        conn = connect_db()

        try:

            existing_user = conn.execute("""
                SELECT id
                FROM users
                WHERE LOWER(email) = ?
            """, (email,)).fetchone()

            existing_application = conn.execute("""
                SELECT id
                FROM owner_applications
                WHERE LOWER(email) = ?
            """, (email,)).fetchone()

            if existing_user or existing_application:
                flash("This email is already registered or an application already exists.", "error")
                return render_template("operator_register.html")

            hashed_password = generate_password_hash(password)

            cursor = conn.execute("""
                INSERT INTO owner_applications (
                    name,
                    email,
                    phone,
                    password,
                    status
                )
                VALUES (?, ?, ?, ?, 'Pending')
            """, (
                name,
                email,
                phone,
                hashed_password
            ))

            application_id = cursor.lastrowid

            conn.commit()

            session["new_operator_application_id"] = application_id
            session["new_operator_email"] = email

            flash(
                f"Registration submitted successfully! "
                f"Your Application ID is #{application_id}.",
                "success"
            )

            return redirect(
                url_for("operator_application_status")
            )

        except sqlite3.Error:

            conn.rollback()
            logging.exception("Operator registration database error")

            flash("Unable to submit registration. Please try again.", "error")

        finally:
            conn.close()

    return render_template("operator_register.html")
# ---------------- OPERATOR APPLICATION STATUS ----------------

@app.route("/operator-application-status", methods=["GET", "POST"])
def operator_application_status():

    application = None

    application_id_value = ""
    email_value = ""

    if request.method == "POST":

        application_id_value = request.form.get(
            "application_id", ""
        ).strip()

        email_value = request.form.get(
            "email", ""
        ).strip().lower()

    else:

        application_id_value = session.get(
            "new_operator_application_id", ""
        )

        email_value = session.get(
            "new_operator_email", ""
        ).lower()

    if application_id_value and email_value:

        if not str(application_id_value).isdigit():

            flash("Invalid Application ID.", "error")

        else:

            conn = connect_db()

            try:

                application = conn.execute("""
                    SELECT
                        oa.id,
                        oa.name,
                        oa.email,
                        oa.status,
                        oa.rejection_reason,
                        oa.created_at,
                        oa.reviewed_at,
                        w.workspace_name,
                        w.location

                    FROM owner_applications oa

                    LEFT JOIN users u
                        ON LOWER(u.email) = LOWER(oa.email)
                        AND u.role = 'owner'

                    LEFT JOIN workspace_owners wo
                        ON wo.owner_id = u.id

                    LEFT JOIN workspaces w
                        ON w.id = wo.workspace_id

                    WHERE oa.id = ?
                    AND LOWER(oa.email) = LOWER(?)
                """, (
                    int(application_id_value),
                    email_value
                )).fetchone()

                if not application:
                    flash(
                        "No application found with the provided details.",
                        "error"
                    )

            except sqlite3.Error:

                logging.exception(
                    "Operator application status error"
                )

                flash(
                    "Unable to check application status. Please try again.",
                    "error"
                )

            finally:
                conn.close()

    elif request.method == "POST":

        flash(
            "Please enter your Application ID and registered email.",
            "error"
        )

    return render_template(
        "operator_application_status.html",
        application=application,
        application_id_value=application_id_value,
        email_value=email_value
    )

# ---------------- OWNER DASHBOARD ----------------

@app.route("/owner")
def owner_dashboard():

    # Check Owner login
    if "user_id" not in session:
        return redirect(url_for("owner_login"))

    if session.get("role") != "owner":
        flash("Owner access required.", "error")

        if session.get("role") == "admin":
            return redirect(url_for("admin_dashboard"))

        return redirect(url_for("user_login"))

    owner_id = session["user_id"]

    conn = connect_db()

    # Current date and time
    today = date.today().isoformat()
    current_time = datetime.now().strftime("%H:%M")

    try:

        # ---------------- ASSIGNED WORKSPACE COUNT ----------------

        total_workspaces = conn.execute("""
            SELECT COUNT(*)
            FROM workspace_owners wo
            JOIN workspaces w ON wo.workspace_id = w.id
            WHERE wo.owner_id = ?
            AND w.is_active = 1
        """, (owner_id,)).fetchone()[0]

        # ---------------- TOTAL ACTIVE SEATS ----------------

        total_seats = conn.execute("""
            SELECT COUNT(*)
            FROM seats s
            JOIN workspace_owners wo
                ON s.workspace_id = wo.workspace_id
            JOIN workspaces w
                ON s.workspace_id = w.id
            WHERE wo.owner_id = ?
            AND s.is_active = 1
            AND w.is_active = 1
        """, (owner_id,)).fetchone()[0]

        # ---------------- AVAILABLE SEATS ----------------

        available_seats = conn.execute("""
            SELECT COUNT(*)
            FROM seats s
            JOIN workspace_owners wo
                ON s.workspace_id = wo.workspace_id
            JOIN workspaces w
                ON s.workspace_id = w.id

            WHERE wo.owner_id = ?
            AND s.is_active = 1
            AND w.is_active = 1

            AND NOT EXISTS (
                SELECT 1
                FROM bookings b
                WHERE b.seat_id = s.id
                AND b.status = 'Booked'
                AND (
                    b.reservation_date > ?
                    OR (
                        b.reservation_date = ?
                        AND (
                            (b.slot_number = 1 AND ? < '12:00')
                            OR
                            (b.slot_number = 2 AND ? < '15:00')
                            OR
                            (b.slot_number = 3 AND ? < '18:00')
                        )
                    )
                )
            )
        """, (
            owner_id,
            today,
            today,
            current_time,
            current_time,
            current_time
        )).fetchone()[0]

        # ---------------- BOOKED SEATS ----------------

        booked_seats = conn.execute("""
            SELECT COUNT(*)
            FROM seats s
            JOIN workspace_owners wo
                ON s.workspace_id = wo.workspace_id
            JOIN workspaces w
                ON s.workspace_id = w.id

            WHERE wo.owner_id = ?
            AND s.is_active = 1
            AND w.is_active = 1

            AND EXISTS (
                SELECT 1
                FROM bookings b
                WHERE b.seat_id = s.id
                AND b.status = 'Booked'
                AND (
                    b.reservation_date > ?
                    OR (
                        b.reservation_date = ?
                        AND (
                            (b.slot_number = 1 AND ? < '12:00')
                            OR
                            (b.slot_number = 2 AND ? < '15:00')
                            OR
                            (b.slot_number = 3 AND ? < '18:00')
                        )
                    )
                )
            )
        """, (
            owner_id,
            today,
            today,
            current_time,
            current_time,
            current_time
        )).fetchone()[0]

        # ---------------- BOOKING COUNTS ----------------

        total_bookings = conn.execute("""
            SELECT COUNT(DISTINCT b.booking_reference)
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspace_owners wo
                ON s.workspace_id = wo.workspace_id
            WHERE wo.owner_id = ?
            AND b.booking_reference IS NOT NULL
        """, (owner_id,)).fetchone()[0]

        # ---------------- CURRENT ACTIVE BOOKINGS ----------------

        active_bookings = conn.execute("""
            SELECT COUNT(DISTINCT b.booking_reference)
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspace_owners wo
                ON s.workspace_id = wo.workspace_id

            WHERE wo.owner_id = ?
            AND b.status = 'Booked'
            AND b.booking_reference IS NOT NULL
            AND (
                b.reservation_date > ?
                OR (
                    b.reservation_date = ?
                    AND (
                        (b.slot_number = 1 AND ? < '12:00')
                        OR
                        (b.slot_number = 2 AND ? < '15:00')
                        OR
                        (b.slot_number = 3 AND ? < '18:00')
                    )
                )
            )
        """, (
            owner_id,
            today,
            today,
            current_time,
            current_time,
            current_time
        )).fetchone()[0]

        # ---------------- CANCELLED BOOKINGS ----------------

        cancelled_bookings = conn.execute("""
            SELECT COUNT(DISTINCT b.booking_reference)
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspace_owners wo
                ON s.workspace_id = wo.workspace_id
            WHERE wo.owner_id = ?
            AND b.status = 'Cancelled'
            AND b.booking_reference IS NOT NULL
        """, (owner_id,)).fetchone()[0]

        # ---------------- SEAT AVAILABILITY ----------------

        seat_availability_percent = (
            round((available_seats / total_seats) * 100)
            if total_seats > 0 else 0
        )

        booked_seat_percent = (
            round((booked_seats / total_seats) * 100)
            if total_seats > 0 else 0
        )

        # ---------------- ASSIGNED WORKSPACES ----------------

        assigned_workspaces = conn.execute("""
            SELECT
                w.id,
                w.workspace_name,
                w.location,
                w.description,
                w.facilities,

                COUNT(DISTINCT s.id) AS total_seats,

                COUNT(DISTINCT CASE
                    WHEN NOT EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?
                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN s.id
                END) AS available_seats,

                COUNT(DISTINCT CASE
                    WHEN EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?
                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN s.id
                END) AS booked_seats

            FROM workspace_owners wo

            JOIN workspaces w
                ON wo.workspace_id = w.id

            LEFT JOIN seats s
                ON w.id = s.workspace_id
                AND s.is_active = 1

            WHERE wo.owner_id = ?
            AND w.is_active = 1

            GROUP BY
                w.id,
                w.workspace_name,
                w.location,
                w.description,
                w.facilities

            ORDER BY w.workspace_name
        """, (
            today, today, current_time, current_time, current_time,
            today, today, current_time, current_time, current_time,
            owner_id
        )).fetchall()

        # ---------------- RECENT BOOKINGS ----------------

        recent_bookings = conn.execute("""
            SELECT
                b.booking_reference,
                MAX(b.reservation_date) AS reservation_date,
                MAX(b.slot_number) AS slot_number,
                MAX(b.status) AS status,
                MAX(u.name) AS user_name,
                MAX(w.workspace_name) AS workspace_name,
                GROUP_CONCAT(DISTINCT s.seat_number) AS seat_numbers,
                MAX(b.id) AS latest_id

            FROM bookings b

            JOIN users u
                ON b.user_id = u.id

            JOIN seats s
                ON b.seat_id = s.id

            JOIN workspaces w
                ON s.workspace_id = w.id

            JOIN workspace_owners wo
                ON w.id = wo.workspace_id

            WHERE wo.owner_id = ?
            AND b.booking_reference IS NOT NULL

            GROUP BY b.booking_reference

            ORDER BY latest_id DESC

            LIMIT 6
        """, (owner_id,)).fetchall()

        # ---------------- 7-DAY BOOKING TREND ----------------

        today_date = date.today()
        start_date = today_date - timedelta(days=6)

        trend_rows = conn.execute("""
            SELECT
                b.reservation_date,
                COUNT(DISTINCT b.booking_reference) AS total

            FROM bookings b

            JOIN seats s
                ON b.seat_id = s.id

            JOIN workspace_owners wo
                ON s.workspace_id = wo.workspace_id

            WHERE wo.owner_id = ?
            AND b.reservation_date BETWEEN ? AND ?
            AND b.booking_reference IS NOT NULL

            GROUP BY b.reservation_date
        """, (
            owner_id,
            start_date.isoformat(),
            today_date.isoformat()
        )).fetchall()

        booking_counts = {
            row["reservation_date"]: row["total"]
            for row in trend_rows
        }

        booking_trend = []

        for day_offset in range(6, -1, -1):

            current_day = today_date - timedelta(days=day_offset)
            day_key = current_day.isoformat()

            booking_trend.append({
                "label": current_day.strftime("%d %b"),
                "count": booking_counts.get(day_key, 0)
            })

        max_daily_bookings = max(
            [item["count"] for item in booking_trend] + [1]
        )

        for item in booking_trend:
            item["height"] = round(
                (item["count"] / max_daily_bookings) * 100
            )

    except sqlite3.Error:

        logging.exception("Owner dashboard database error")
        flash("Unable to load Owner Dashboard.", "error")
        return redirect(url_for("owner_login"))

    finally:
        conn.close()

    return render_template(
        "owner_dashboard.html",
        owner_name=session.get("user_name"),
        total_workspaces=total_workspaces,
        total_seats=total_seats,
        available_seats=available_seats,
        booked_seats=booked_seats,
        total_bookings=total_bookings,
        active_bookings=active_bookings,
        cancelled_bookings=cancelled_bookings,
        seat_availability_percent=seat_availability_percent,
        booked_seat_percent=booked_seat_percent,
        assigned_workspaces=assigned_workspaces,
        recent_bookings=recent_bookings,
        booking_trend=booking_trend
    )

# ---------------- OWNER MANAGE LOCATIONS ----------------

@app.route("/owner/workspace/<int:workspace_id>/locations", methods=["GET", "POST"])
def owner_manage_locations(workspace_id):

    if "user_id" not in session:
        return redirect(url_for("owner_login"))

    if session.get("role") != "owner":
        flash("Owner access required.", "error")
        return redirect(url_for("owner_dashboard"))

    owner_id = session["user_id"]
    conn = connect_db()

    try:
        workspace = conn.execute("""
            SELECT w.*
            FROM workspaces w
            JOIN workspace_owners wo
                ON wo.workspace_id = w.id
            WHERE w.id = ?
              AND wo.owner_id = ?
              AND w.is_active = 1
        """, (workspace_id, owner_id)).fetchone()

        if workspace is None:
            flash("Workspace not found or not assigned to you.", "error")
            return redirect(url_for("owner_workspaces"))

        if request.method == "POST":

            location = request.form.get("location", "").strip()
            city = request.form.get("city", "").strip()
            address = request.form.get("address", "").strip()

            if not location or not city:
                flash("Location and city are required.", "error")

            else:
                try:
                    conn.execute("""
                        INSERT INTO workspace_branches (
                            workspace_id,
                            location,
                            city,
                            address,
                            status,
                            is_primary,
                            submitted_by
                        )
                        VALUES (?, ?, ?, ?, 'Pending', 0, ?)
                    """, (
                        workspace_id,
                        location,
                        city,
                        address,
                        owner_id
                    ))

                    conn.commit()
                    flash("New location submitted for admin approval.", "success")

                except sqlite3.IntegrityError:
                    conn.rollback()
                    flash("This location already exists for this workspace.", "error")

        branches = conn.execute("""
            SELECT *
            FROM workspace_branches
            WHERE workspace_id = ?
            ORDER BY is_primary DESC, id ASC
        """, (workspace_id,)).fetchall()
        print("\n---------- OWNER BRANCH DEBUG ----------")

        for branch in branches:
            print("Location:", branch["location"])
            print("Status:", branch["status"])
            print("Rejection Reason:", repr(branch["rejection_reason"]))

            print("----------------------------------------\n")
        
    except sqlite3.Error:
        logging.exception("Owner manage locations error")
        flash("Unable to manage workspace locations.", "error")
        return redirect(url_for("owner_workspaces"))

    finally:
        conn.close()

    return render_template(
        "owner_manage_locations.html",
        workspace=workspace,
        branches=branches,
        owner_name=session.get("user_name")
    )

  
# ---------------- OWNER ASSIGNED WORKSPACES ----------------

@app.route("/owner/workspaces")
def owner_workspaces():

    # Check Owner login
    if "user_id" not in session:
        return redirect(url_for("owner_login"))

    if session.get("role") != "owner":
        flash("Owner access required.", "error")

        if session.get("role") == "admin":
            return redirect(url_for("admin_dashboard"))

        return redirect(url_for("user_login"))

    owner_id = session["user_id"]
    conn = connect_db()

    today = date.today().isoformat()
    current_time = datetime.now().strftime("%H:%M")

    try:
        workspaces = conn.execute("""
            SELECT
                w.id,
                w.workspace_name,
                w.location,
                w.description,
                w.facilities,

                COUNT(DISTINCT s.id) AS total_seats,

                COUNT(DISTINCT CASE
                    WHEN NOT EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?
                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN s.id
                END) AS available_seats,

                COUNT(DISTINCT CASE
                    WHEN EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?
                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN s.id
                END) AS booked_seats

            FROM workspace_owners wo

            JOIN workspaces w
                ON wo.workspace_id = w.id

            LEFT JOIN seats s
                ON w.id = s.workspace_id
                AND s.is_active = 1

            WHERE wo.owner_id = ?
            AND w.is_active = 1

            GROUP BY
                w.id,
                w.workspace_name,
                w.location,
                w.description,
                w.facilities

            ORDER BY w.workspace_name ASC

        """, (
            today, today, current_time, current_time, current_time,
            today, today, current_time, current_time, current_time,
            owner_id
        )).fetchall()

    except sqlite3.Error:
        logging.exception("Owner workspace list error")
        flash("Unable to load assigned workspaces.", "error")
        return redirect(url_for("owner_dashboard"))

    finally:
        conn.close()

    return render_template(
        "owner_workspaces.html",
        workspaces=workspaces,
        owner_name=session.get("user_name")
    )


# ---------------- OWNER MANAGE TIME SLOTS ----------------

@app.route(
    "/owner/workspace/<int:workspace_id>/time-slots",
    methods=["GET", "POST"]
)
def owner_time_slots(workspace_id):

    if "user_id" not in session:
        return redirect(url_for("owner_login"))

    if session.get("role") != "owner":
        flash("Owner access required.", "error")

        if session.get("role") == "admin":
            return redirect(url_for("admin_dashboard"))

        return redirect(url_for("user_login"))

    owner_id = session["user_id"]
    conn = connect_db()

    try:

        # Verify workspace ownership
        workspace = conn.execute("""
            SELECT w.id, w.workspace_name, w.location
            FROM workspaces w
            JOIN workspace_owners wo
                ON w.id = wo.workspace_id
            WHERE w.id = ?
              AND wo.owner_id = ?
              AND w.is_active = 1
        """, (workspace_id, owner_id)).fetchone()

        if workspace is None:
            flash("You do not have access to this workspace.", "error")
            return redirect(url_for("owner_workspaces"))

        # Load approved locations
        branches = conn.execute("""
            SELECT id, location, address, city, is_primary
            FROM workspace_branches
            WHERE workspace_id = ?
              AND status = 'Approved'
            ORDER BY is_primary DESC, location ASC
        """, (workspace_id,)).fetchall()

        if not branches:
            flash("No approved locations are available.", "error")
            return redirect(url_for("owner_workspaces"))

        # Get selected location
        if request.method == "POST":
            selected_branch_id = request.form.get("branch_id", type=int)
        else:
            selected_branch_id = request.args.get("branch_id", type=int)

        branch = next(
            (item for item in branches if item["id"] == selected_branch_id),
            None
        )

        if branch is None:
            branch = branches[0]
            selected_branch_id = branch["id"]

        # ---------------- HANDLE FORM SUBMISSION ----------------

        if request.method == "POST":

            action = request.form.get("action", "").strip()

            # ---------------- ADD TIME SLOT ----------------

            if action == "add":

                slot_name = request.form.get("slot_name", "").strip()
                start_time = request.form.get("start_time", "").strip()
                end_time = request.form.get("end_time", "").strip()

                if not slot_name or not start_time or not end_time:
                    flash("Please fill in all time slot fields.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                if len(slot_name) > 50:
                    flash("Slot name cannot exceed 50 characters.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                try:
                    start_obj = datetime.strptime(start_time, "%H:%M")
                    end_obj = datetime.strptime(end_time, "%H:%M")
                except ValueError:
                    flash("Please enter valid start and end times.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                if start_obj >= end_obj:
                    flash("End time must be later than start time.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                # Check duplicate slot name within this location
                duplicate_name = conn.execute("""
                    SELECT id
                    FROM time_slots
                    WHERE workspace_id = ?
                      AND branch_id = ?
                      AND LOWER(slot_name) = LOWER(?)
                """, (
                    workspace_id,
                    selected_branch_id,
                    slot_name
                )).fetchone()

                if duplicate_name:
                    flash("A slot with this name already exists in this location.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                # Check overlapping active slots within this location
                overlap = conn.execute("""
                    SELECT id
                    FROM time_slots
                    WHERE workspace_id = ?
                      AND branch_id = ?
                      AND is_active = 1
                      AND start_time < ?
                      AND end_time > ?
                """, (
                    workspace_id,
                    selected_branch_id,
                    end_time,
                    start_time
                )).fetchone()

                if overlap:
                    flash("This time overlaps with another active slot.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                conn.execute("""
                    INSERT INTO time_slots (
                        workspace_id,
                        branch_id,
                        slot_name,
                        start_time,
                        end_time,
                        is_active
                    )
                    VALUES (?, ?, ?, ?, ?, 1)
                """, (
                    workspace_id,
                    selected_branch_id,
                    slot_name,
                    start_time,
                    end_time
                ))

                conn.commit()
                flash("Time slot added successfully.", "success")

                return redirect(url_for(
                    "owner_time_slots",
                    workspace_id=workspace_id,
                    branch_id=selected_branch_id
                ))

            # ---------------- EDIT TIME SLOT ----------------

            elif action == "update":

                slot_id = request.form.get("slot_id", type=int)
                slot_name = request.form.get("slot_name", "").strip()
                start_time = request.form.get("start_time", "").strip()
                end_time = request.form.get("end_time", "").strip()

                if not slot_id or not slot_name or not start_time or not end_time:
                    flash("Please provide all required slot details.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                if len(slot_name) > 50:
                    flash("Slot name cannot exceed 50 characters.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                try:
                    start_obj = datetime.strptime(start_time, "%H:%M")
                    end_obj = datetime.strptime(end_time, "%H:%M")
                except ValueError:
                    flash("Please enter valid start and end times.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                if start_obj >= end_obj:
                    flash("End time must be later than start time.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                # Confirm slot belongs to this location
                existing_slot = conn.execute("""
                    SELECT *
                    FROM time_slots
                    WHERE id = ?
                      AND workspace_id = ?
                      AND branch_id = ?
                """, (
                    slot_id,
                    workspace_id,
                    selected_branch_id
                )).fetchone()

                if existing_slot is None:
                    flash("Time slot not found.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                # Protect existing booking history
                existing_bookings = conn.execute("""
                    SELECT COUNT(*) AS total
                    FROM bookings
                    WHERE time_slot_id = ?
                """, (slot_id,)).fetchone()["total"]

                if existing_bookings > 0:
                    flash(
                        "This slot has booking history and cannot be edited. "
                        "Deactivate it and create a new slot instead.",
                        "error"
                    )
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                # Check duplicate name within this location
                duplicate_name = conn.execute("""
                    SELECT id
                    FROM time_slots
                    WHERE workspace_id = ?
                      AND branch_id = ?
                      AND LOWER(slot_name) = LOWER(?)
                      AND id != ?
                """, (
                    workspace_id,
                    selected_branch_id,
                    slot_name,
                    slot_id
                )).fetchone()

                if duplicate_name:
                    flash("Another slot already uses this name in this location.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                # Check overlapping active slots within this location
                overlap = conn.execute("""
                    SELECT id
                    FROM time_slots
                    WHERE workspace_id = ?
                      AND branch_id = ?
                      AND is_active = 1
                      AND id != ?
                      AND start_time < ?
                      AND end_time > ?
                """, (
                    workspace_id,
                    selected_branch_id,
                    slot_id,
                    end_time,
                    start_time
                )).fetchone()

                if overlap:
                    flash("This time overlaps with another active slot.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                conn.execute("""
                    UPDATE time_slots
                    SET slot_name = ?,
                        start_time = ?,
                        end_time = ?
                    WHERE id = ?
                      AND workspace_id = ?
                      AND branch_id = ?
                """, (
                    slot_name,
                    start_time,
                    end_time,
                    slot_id,
                    workspace_id,
                    selected_branch_id
                ))

                conn.commit()
                flash("Time slot updated successfully.", "success")

                return redirect(url_for(
                    "owner_time_slots",
                    workspace_id=workspace_id,
                    branch_id=selected_branch_id
                ))

            # ---------------- ACTIVATE / DEACTIVATE SLOT ----------------

            elif action == "toggle":

                slot_id = request.form.get("slot_id", type=int)

                if not slot_id:
                    flash("Invalid time slot.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                slot = conn.execute("""
                    SELECT *
                    FROM time_slots
                    WHERE id = ?
                      AND workspace_id = ?
                      AND branch_id = ?
                """, (
                    slot_id,
                    workspace_id,
                    selected_branch_id
                )).fetchone()

                if slot is None:
                    flash("Time slot not found.", "error")
                    return redirect(url_for(
                        "owner_time_slots",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                new_status = 0 if slot["is_active"] == 1 else 1

                # Check overlap before reactivating
                if new_status == 1:

                    overlap = conn.execute("""
                        SELECT id
                        FROM time_slots
                        WHERE workspace_id = ?
                          AND branch_id = ?
                          AND is_active = 1
                          AND id != ?
                          AND start_time < ?
                          AND end_time > ?
                    """, (
                        workspace_id,
                        selected_branch_id,
                        slot_id,
                        slot["end_time"],
                        slot["start_time"]
                    )).fetchone()

                    if overlap:
                        flash(
                            "Cannot activate this slot because its time "
                            "overlaps with another active slot.",
                            "error"
                        )
                        return redirect(url_for(
                            "owner_time_slots",
                            workspace_id=workspace_id,
                            branch_id=selected_branch_id
                        ))

                conn.execute("""
                    UPDATE time_slots
                    SET is_active = ?
                    WHERE id = ?
                      AND workspace_id = ?
                      AND branch_id = ?
                """, (
                    new_status,
                    slot_id,
                    workspace_id,
                    selected_branch_id
                ))

                conn.commit()

                if new_status == 1:
                    flash("Time slot activated successfully.", "success")
                else:
                    flash("Time slot deactivated successfully.", "success")

                return redirect(url_for(
                    "owner_time_slots",
                    workspace_id=workspace_id,
                    branch_id=selected_branch_id
                ))

            else:
                flash("Invalid action.", "error")
                return redirect(url_for(
                    "owner_time_slots",
                    workspace_id=workspace_id,
                    branch_id=selected_branch_id
                ))

        # ---------------- LOAD TIME SLOTS ----------------

        time_slots = conn.execute("""
            SELECT
                ts.*,
                (
                    SELECT COUNT(*)
                    FROM bookings b
                    WHERE b.time_slot_id = ts.id
                ) AS booking_count
            FROM time_slots ts
            WHERE ts.workspace_id = ?
              AND ts.branch_id = ?
            ORDER BY ts.start_time ASC
        """, (
            workspace_id,
            selected_branch_id
        )).fetchall()

        return render_template(
            "owner_time_slots.html",
            workspace=workspace,
            branches=branches,
            branch=branch,
            time_slots=time_slots,
            owner_name=session.get("user_name")
        )

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Owner time slot management error")
        flash("Unable to manage time slots. Please try again.", "error")
        return redirect(url_for("owner_workspaces"))

    finally:
        conn.close()


# ---------------- OWNER MANAGE BOOKING DATES ----------------

@app.route(
    "/owner/workspace/<int:workspace_id>/booking-dates",
    methods=["GET", "POST"]
)
def owner_booking_dates(workspace_id):

    if "user_id" not in session:
        return redirect(url_for("owner_login"))

    if session.get("role") != "owner":
        flash("Owner access required.", "error")
        if session.get("role") == "admin":
            return redirect(url_for("admin_dashboard"))
        return redirect(url_for("user_login"))

    owner_id = session["user_id"]
    today = date.today().isoformat()
    conn = connect_db()

    try:
        workspace = conn.execute("""
            SELECT w.id, w.workspace_name, w.location
            FROM workspaces w
            JOIN workspace_owners wo ON w.id = wo.workspace_id
            WHERE w.id = ? AND wo.owner_id = ? AND w.is_active = 1
        """, (workspace_id, owner_id)).fetchone()

        if workspace is None:
            flash("You do not have access to this workspace.", "error")
            return redirect(url_for("owner_workspaces"))

        branches = conn.execute("""
            SELECT id, location, address, city, is_primary
            FROM workspace_branches
            WHERE workspace_id = ? AND status = 'Approved'
            ORDER BY is_primary DESC, location ASC
        """, (workspace_id,)).fetchall()

        if not branches:
            flash("No approved locations are available.", "error")
            return redirect(url_for("owner_workspaces"))

        if request.method == "POST":
            selected_branch_id = request.form.get("branch_id", type=int)
        else:
            selected_branch_id = request.args.get("branch_id", type=int)

        branch = next(
            (item for item in branches if item["id"] == selected_branch_id),
            None
        )

        if branch is None:
            branch = branches[0]
            selected_branch_id = branch["id"]

        if request.method == "POST":

            action = request.form.get("action", "").strip()

            if action == "add":

                booking_date = request.form.get("booking_date", "").strip()

                try:
                    selected_date = datetime.strptime(
                        booking_date, "%Y-%m-%d"
                    ).date()

                    if selected_date.isoformat() < today:
                        flash("Past dates cannot be added.", "error")
                        return redirect(url_for(
                            "owner_booking_dates",
                            workspace_id=workspace_id,
                            branch_id=selected_branch_id
                        ))

                except ValueError:
                    flash("Please select a valid booking date.", "error")
                    return redirect(url_for(
                        "owner_booking_dates",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                existing_date = conn.execute("""
                    SELECT id
                    FROM workspace_booking_dates
                    WHERE workspace_id = ?
                      AND branch_id = ?
                      AND booking_date = ?
                """, (
                    workspace_id,
                    selected_branch_id,
                    booking_date
                )).fetchone()

                if existing_date:
                    flash("This date already exists for this location.", "error")
                else:
                    conn.execute("""
                        INSERT INTO workspace_booking_dates
                            (workspace_id, branch_id, booking_date, is_open)
                        VALUES (?, ?, ?, 1)
                    """, (
                        workspace_id,
                        selected_branch_id,
                        booking_date
                    ))

                    conn.commit()
                    flash("Booking date added successfully.", "success")

                return redirect(url_for(
                    "owner_booking_dates",
                    workspace_id=workspace_id,
                    branch_id=selected_branch_id
                ))

            elif action == "toggle":

                date_id = request.form.get("date_id", type=int)

                date_record = conn.execute("""
                    SELECT *
                    FROM workspace_booking_dates
                    WHERE id = ?
                      AND workspace_id = ?
                      AND branch_id = ?
                """, (
                    date_id,
                    workspace_id,
                    selected_branch_id
                )).fetchone()

                if date_record is None:
                    flash("Booking date not found.", "error")
                    return redirect(url_for(
                        "owner_booking_dates",
                        workspace_id=workspace_id,
                        branch_id=selected_branch_id
                    ))

                if date_record["is_open"] == 1:

                    booking_count = conn.execute("""
                        SELECT COUNT(*)
                        FROM bookings b
                        JOIN seats s ON b.seat_id = s.id
                        WHERE s.workspace_id = ?
                          AND s.branch_id = ?
                          AND b.reservation_date = ?
                          AND b.status = 'Booked'
                    """, (
                        workspace_id,
                        selected_branch_id,
                        date_record["booking_date"]
                    )).fetchone()[0]

                    if booking_count > 0:
                        flash(
                            "This date cannot be closed because it has existing bookings.",
                            "error"
                        )
                        return redirect(url_for(
                            "owner_booking_dates",
                            workspace_id=workspace_id,
                            branch_id=selected_branch_id
                        ))

                new_status = 0 if date_record["is_open"] == 1 else 1

                conn.execute("""
                    UPDATE workspace_booking_dates
                    SET is_open = ?
                    WHERE id = ?
                      AND workspace_id = ?
                      AND branch_id = ?
                """, (
                    new_status,
                    date_id,
                    workspace_id,
                    selected_branch_id
                ))

                conn.commit()

                if new_status == 1:
                    flash("Booking date opened successfully.", "success")
                else:
                    flash("Booking date closed successfully.", "success")

                return redirect(url_for(
                    "owner_booking_dates",
                    workspace_id=workspace_id,
                    branch_id=selected_branch_id
                ))

            else:
                flash("Invalid action.", "error")
                return redirect(url_for(
                    "owner_booking_dates",
                    workspace_id=workspace_id,
                    branch_id=selected_branch_id
                ))

        booking_dates = conn.execute("""
            SELECT wd.*,
                (
                    SELECT COUNT(*)
                    FROM bookings b
                    JOIN seats s ON b.seat_id = s.id
                    WHERE s.workspace_id = wd.workspace_id
                      AND s.branch_id = wd.branch_id
                      AND b.reservation_date = wd.booking_date
                      AND b.status = 'Booked'
                ) AS booking_count
            FROM workspace_booking_dates wd
            WHERE wd.workspace_id = ?
              AND wd.branch_id = ?
            ORDER BY wd.booking_date ASC
        """, (
            workspace_id,
            selected_branch_id
        )).fetchall()

        return render_template(
            "owner_booking_dates.html",
            workspace=workspace,
            branches=branches,
            branch=branch,
            booking_dates=booking_dates,
            today=today,
            owner_name=session.get("user_name")
        )

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Owner booking date management error")
        flash("Unable to manage booking dates. Please try again.", "error")
        return redirect(url_for("owner_workspaces"))

    finally:
        conn.close()

# ---------------- OWNER SEAT LIST / CREATE ----------------

@app.route(
    "/owner/workspace/<int:workspace_id>/seats",
    methods=["GET", "POST"]
)
def owner_seats(workspace_id):

    if "user_id" not in session:
        return redirect(url_for("owner_login"))

    if session.get("role") != "owner":
        flash("Owner access required.", "error")

        if session.get("role") == "admin":
            return redirect(url_for("admin_dashboard"))

        return redirect(url_for("user_login"))

    owner_id = session["user_id"]
    conn = connect_db()

    try:
        # ---------------- VERIFY WORKSPACE ASSIGNMENT ----------------

        workspace = conn.execute("""
            SELECT w.*
            FROM workspaces w
            JOIN workspace_owners wo
                ON w.id = wo.workspace_id
            WHERE w.id = ?
            AND wo.owner_id = ?
        """, (workspace_id, owner_id)).fetchone()

        if workspace is None:
            flash("Workspace not found or not assigned to you.", "error")
            return redirect(url_for("owner_workspaces"))

        # ---------------- ADD NEW SEAT ----------------

        if request.method == "POST":

            if workspace["is_active"] != 1:
                flash("Cannot add seats to an inactive workspace.", "error")
                return redirect(url_for(
                    "owner_seats",
                    workspace_id=workspace_id
                ))

            seat_number = request.form.get(
                "seat_number", ""
            ).strip().upper()

            if not seat_number:
                flash("Please enter a seat number.", "error")
                return redirect(url_for(
                    "owner_seats",
                    workspace_id=workspace_id
                ))

            try:
                conn.execute("""
                    INSERT INTO seats
                    (workspace_id, seat_number, status, is_active)
                    VALUES (?, ?, 'Available', 1)
                """, (workspace_id, seat_number))

                conn.commit()
                flash("Seat added successfully.", "success")

            except sqlite3.IntegrityError:
                conn.rollback()
                flash(
                    "This seat number already exists in this workspace.",
                    "error"
                )

            return redirect(url_for(
                "owner_seats",
                workspace_id=workspace_id
            ))

        # ---------------- CURRENT DATE AND TIME ----------------

        today = date.today().isoformat()
        current_time = datetime.now().strftime("%H:%M")

        # ---------------- LOAD SEATS WITH CALCULATED STATUS ----------------

        seats = conn.execute("""
            SELECT
                s.id,
                s.workspace_id,
                s.seat_number,
                s.is_active,

                CASE
                    WHEN EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?

                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN 'Booked'
                    ELSE 'Available'
                END AS status

            FROM seats s

            WHERE s.workspace_id = ?
            AND s.is_active = 1

            ORDER BY s.seat_number
        """, (
            today,
            today,
            current_time,
            current_time,
            current_time,
            workspace_id
        )).fetchall()

    except sqlite3.Error:
        logging.exception("Owner seat page error")
        flash("Unable to load seats.", "error")
        return redirect(url_for("owner_workspaces"))

    finally:
        conn.close()

    return render_template(
        "owner_seats.html",
        workspace=workspace,
        seats=seats,
        owner_name=session.get("user_name")
    )


# ---------------- OWNER UPDATE SEAT ----------------

@app.route(
    "/owner/seat/update/<int:seat_id>",
    methods=["POST"]
)
def owner_update_seat(seat_id):

    if "user_id" not in session:
        return redirect(url_for("owner_login"))

    if session.get("role") != "owner":
        flash("Owner access required.", "error")

        if session.get("role") == "admin":
            return redirect(url_for("admin_dashboard"))

        return redirect(url_for("user_login"))

    owner_id = session["user_id"]
    workspace_id = None
    conn = connect_db()

    try:
        today = date.today().isoformat()
        current_time = datetime.now().strftime("%H:%M")

        # ---------------- VERIFY SEAT ASSIGNMENT ----------------

        seat = conn.execute("""
            SELECT
                s.*,
                w.is_active AS workspace_is_active,

                CASE
                    WHEN EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?

                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN 'Booked'
                    ELSE 'Available'
                END AS effective_status

            FROM seats s

            JOIN workspaces w
                ON s.workspace_id = w.id

            JOIN workspace_owners wo
                ON w.id = wo.workspace_id

            WHERE s.id = ?
            AND wo.owner_id = ?
        """, (
            today,
            today,
            current_time,
            current_time,
            current_time,
            seat_id,
            owner_id
        )).fetchone()

        if seat is None:
            flash("Seat not found or not assigned to you.", "error")
            return redirect(url_for("owner_workspaces"))

        workspace_id = seat["workspace_id"]

        if seat["workspace_is_active"] != 1:
            flash("Cannot update seats in an inactive workspace.", "error")
            return redirect(url_for(
                "owner_seats",
                workspace_id=workspace_id
            ))

        if seat["is_active"] != 1:
            flash("Cannot update an inactive seat.", "error")
            return redirect(url_for(
                "owner_seats",
                workspace_id=workspace_id
            ))

        if seat["effective_status"] == "Booked":
            flash(
                "Cannot update a currently or upcoming booked seat.",
                "error"
            )
            return redirect(url_for(
                "owner_seats",
                workspace_id=workspace_id
            ))

        # ---------------- VALIDATE NEW SEAT NUMBER ----------------

        seat_number = request.form.get(
            "seat_number", ""
        ).strip().upper()

        if not seat_number:
            flash("Please enter a seat number.", "error")
            return redirect(url_for(
                "owner_seats",
                workspace_id=workspace_id
            ))

        # ---------------- UPDATE SEAT ----------------

        cursor = conn.execute("""
            UPDATE seats
            SET seat_number = ?
            WHERE id = ?
            AND is_active = 1

            AND EXISTS (
                SELECT 1
                FROM workspace_owners wo
                WHERE wo.workspace_id = seats.workspace_id
                AND wo.owner_id = ?
            )

            AND NOT EXISTS (
                SELECT 1
                FROM bookings b
                WHERE b.seat_id = seats.id
                AND b.status = 'Booked'
                AND (
                    b.reservation_date > ?

                    OR (
                        b.reservation_date = ?
                        AND (
                            (b.slot_number = 1 AND ? < '12:00')
                            OR
                            (b.slot_number = 2 AND ? < '15:00')
                            OR
                            (b.slot_number = 3 AND ? < '18:00')
                        )
                    )
                )
            )
        """, (
            seat_number,
            seat_id,
            owner_id,
            today,
            today,
            current_time,
            current_time,
            current_time
        ))

        conn.commit()

        if cursor.rowcount == 0:
            flash("Seat could not be updated.", "error")
        else:
            flash("Seat updated successfully.", "success")

    except sqlite3.IntegrityError:
        conn.rollback()
        flash(
            "This seat number already exists in the workspace.",
            "error"
        )

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Owner seat update error")
        flash("Unable to update seat.", "error")

    finally:
        conn.close()

    if workspace_id is None:
        return redirect(url_for("owner_workspaces"))

    return redirect(url_for(
        "owner_seats",
        workspace_id=workspace_id
    ))


# ---------------- OWNER DEACTIVATE SEAT ----------------

@app.route(
    "/owner/seat/deactivate/<int:seat_id>",
    methods=["POST"]
)
def owner_deactivate_seat(seat_id):

    if "user_id" not in session:
        return redirect(url_for("owner_login"))

    if session.get("role") != "owner":
        flash("Owner access required.", "error")

        if session.get("role") == "admin":
            return redirect(url_for("admin_dashboard"))

        return redirect(url_for("user_login"))

    owner_id = session["user_id"]
    workspace_id = None
    conn = connect_db()

    try:
        today = date.today().isoformat()
        current_time = datetime.now().strftime("%H:%M")

        # ---------------- VERIFY SEAT ASSIGNMENT ----------------

        seat = conn.execute("""
            SELECT
                s.*,
                w.is_active AS workspace_is_active,

                CASE
                    WHEN EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?

                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN 'Booked'
                    ELSE 'Available'
                END AS effective_status

            FROM seats s

            JOIN workspaces w
                ON s.workspace_id = w.id

            JOIN workspace_owners wo
                ON w.id = wo.workspace_id

            WHERE s.id = ?
            AND wo.owner_id = ?
        """, (
            today,
            today,
            current_time,
            current_time,
            current_time,
            seat_id,
            owner_id
        )).fetchone()

        if seat is None:
            flash("Seat not found or not assigned to you.", "error")
            return redirect(url_for("owner_workspaces"))

        workspace_id = seat["workspace_id"]

        if seat["workspace_is_active"] != 1:
            flash("Cannot deactivate seats in an inactive workspace.", "error")
            return redirect(url_for(
                "owner_seats",
                workspace_id=workspace_id
            ))

        if seat["is_active"] != 1:
            flash("This seat is already inactive.", "error")
            return redirect(url_for(
                "owner_seats",
                workspace_id=workspace_id
            ))

        if seat["effective_status"] == "Booked":
            flash(
                "Cannot deactivate a currently or upcoming booked seat.",
                "error"
            )
            return redirect(url_for(
                "owner_seats",
                workspace_id=workspace_id
            ))

        # ---------------- DEACTIVATE SEAT ----------------

        cursor = conn.execute("""
            UPDATE seats
            SET is_active = 0
            WHERE id = ?
            AND is_active = 1

            AND EXISTS (
                SELECT 1
                FROM workspace_owners wo
                WHERE wo.workspace_id = seats.workspace_id
                AND wo.owner_id = ?
            )

            AND NOT EXISTS (
                SELECT 1
                FROM bookings b
                WHERE b.seat_id = seats.id
                AND b.status = 'Booked'
                AND (
                    b.reservation_date > ?

                    OR (
                        b.reservation_date = ?
                        AND (
                            (b.slot_number = 1 AND ? < '12:00')
                            OR
                            (b.slot_number = 2 AND ? < '15:00')
                            OR
                            (b.slot_number = 3 AND ? < '18:00')
                        )
                    )
                )
            )
        """, (
            seat_id,
            owner_id,
            today,
            today,
            current_time,
            current_time,
            current_time
        ))

        conn.commit()

        if cursor.rowcount == 0:
            flash("Seat could not be deactivated.", "error")
        else:
            flash("Seat deactivated successfully.", "success")

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Owner seat deactivation error")
        flash("Unable to deactivate seat.", "error")

    finally:
        conn.close()

    if workspace_id is None:
        return redirect(url_for("owner_workspaces"))

    return redirect(url_for(
        "owner_seats",
        workspace_id=workspace_id
    ))


# ---------------- REST API REGISTER ----------------

@app.route("/api/register", methods=["POST"])
def api_register():

    data = request.get_json(silent=True) or {}

    name = data.get("name", "").strip()
    email = data.get("email", "").strip().lower()
    password = data.get("password", "")

    if not name or not email or not password:
        return jsonify({"message": "Please fill all fields."}), 400

    if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
        return jsonify({"message": "Invalid email address."}), 400

    if len(password) < 6:
        return jsonify({
            "message": "Password must contain at least 6 characters."
        }), 400

    conn = connect_db()

    try:
        conn.execute("""
            INSERT INTO users (name, email, password, role, is_active)
            VALUES (?, ?, ?, 'user', 1)
        """, (
            name,
            email,
            generate_password_hash(password)
        ))

        conn.commit()

        return jsonify({
            "message": "Registration successful."
        }), 201

    except sqlite3.IntegrityError:
        conn.rollback()
        return jsonify({
            "message": "Email already registered."
        }), 409

    finally:
        conn.close()


# ---------------- REST API LOGIN ----------------

@app.route("/api/login", methods=["POST"])
def api_login():

    data = request.get_json(silent=True) or {}

    email = data.get("email", "").strip().lower()
    password = data.get("password", "")

    if not email or not password:
        return jsonify({
            "message": "Email and password are required."
        }), 400

    conn = connect_db()

    try:
        user = conn.execute("""
            SELECT *
            FROM users
            WHERE LOWER(email) = LOWER(?)
        """, (email,)).fetchone()

    finally:
        conn.close()

    if (
        user
        and check_password_hash(user["password"], password)
        and user["is_active"] == 1
    ):
        return jsonify({
            "message": "Login successful.",
            "user_id": user["id"],
            "name": user["name"],
            "role": user["role"]
        }), 200

    return jsonify({
        "message": "Invalid email or password."
    }), 401



# ---------------- LOGOUT ----------------

@app.route("/logout", methods=["POST"])
def logout():

    user_role = session.get("role")

    session.clear()

    if user_role == "admin":
        return redirect(url_for("admin_login"))

    return redirect(url_for("user_login"))




# ---------------- USER DASHBOARD ----------------

@app.route("/dashboard")
def dashboard():

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") == "admin":
        return redirect(url_for("admin_dashboard"))

    return redirect(url_for("workspaces"))






# ---------------- USER WORKSPACES ----------------

@app.route("/workspaces")
def workspaces():

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") == "admin":
        return redirect(url_for("admin_dashboard"))

    search = request.args.get("search", "").strip()
    conn = connect_db()

    try:
        # Fetch each workspace only once
        workspace_rows = conn.execute("""
            SELECT
                w.*,

                (
                    SELECT COUNT(s.id)
                    FROM seats s
                    JOIN workspace_branches primary_branch
                        ON primary_branch.id = s.branch_id
                    WHERE primary_branch.workspace_id = w.id
                      AND primary_branch.is_primary = 1
                      AND primary_branch.status = 'Approved'
                      AND s.is_active = 1
                ) AS total_seats

            FROM workspaces w

            WHERE w.is_active = 1
              AND EXISTS (
                  SELECT 1
                  FROM workspace_branches wb
                  WHERE wb.workspace_id = w.id
                    AND wb.status = 'Approved'
                    AND (
                        w.workspace_name LIKE ?
                        OR wb.location LIKE ?
                        OR wb.city LIKE ?
                    )
              )

            ORDER BY w.id
        """, (
            f"%{search}%",
            f"%{search}%",
            f"%{search}%"
        )).fetchall()

        # Fetch all approved locations
        branch_rows = conn.execute("""
            SELECT
                id,
                workspace_id,
                location,
                city,
                address

            FROM workspace_branches

            WHERE status = 'Approved'

            ORDER BY is_primary DESC, id ASC
        """).fetchall()

        # Prepare workspace cards
        workspace_list = []

        for workspace_row in workspace_rows:

            workspace = dict(workspace_row)
            workspace["branches"] = []

            for branch_row in branch_rows:

                if branch_row["workspace_id"] == workspace["id"]:
                    workspace["branches"].append(
                        dict(branch_row)
                    )

            if workspace["branches"]:
                workspace_list.append(workspace)

    except sqlite3.Error:
        logging.exception("Error loading workspaces")
        raise

    finally:
        conn.close()

    return render_template(
        "workspaces.html",
        workspaces=workspace_list,
        search=search
    )

# ---------------- WORKSPACE DETAILS ----------------
@app.route("/workspace/<int:workspace_id>/branch/<int:branch_id>")
def workspace_details(workspace_id, branch_id):

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") != "user":
        flash("User access required.", "error")
        return redirect(url_for("admin_dashboard"))

    conn = connect_db()

    try:
        workspace = conn.execute("""
            SELECT *
            FROM workspaces
            WHERE id = ?
            AND is_active = 1
        """, (workspace_id,)).fetchone()

        branch = conn.execute("""
            SELECT *
            FROM workspace_branches
            WHERE id = ?
            AND workspace_id = ?
            AND status = 'Approved'
        """, (branch_id, workspace_id)).fetchone()

    finally:
        conn.close()

    print("WORKSPACE FOUND:", workspace is not None)
    print("BRANCH FOUND:", branch is not None)

    if workspace is None or branch is None:
        flash("Workspace location not found or unavailable.", "error")
        return redirect(url_for("workspaces"))

    return render_template(
        "workspace_details.html",
        workspace=workspace,
        branch=branch
    )




# ---------------- DISPLAY WORKSPACE SEATS ----------------

@app.route("/workspace/<int:workspace_id>/branch/<int:branch_id>/seats")
def display_seats(workspace_id, branch_id):

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") != "user":
        flash("User access required.", "error")
        return redirect(url_for("admin_dashboard"))

    conn = connect_db()

    try:
        # ---------------- LOAD WORKSPACE ----------------

        workspace = conn.execute("""
            SELECT *
            FROM workspaces
            WHERE id = ?
              AND is_active = 1
        """, (workspace_id,)).fetchone()

        # ---------------- LOAD APPROVED BRANCH ----------------

        branch = conn.execute("""
            SELECT *
            FROM workspace_branches
            WHERE id = ?
              AND workspace_id = ?
              AND status = 'Approved'
        """, (branch_id, workspace_id)).fetchone()

        if workspace is None or branch is None:
            flash("Workspace location not found or unavailable.", "error")
            return redirect(url_for("workspaces"))

        now = datetime.now()
        today = now.date()
        today_string = today.strftime("%Y-%m-%d")

        # ---------------- LOAD OWNER-OPEN BOOKING DATES ----------------

        open_dates = conn.execute("""
            SELECT booking_date
            FROM workspace_booking_dates
            WHERE workspace_id = ?
              AND branch_id = ?
              AND is_open = 1
              AND booking_date >= ?
            ORDER BY booking_date
        """, (
            workspace_id,
            branch_id,
            today_string
        )).fetchall()

        available_dates = [
            row["booking_date"] for row in open_dates
        ]

        reservation_date = request.args.get(
            "reservation_date", ""
        ).strip()

        if reservation_date not in available_dates:

            if available_dates:
                reservation_date = available_dates[0]
            else:
                reservation_date = today_string

            if request.args.get("reservation_date"):
                flash(
                    "Please select a date opened by the workspace owner.",
                    "error"
                )

        selected_date = datetime.strptime(
            reservation_date, "%Y-%m-%d"
        ).date()

        # ---------------- LOAD ACTIVE OWNER-CONFIGURED TIME SLOTS ----------------

        time_slots = conn.execute("""
            SELECT id, slot_name, start_time, end_time
            FROM time_slots
            WHERE workspace_id = ?
              AND branch_id = ?
              AND is_active = 1
            ORDER BY start_time
        """, (
            workspace_id,
            branch_id
        )).fetchall()

        selected_slot_id = request.args.get(
            "time_slot_id",
            request.args.get("slot_number", "")
        ).strip()

        valid_slot_ids = [
            str(slot["id"]) for slot in time_slots
        ]

        if selected_slot_id not in valid_slot_ids:
            selected_slot_id = ""

        # ---------------- PREPARE SLOT OPTIONS ----------------

        slot_options = []

        for slot in time_slots:

            start_time = datetime.strptime(
                slot["start_time"], "%H:%M"
            ).time()

            if selected_date > today:
                enabled = True

            elif selected_date == today:
                enabled = now.time() < start_time

            else:
                enabled = False

            label = (
                f'{slot["slot_name"]} '
                f'({slot["start_time"]} - {slot["end_time"]})'
            )

            slot_options.append({
                "number": str(slot["id"]),
                "label": label,
                "start_time": slot["start_time"],
                "enabled": enabled
            })

            if (
                selected_slot_id == str(slot["id"])
                and not enabled
            ):
                selected_slot_id = ""

        # ---------------- LOAD SEATS AND AVAILABILITY ----------------

        seats = conn.execute("""
            SELECT
                s.id,
                s.workspace_id,
                s.branch_id,
                s.seat_number,
                s.status,

                CASE
                    WHEN ? != '' AND EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                          AND b.reservation_date = ?
                          AND b.time_slot_id = ?
                          AND b.status = 'Booked'
                    )
                    THEN 'Booked'
                    ELSE 'Available'
                END AS slot_status

            FROM seats s

            WHERE s.workspace_id = ?
              AND s.branch_id = ?
              AND s.is_active = 1

            ORDER BY s.seat_number
        """, (
            selected_slot_id,
            reservation_date,
            selected_slot_id,
            workspace_id,
            branch_id
        )).fetchall()

        total_seats = len(seats)

        if selected_slot_id:

            available_seats = sum(
                1 for seat in seats
                if seat["slot_status"] == "Available"
            )

            booked_seats = sum(
                1 for seat in seats
                if seat["slot_status"] == "Booked"
            )

        else:
            available_seats = 0
            booked_seats = 0

        return render_template(
            "seats.html",
            workspace=workspace,
            branch=branch,
            seats=seats,
            total_seats=total_seats,
            available_seats=available_seats,
            booked_seats=booked_seats,
            reservation_date=reservation_date,
            slot_number=selected_slot_id,
            slot_options=slot_options,
            open_dates=available_dates,
            today_date=today_string
        )

    finally:
        conn.close()



# ---------------- BOOK MULTIPLE SEATS ----------------

@app.route("/book-seats", methods=["POST"])
def book_seats():

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") != "user":
        flash("User access required.", "error")
        return redirect(url_for("admin_dashboard"))

    full_name = request.form.get("full_name", "").strip()
    phone = request.form.get("phone", "").strip()
    email = request.form.get("email", "").strip().lower()

    if not full_name or not phone or not email:
        flash("Please enter all user details.")
        return redirect(url_for("workspaces"))

    if len(full_name) > 100:
        flash("Name must be within 100 characters.")
        return redirect(url_for("workspaces"))

    phone = re.sub(r"[\s-]", "", phone)

    if not re.fullmatch(r"(?:\+91)?[6-9]\d{9}", phone):
        flash("Please enter a valid 10-digit phone number.")
        return redirect(url_for("workspaces"))

    if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
        flash("Please enter a valid email address.")
        return redirect(url_for("workspaces"))

    if len(email) > 254:
        flash("Email address is too long.")
        return redirect(url_for("workspaces"))

    selected_seat_ids = request.form.getlist("seat_ids")

    if not selected_seat_ids:
        flash("Please select at least one seat.")
        return redirect(url_for("workspaces"))

    if len(selected_seat_ids) > 5:
        flash("You can book a maximum of 5 seats.")
        return redirect(url_for("workspaces"))

    try:
        seat_ids = [int(seat_id) for seat_id in selected_seat_ids]

        if len(set(seat_ids)) != len(seat_ids):
            flash("Duplicate seats are not allowed.")
            return redirect(url_for("workspaces"))

    except ValueError:
        flash("Invalid seat selection.")
        return redirect(url_for("workspaces"))

    conn = connect_db()

    workspace_id = None
    branch_id = None
    reservation_date = ""
    time_slot_id = ""

    try:
        conn.execute("BEGIN IMMEDIATE")

        placeholders = ",".join("?" for _ in seat_ids)

        seats = conn.execute(f"""
            SELECT
                s.id,
                s.workspace_id,
                s.branch_id,
                s.seat_number,
                s.status
            FROM seats s

            JOIN workspaces w
                ON s.workspace_id = w.id

            JOIN workspace_branches wb
                ON s.branch_id = wb.id

            WHERE s.id IN ({placeholders})
              AND s.is_active = 1
              AND w.is_active = 1
              AND wb.status = 'Approved'
        """, seat_ids).fetchall()

        if len(seats) != len(seat_ids):
            conn.rollback()
            flash("One or more selected seats are unavailable.")
            return redirect(url_for("workspaces"))

        workspace_ids = {
            seat["workspace_id"] for seat in seats
        }

        branch_ids = {
            seat["branch_id"] for seat in seats
        }

        if len(workspace_ids) != 1 or len(branch_ids) != 1:
            conn.rollback()
            flash("Please select seats from the same workspace location.")
            return redirect(url_for("workspaces"))

        workspace_id = seats[0]["workspace_id"]
        branch_id = seats[0]["branch_id"]

        # ---------------- GET SELECTED DATE AND TIME SLOT ----------------

        reservation_date = request.form.get(
            "reservation_date", ""
        ).strip()

        time_slot_id = request.form.get(
            "time_slot_id",
            request.form.get("slot_number", "")
        ).strip()

        # ---------------- VALIDATE RESERVATION DATE ----------------

        try:
            selected_date = datetime.strptime(
                reservation_date, "%Y-%m-%d"
            ).date()

            today = datetime.now().date()

            if selected_date < today:
                raise ValueError

        except ValueError:
            conn.rollback()
            flash("Please select a valid reservation date.")

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                branch_id=branch_id
            ))

        # ---------------- CHECK OWNER-OPEN BOOKING DATE ----------------

        open_date = conn.execute("""
            SELECT id
            FROM workspace_booking_dates
            WHERE workspace_id = ?
              AND branch_id = ?
              AND booking_date = ?
              AND is_open = 1
        """, (
            workspace_id,
            branch_id,
            reservation_date
        )).fetchone()

        if open_date is None:
            conn.rollback()
            flash(
                "This date is not available for booking. "
                "Please select a date opened by the workspace owner."
            )

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                branch_id=branch_id
            ))

        # ---------------- VALIDATE OWNER-CONFIGURED TIME SLOT ----------------

        if not time_slot_id.isdigit():
            conn.rollback()
            flash("Please select a valid time slot.")

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                branch_id=branch_id,
                reservation_date=reservation_date
            ))

        time_slot_id = int(time_slot_id)

        selected_slot = conn.execute("""
            SELECT
                id,
                workspace_id,
                branch_id,
                slot_name,
                start_time,
                end_time
            FROM time_slots
            WHERE id = ?
              AND workspace_id = ?
              AND branch_id = ?
              AND is_active = 1
        """, (
            time_slot_id,
            workspace_id,
            branch_id
        )).fetchone()

        if selected_slot is None:
            conn.rollback()
            flash(
                "This time slot is not available. "
                "Please select another slot."
            )

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                branch_id=branch_id,
                reservation_date=reservation_date
            ))

        # ---------------- CHECK WHETHER SLOT HAS STARTED ----------------

        now = datetime.now()

        try:
            slot_start = datetime.strptime(
                selected_slot["start_time"], "%H:%M"
            ).time()

        except ValueError:
            conn.rollback()
            logging.error(
                "Invalid start time for time slot ID %s",
                time_slot_id
            )
            flash("The selected time slot has an invalid time.")

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                branch_id=branch_id,
                reservation_date=reservation_date
            ))

        if selected_date == today and now.time() >= slot_start:
            conn.rollback()
            flash(
                "This time slot has already started. "
                "Please choose another slot."
            )

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                branch_id=branch_id,
                reservation_date=reservation_date
            ))

        # ---------------- CHECK SEAT AVAILABILITY ----------------

        placeholders = ",".join("?" for _ in seat_ids)

        unavailable_seats = conn.execute(f"""
            SELECT DISTINCT s.seat_number
            FROM seats s

            JOIN bookings b
                ON b.seat_id = s.id

            WHERE s.id IN ({placeholders})
              AND s.workspace_id = ?
              AND s.branch_id = ?
              AND b.reservation_date = ?
              AND b.time_slot_id = ?
              AND b.status = 'Booked'
        """, (
            *seat_ids,
            workspace_id,
            branch_id,
            reservation_date,
            time_slot_id
        )).fetchall()

        if unavailable_seats:
            conn.rollback()

            seat_names = [
                seat["seat_number"]
                for seat in unavailable_seats
            ]

            flash(
                "These seats are already booked for this slot: "
                + ", ".join(seat_names)
            )

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                branch_id=branch_id,
                reservation_date=reservation_date,
                time_slot_id=time_slot_id
            ))

        # ---------------- CREATE BOOKING REFERENCE ----------------

        booking_date = datetime.now().strftime(
            "%Y-%m-%d %H:%M:%S"
        )

        booking_reference = (
            "WSP-"
            + datetime.now().strftime("%Y%m%d")
            + "-"
            + uuid.uuid4().hex[:6].upper()
        )

        booking_ids = []

        # ---------------- INSERT BOOKINGS ----------------

        for seat in seats:

            cursor = conn.execute("""
                INSERT INTO bookings (
                    user_id,
                    seat_id,
                    booking_date,
                    status,
                    booking_reference,
                    contact_name,
                    contact_phone,
                    contact_email,
                    reservation_date,
                    slot_number,
                    time_slot_id,
                    slot_name,
                    slot_start_time,
                    slot_end_time
                )
                VALUES (
                    ?, ?, ?, 'Booked', ?, ?, ?, ?, ?,
                    NULL, ?, ?, ?, ?
                )
            """, (
                session["user_id"],
                seat["id"],
                booking_date,
                booking_reference,
                full_name,
                phone,
                email,
                reservation_date,
                time_slot_id,
                selected_slot["slot_name"],
                selected_slot["start_time"],
                selected_slot["end_time"]
            ))

            booking_ids.append(cursor.lastrowid)

        conn.commit()

        session["last_booking_ids"] = booking_ids

        logging.info(
            "Booking %s completed for user %s",
            booking_reference,
            session["user_id"]
        )

        return redirect(url_for("booking_success"))

    except sqlite3.IntegrityError:
        conn.rollback()
        logging.exception("Seat booking integrity error")

        flash("One or more seats are already booked.")

        if workspace_id is not None and branch_id is not None:
            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                branch_id=branch_id,
                reservation_date=reservation_date,
                time_slot_id=time_slot_id
            ))

        return redirect(url_for("workspaces"))

    except Exception:
        conn.rollback()
        logging.exception("Unexpected error during booking")

        flash("An error occurred while booking seats.")

        if workspace_id is not None and branch_id is not None:
            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                branch_id=branch_id,
                reservation_date=reservation_date,
                time_slot_id=time_slot_id
            ))

        return redirect(url_for("workspaces"))

    finally:
        conn.close()


# ---------------- BOOKING SUCCESS ----------------

@app.route("/booking-success")
def booking_success():

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") != "user":
        flash("User access required.", "error")
        return redirect(url_for("admin_dashboard"))

    booking_ids = session.get("last_booking_ids", [])

    if not booking_ids:
        flash("Booking details not found.")
        return redirect(url_for("workspaces"))

    conn = connect_db()

    try:
        placeholders = ",".join("?" for _ in booking_ids)

        bookings = conn.execute(f"""
            SELECT
                b.id AS booking_id,
                b.booking_reference,
                b.contact_name,
                b.contact_phone,
                b.contact_email,
                b.booking_date,
                b.reservation_date,
                b.time_slot_id,
                b.slot_name,
                b.slot_start_time,
                b.slot_end_time,
                b.status AS booking_status,

                s.seat_number,
                s.workspace_id,
                s.branch_id,

                w.workspace_name,

                wb.location AS branch_location,
                wb.city AS branch_city,
                wb.address AS branch_address,

                COALESCE(wb.city, wb.location) AS location

            FROM bookings b

            JOIN seats s
                ON b.seat_id = s.id

            JOIN workspaces w
                ON s.workspace_id = w.id

            JOIN workspace_branches wb
                ON s.branch_id = wb.id

            WHERE b.user_id = ?
              AND b.id IN ({placeholders})

            ORDER BY b.id

        """, [session["user_id"]] + booking_ids).fetchall()

    finally:
        conn.close()

    if not bookings:
        session.pop("last_booking_ids", None)
        flash("Booking details not found.")
        return redirect(url_for("workspaces"))

    session.pop("last_booking_ids", None)

    booking_reference = bookings[0]["booking_reference"]

    verification_url = url_for(
        "verify_booking",
        booking_reference=booking_reference,
        _external=True
    )

    qr = qrcode.make(verification_url)

    static_folder = os.path.join(app.root_path, "static")
    os.makedirs(static_folder, exist_ok=True)

    qr_filename = f"booking_qr_{booking_reference}.png"
    qr_path = os.path.join(static_folder, qr_filename)

    qr.save(qr_path)

    return render_template(
        "booking_success.html",
        bookings=bookings,
        booking=bookings[0],
        qr_filename=qr_filename
    )




# ---------------- VERIFY BOOKING ----------------

@app.route("/verify-booking/<booking_reference>")
def verify_booking(booking_reference):

    conn = connect_db()

    try:
        bookings = conn.execute("""
            SELECT
                b.booking_reference,
                b.reservation_date,
                b.time_slot_id,
                b.slot_name,
                b.slot_start_time,
                b.slot_end_time,
                b.status,
                b.check_in_time,
                b.checked_in_by,
                b.check_out_time,
                b.checked_out_by,

                s.seat_number,
                s.branch_id,

                w.workspace_name,

                wb.location AS branch_location,
                wb.city AS branch_city,
                wb.address AS branch_address,

                COALESCE(wb.city, wb.location) AS location

            FROM bookings b

            JOIN seats s
                ON b.seat_id = s.id

            JOIN workspaces w
                ON s.workspace_id = w.id

            JOIN workspace_branches wb
                ON s.branch_id = wb.id

            WHERE b.booking_reference = ?

            ORDER BY b.id

        """, (booking_reference,)).fetchall()

    finally:
        conn.close()

    if not bookings:
        return render_template(
            "verify_booking.html",
            bookings=[]
        )

    return render_template(
        "verify_booking.html",
        bookings=bookings,
        is_admin=(session.get("role") == "admin")
    )





# ---------------- ADMIN QR CHECK IN ----------------

@app.route(
    "/admin/qr-check-in/<booking_reference>",
    methods=["POST"]
)
@admin_required
def admin_qr_check_in(booking_reference):

    conn = connect_db()

    try:
        conn.execute("BEGIN IMMEDIATE")

        now = datetime.now()
        today = now.strftime("%Y-%m-%d")

        bookings = conn.execute("""
            SELECT *
            FROM bookings
            WHERE booking_reference = ?
            AND status = 'Booked'
        """, (booking_reference,)).fetchall()

        if not bookings:
            conn.rollback()
            flash("Invalid or cancelled booking.")

            return redirect(url_for(
                "verify_booking",
                booking_reference=booking_reference
            ))

        # Legacy time slots for older bookings.
        legacy_slots = {
            1: ("09:00", "12:00"),
            2: ("12:00", "15:00"),
            3: ("15:00", "18:00")
        }

        for booking in bookings:

            if booking["reservation_date"] != today:
                conn.rollback()
                flash("Check-in is allowed only on the reservation date.")

                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            if booking["check_in_time"]:
                conn.rollback()
                flash("Customer has already checked in.")

                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            if booking["check_out_time"]:
                conn.rollback()
                flash("Customer has already checked out.")

                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            # Get dynamic time slot details.
            slot_start = booking["slot_start_time"]
            slot_end = booking["slot_end_time"]

            # Fallback for older bookings.
            if not slot_start or not slot_end:

                try:
                    slot_number = int(booking["slot_number"])
                except (ValueError, TypeError):
                    slot_number = None

                legacy_slot = legacy_slots.get(slot_number)

                if legacy_slot:
                    slot_start, slot_end = legacy_slot

            if not slot_start or not slot_end:
                conn.rollback()
                flash("Invalid booking time slot.")

                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            try:
                start_time = datetime.strptime(
                    slot_start, "%H:%M"
                ).time()

                end_time = datetime.strptime(
                    slot_end, "%H:%M"
                ).time()

            except ValueError:
                conn.rollback()
                flash("Invalid booking time slot configuration.")

                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            # Allow check-in only during the booked time slot.
            if now.time() < start_time or now.time() >= end_time:
                conn.rollback()
                flash(
                    "Check-in is allowed only during the booked time slot."
                )

                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

        check_in_time = now.strftime("%Y-%m-%d %H:%M:%S")

        cursor = conn.execute("""
            UPDATE bookings
            SET check_in_time = ?,
                checked_in_by = ?
            WHERE booking_reference = ?
            AND status = 'Booked'
            AND check_in_time IS NULL
        """, (
            check_in_time,
            session.get("user_name", "Admin"),
            booking_reference
        ))

        if cursor.rowcount != len(bookings):
            conn.rollback()
            flash("Check-in could not be completed. Please refresh and try again.")

            return redirect(url_for(
                "verify_booking",
                booking_reference=booking_reference
            ))

        conn.commit()
        flash("Customer checked in successfully!")

    except (sqlite3.Error, ValueError):
        conn.rollback()
        logging.exception("Admin QR check-in error")
        flash("Unable to complete check-in.")

    finally:
        conn.close()

    return redirect(url_for(
        "verify_booking",
        booking_reference=booking_reference
    ))



# ---------------- ADMIN QR CHECK OUT ----------------

@app.route(
    "/admin/qr-check-out/<booking_reference>",
    methods=["POST"]
)
@admin_required
def admin_qr_check_out(booking_reference):

    conn = connect_db()

    try:
        conn.execute("BEGIN IMMEDIATE")

        now = datetime.now()
        check_out_time = now.strftime("%Y-%m-%d %H:%M:%S")
        admin_name = session.get("user_name", "Admin")

        bookings = conn.execute("""
            SELECT *
            FROM bookings
            WHERE booking_reference = ?
            AND status = 'Booked'
        """, (booking_reference,)).fetchall()

        if not bookings:
            conn.rollback()
            flash("Invalid or cancelled booking.")
            return redirect(url_for(
                "verify_booking",
                booking_reference=booking_reference
            ))

        # QR check-out applies to every active seat under this reference.
        # All seats must already be checked in before this action is allowed.
        for booking in bookings:
            if not booking["check_in_time"]:
                conn.rollback()
                flash("Customer must be checked in before check-out.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            if booking["check_out_time"]:
                conn.rollback()
                flash("Customer has already checked out.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            check_in_datetime = datetime.strptime(
                booking["check_in_time"],
                "%Y-%m-%d %H:%M:%S"
            )

            if now <= check_in_datetime:
                conn.rollback()
                flash("Check-out time must be later than check-in time.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

        cursor = conn.execute("""
            UPDATE bookings
            SET check_out_time = ?,
                checked_out_by = ?
            WHERE booking_reference = ?
            AND status = 'Booked'
            AND check_in_time IS NOT NULL
            AND check_out_time IS NULL
        """, (
            check_out_time,
            admin_name,
            booking_reference
        ))

        if cursor.rowcount != len(bookings):
            conn.rollback()
            flash("Check-out could not be completed. Please refresh and try again.")
            return redirect(url_for(
                "verify_booking",
                booking_reference=booking_reference
            ))

        conn.commit()
        flash("Customer checked out successfully!")

    except (sqlite3.Error, ValueError):
        conn.rollback()
        logging.exception("Admin QR check-out error")
        flash("Unable to complete check-out.")

    finally:
        conn.close()

    return redirect(url_for(
        "verify_booking",
        booking_reference=booking_reference
    ))


# ---------------- ADMIN QR BOOKING VERIFICATION PAGE ----------------

@app.route("/admin/qr-verification", methods=["GET"])
@admin_required
def admin_qr_verification():

    return render_template("admin_qr_verification.html")






# ---------------- MY BOOKINGS ----------------

@app.route("/my-bookings")
def my_bookings():

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") != "user":
        flash("User access required.", "error")
        return redirect(url_for("admin_dashboard"))

    conn = connect_db()

    try:
        rows = conn.execute("""
            SELECT
                b.id AS booking_id,
                b.booking_reference,
                b.reservation_date,
                b.slot_number,
                b.time_slot_id,
                b.slot_name,
                b.slot_start_time,
                b.slot_end_time,
                b.status,
                b.check_in_time,
                b.checked_in_by,
                b.check_out_time,
                b.checked_out_by,
                s.seat_number,
                w.workspace_name,
                wb.location AS branch_location,
                wb.city AS branch_city,
                wb.address AS branch_address
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            JOIN workspace_branches wb ON s.branch_id = wb.id
            WHERE b.user_id = ?
            ORDER BY b.id DESC
        """, (session["user_id"],)).fetchall()

    finally:
        conn.close()

    # Legacy timings for bookings created before dynamic time slots.
    legacy_slots = {
        1: ("09:00", "12:00"),
        2: ("12:00", "15:00"),
        3: ("15:00", "18:00")
    }

    now = datetime.now()
    bookings = []

    for row in rows:

        booking = dict(row)

        booking["can_check_in"] = False
        booking["can_check_out"] = False
        booking["can_cancel"] = False
        booking["is_expired"] = False

        if booking["status"] == "Booked":

            # Check-out is available after successful check-in.
            if (
                booking["check_in_time"]
                and not booking["check_out_time"]
            ):
                booking["can_check_out"] = True

            try:
                reservation_date = datetime.strptime(
                    booking["reservation_date"],
                    "%Y-%m-%d"
                ).date()

                start_value = booking["slot_start_time"]
                end_value = booking["slot_end_time"]

                # Use old fixed timings only for legacy bookings.
                if not start_value or not end_value:

                    legacy_slot = legacy_slots.get(
                        booking["slot_number"]
                    )

                    if legacy_slot:
                        start_value, end_value = legacy_slot

                if not start_value or not end_value:
                    raise ValueError("Time slot details unavailable")

                start_time = datetime.strptime(
                    start_value,
                    "%H:%M"
                ).time()

                end_time = datetime.strptime(
                    end_value,
                    "%H:%M"
                ).time()

                start_datetime = datetime.combine(
                    reservation_date,
                    start_time
                )

                end_datetime = datetime.combine(
                    reservation_date,
                    end_time
                )

                if (
                    not booking["check_in_time"]
                    and not booking["check_out_time"]
                ):

                    if start_datetime <= now < end_datetime:
                        booking["can_check_in"] = True

                    elif now < start_datetime:
                        booking["can_cancel"] = True

                    elif now >= end_datetime:
                        booking["is_expired"] = True

            except (ValueError, TypeError, KeyError):
                # Do not display actions when time details are invalid.
                pass

        bookings.append(booking)

    return render_template(
        "my_bookings.html",
        bookings=bookings
    )



# ---------------- USER CHECK IN ----------------

@app.route("/check-in/<int:booking_id>", methods=["POST"])
def check_in(booking_id):

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") != "user":
        flash("User access required.", "error")
        return redirect(url_for("admin_dashboard"))

    conn = connect_db()

    try:
        conn.execute("BEGIN IMMEDIATE")

        booking = conn.execute("""
            SELECT *
            FROM bookings
            WHERE id = ?
            AND user_id = ?
            AND status = 'Booked'
        """, (booking_id, session["user_id"])).fetchone()

        if booking is None:
            conn.rollback()
            flash("Booking not found or cancelled.")
            return redirect(url_for("my_bookings"))

        now = datetime.now()
        today = now.strftime("%Y-%m-%d")

        if booking["reservation_date"] != today:
            conn.rollback()
            flash("Check-in is allowed only on the reservation date.")
            return redirect(url_for("my_bookings"))

        if booking["check_in_time"]:
            conn.rollback()
            flash("You have already checked in.")
            return redirect(url_for("my_bookings"))

        if booking["check_out_time"]:
            conn.rollback()
            flash("You have already checked out.")
            return redirect(url_for("my_bookings"))

        # Dynamic time slot details
        slot_start = booking["slot_start_time"]
        slot_end = booking["slot_end_time"]

        # Legacy timings for older bookings
        legacy_slots = {
            1: ("09:00", "12:00"),
            2: ("12:00", "15:00"),
            3: ("15:00", "18:00")
        }

        if not slot_start or not slot_end:

            try:
                slot_number = int(booking["slot_number"])
            except (ValueError, TypeError):
                slot_number = None

            legacy_slot = legacy_slots.get(slot_number)

            if legacy_slot:
                slot_start, slot_end = legacy_slot

        if not slot_start or not slot_end:
            conn.rollback()
            flash("Invalid booking time slot.")
            return redirect(url_for("my_bookings"))

        try:
            start_time = datetime.strptime(
                slot_start, "%H:%M"
            ).time()

            end_time = datetime.strptime(
                slot_end, "%H:%M"
            ).time()

        except ValueError:
            conn.rollback()
            flash("Invalid booking time slot configuration.")
            return redirect(url_for("my_bookings"))

        # Allow check-in only during the booked time slot
        if now.time() < start_time or now.time() >= end_time:
            conn.rollback()
            flash("Check-in is allowed only during your booked time slot.")
            return redirect(url_for("my_bookings"))

        check_in_time = now.strftime("%Y-%m-%d %H:%M:%S")

        cursor = conn.execute("""
            UPDATE bookings
            SET check_in_time = ?,
                checked_in_by = ?
            WHERE id = ?
            AND user_id = ?
            AND status = 'Booked'
            AND check_in_time IS NULL
        """, (
            check_in_time,
            session.get("user_name", "Customer"),
            booking_id,
            session["user_id"]
        ))

        if cursor.rowcount == 0:
            conn.rollback()
            flash("Check-in could not be completed.")
            return redirect(url_for("my_bookings"))

        conn.commit()
        flash("Check-in successful!")

    except (sqlite3.Error, ValueError):
        conn.rollback()
        logging.exception("Check-in error for booking %s", booking_id)
        flash("Unable to check in.")

    finally:
        conn.close()

    return redirect(url_for("my_bookings"))



# ---------------- USER CHECK OUT ----------------

@app.route("/check-out/<int:booking_id>", methods=["POST"])
def check_out(booking_id):

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") != "user":
        flash("User access required.", "error")
        return redirect(url_for("admin_dashboard"))

    conn = connect_db()

    try:
        conn.execute("BEGIN IMMEDIATE")

        booking = conn.execute("""
            SELECT *
            FROM bookings
            WHERE id = ?
            AND user_id = ?
            AND status = 'Booked'
        """, (booking_id, session["user_id"])).fetchone()

        if booking is None:
            conn.rollback()
            flash("Booking not found or cancelled.")
            return redirect(url_for("my_bookings"))

        if not booking["check_in_time"]:
            conn.rollback()
            flash("Please check in before checking out.")
            return redirect(url_for("my_bookings"))

        if booking["check_out_time"]:
            conn.rollback()
            flash("You have already checked out.")
            return redirect(url_for("my_bookings"))

        now = datetime.now()

        check_in_datetime = datetime.strptime(
            booking["check_in_time"],
            "%Y-%m-%d %H:%M:%S"
        )

        if now <= check_in_datetime:
            conn.rollback()
            flash("Check-out time must be later than check-in time.")
            return redirect(url_for("my_bookings"))

        check_out_time = now.strftime("%Y-%m-%d %H:%M:%S")

        cursor = conn.execute("""
            UPDATE bookings
            SET check_out_time = ?,
                checked_out_by = ?
            WHERE id = ?
            AND user_id = ?
            AND check_in_time IS NOT NULL
            AND check_out_time IS NULL
        """, (
            check_out_time,
            session.get("user_name", "Customer"),
            booking_id,
            session["user_id"]
        ))

        if cursor.rowcount == 0:
            conn.rollback()
            flash("Check-out could not be completed.")
            return redirect(url_for("my_bookings"))

        conn.commit()
        flash("Check-out successful!")

    except (sqlite3.Error, ValueError):
        conn.rollback()
        logging.exception("Check-out error for booking %s", booking_id)
        flash("Unable to check out.")

    finally:
        conn.close()

    return redirect(url_for("my_bookings"))





# ---------------- DOWNLOAD BOOKING PDF ----------------

@app.route("/download-booking/<int:booking_id>")
def download_booking(booking_id):

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") != "user":
        flash("User access required.", "error")
        return redirect(url_for("admin_dashboard"))

    conn = connect_db()

    try:
        booking = conn.execute("""
    SELECT
        b.id,
        b.booking_reference,
        b.booking_date,
        b.reservation_date,
        b.slot_number,
        b.time_slot_id,
        b.slot_name,
        b.slot_start_time,
        b.slot_end_time,
        b.status,
        b.contact_name,
        b.contact_phone,
        b.contact_email,
        b.check_in_time,
        b.checked_in_by,
        b.check_out_time,
        b.checked_out_by,
        s.seat_number,
        w.workspace_name,
        wb.location AS branch_location,
        wb.city AS branch_city,
        wb.address AS branch_address
    FROM bookings b
    JOIN seats s ON b.seat_id = s.id
    JOIN workspaces w ON s.workspace_id = w.id
    JOIN workspace_branches wb ON s.branch_id = wb.id
    WHERE b.id = ?
    AND b.user_id = ?
""", (booking_id, session["user_id"])).fetchone()
        if booking is None:
            flash("Booking not found.")
            return redirect(url_for("my_bookings"))

        reference = (
            booking["booking_reference"]
            or str(booking["id"])
        )

        # Get all seats for this booking.
        if booking["booking_reference"]:
            seats = conn.execute("""
                SELECT s.seat_number
                FROM bookings b
                JOIN seats s ON b.seat_id = s.id
                WHERE b.user_id = ?
                AND b.booking_reference = ?
                ORDER BY s.seat_number
            """, (
                session["user_id"],
                booking["booking_reference"]
            )).fetchall()
        else:
            seats = [{"seat_number": booking["seat_number"]}]

                # ---------------- DYNAMIC TIME SLOT DETAILS ----------------

        if booking["slot_name"]:

            slot_label = booking["slot_name"]

            if booking["slot_start_time"] and booking["slot_end_time"]:
                slot_label += (
                    f' ({booking["slot_start_time"]}'
                    f' - {booking["slot_end_time"]})'
                )

        else:
            # Fallback for older bookings.
            legacy_slots = {
                1: "9 AM - 12 PM",
                2: "12 PM - 3 PM",
                3: "3 PM - 6 PM"
            }

            try:
                slot_number = int(booking["slot_number"])
            except (ValueError, TypeError):
                slot_number = None

            slot_label = legacy_slots.get(
                slot_number,
                "Time slot details unavailable"
            )

        # PDF setup.
        buffer = BytesIO()

        pdf = SimpleDocTemplate(
            buffer,
            pagesize=A4,
            rightMargin=40,
            leftMargin=40,
            topMargin=40,
            bottomMargin=55
        )

        styles = getSampleStyleSheet()

        navy = colors.HexColor("#17365D")
        light_blue = colors.HexColor("#EAF0F8")
        border_color = colors.HexColor("#D6DEE9")
        grey = colors.HexColor("#667085")
        white = colors.white

        title_style = ParagraphStyle(
            "CorporateTitle",
            parent=styles["Title"],
            fontSize=23,
            leading=28,
            textColor=white,
            alignment=1
        )

        subtitle_style = ParagraphStyle(
            "CorporateSubtitle",
            parent=styles["Normal"],
            fontSize=9,
            textColor=colors.HexColor("#DCE6F1"),
            alignment=1
        )

        section_style = ParagraphStyle(
            "CorporateSection",
            parent=styles["Heading2"],
            fontSize=12,
            leading=16,
            textColor=navy,
            spaceBefore=15,
            spaceAfter=7
        )

        label_style = ParagraphStyle(
            "CorporateLabel",
            parent=styles["Normal"],
            fontSize=8,
            leading=11,
            textColor=grey
        )

        value_style = ParagraphStyle(
            "CorporateValue",
            parent=styles["Normal"],
            fontSize=9,
            leading=13,
            textColor=colors.HexColor("#202B3C")
        )

        small_style = ParagraphStyle(
            "CorporateSmall",
            parent=styles["Normal"],
            fontSize=8,
            textColor=grey,
            alignment=1
        )

        elements = []

        # ---------------- HEADER ----------------

        header = Table(
            [
                [Paragraph("BOOK MY SEAT", title_style)],
                [Paragraph(
                    "WORKSPACE RESERVATION CONFIRMATION",
                    subtitle_style
                )]
            ],
            colWidths=[515]
        )

        header.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), navy),
            ("TOPPADDING", (0, 0), (-1, 0), 18),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 5),
            ("TOPPADDING", (0, 1), (-1, 1), 2),
            ("BOTTOMPADDING", (0, 1), (-1, 1), 18)
        ]))

        elements.append(header)
        elements.append(Spacer(1, 20))

        # ---------------- BOOKING REFERENCE ----------------

        status = booking["status"] or "N/A"

        if status == "Booked":
            status_color = colors.HexColor("#198754")
        elif status == "Cancelled":
            status_color = colors.HexColor("#C0392B")
        else:
            status_color = grey

        reference_table = Table(
            [[
                Paragraph(
                    "<font color='#667085' size='8'>BOOKING REFERENCE</font>"
                    f"<br/><font color='#17365D' size='15'><b>{escape(str(reference))}</b></font>",
                    value_style
                ),
                Paragraph(
                    "<font color='#667085' size='8'>BOOKING STATUS</font>"
                    f"<br/><font color='{status_color.hexval()}' size='12'><b>{escape(str(status))}</b></font>",
                    value_style
                )
            ]],
            colWidths=[340, 175]
        )

        reference_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), light_blue),
            ("BOX", (0, 0), (-1, -1), 0.8, border_color),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 12),
            ("RIGHTPADDING", (0, 0), (-1, -1), 12),
            ("TOPPADDING", (0, 0), (-1, -1), 13),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 13)
        ]))

        elements.append(reference_table)

        # ---------------- BOOKING QR CODE ----------------

        qr_path = os.path.join(
            app.static_folder,
            f"booking_qr_{reference}.png"
        )

        if os.path.isfile(qr_path):

            qr_image = Image(
                qr_path,
                width=90,
                height=90
            )

            qr_text = Paragraph(
                "<b>Booking Verification QR Code</b><br/><br/>"
                "Scan this QR code to identify your booking. "
                "You can show it to the admin for booking verification.",
                value_style
            )

            qr_table = Table(
                [[qr_image, qr_text]],
                colWidths=[110, 405]
            )

            qr_table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), light_blue),
                ("BOX", (0, 0), (-1, -1), 0.8, border_color),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 12),
                ("RIGHTPADDING", (0, 0), (-1, -1), 12),
                ("TOPPADDING", (0, 0), (-1, -1), 10),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 10)
            ]))

            elements.append(Spacer(1, 15))
            elements.append(qr_table)

        # ---------------- DETAIL TABLE HELPER ----------------

        def create_section(title, details):

            elements.append(
                Paragraph(title, section_style)
            )

            data = []

            for label, value in details:
                data.append([
                    Paragraph(
                        f"<b>{escape(str(label))}</b>",
                        label_style
                    ),
                    Paragraph(
                        escape(str(value)),
                        value_style
                    )
                ])

            table = Table(
                data,
                colWidths=[155, 360]
            )

            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (0, -1), light_blue),
                ("GRID", (0, 0), (-1, -1), 0.5, border_color),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (-1, -1), 9),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 9)
            ]))

            elements.append(table)

        # ---------------- CUSTOMER DETAILS ----------------

        create_section(
            "01  |  CUSTOMER DETAILS",
            [
                ("Customer Name", booking["contact_name"] or "N/A"),
                ("Phone Number", booking["contact_phone"] or "N/A"),
                ("Email Address", booking["contact_email"] or "N/A")
            ]
        )

        # ---------------- RESERVATION DETAILS ----------------

        selected_seats = ", ".join(
            str(seat["seat_number"])
            for seat in seats
        ) or "N/A"

        create_section(
            "02  |  RESERVATION DETAILS",
            [
                ("Workspace", booking["workspace_name"] or "N/A"),
                (
    "Location",
    (
        f'{booking["branch_location"]}, {booking["branch_city"]}'
        if booking["branch_city"]
        and booking["branch_city"] != booking["branch_location"]
        else booking["branch_city"] or booking["branch_location"] or "N/A"
    )
),
                ("Reservation Date", booking["reservation_date"] or "N/A"),
                ("Time Slot", slot_label),
                ("Selected Seats", selected_seats)
            ]
        )

        # ---------------- ATTENDANCE DETAILS ----------------

        create_section(
            "03  |  ATTENDANCE DETAILS",
            [
                ("Check-in Time", booking["check_in_time"] or "Not Checked In"),
                ("Checked In By", booking["checked_in_by"] or "Not Recorded"),
                ("Check-out Time", booking["check_out_time"] or "Not Checked Out"),
                ("Checked Out By", booking["checked_out_by"] or "Not Recorded")
            ]
        )

        # ---------------- DOCUMENT FOOTER CONTENT ----------------

        elements.append(Spacer(1, 22))

        generated_date = datetime.now().strftime(
            "%d %B %Y, %I:%M %p"
        )

        elements.append(
            Paragraph(
                f"Document Generated: {escape(generated_date)}",
                small_style
            )
        )

        elements.append(Spacer(1, 12))

        thank_you_style = ParagraphStyle(
            "CorporateThankYou",
            parent=styles["Normal"],
            fontSize=12,
            textColor=navy,
            alignment=1,
            spaceAfter=5
        )

        elements.append(
            Paragraph(
                "<b>Thank You for Choosing Book My Seat!</b>",
                thank_you_style
            )
        )

        elements.append(
            Paragraph(
                "Your workspace, your comfort, your productivity.",
                small_style
            )
        )

        # ---------------- PAGE FOOTER ----------------

        def add_footer(canvas, doc):

            canvas.saveState()

            canvas.setStrokeColor(border_color)
            canvas.setLineWidth(0.7)

            canvas.line(
                40,
                42,
                A4[0] - 40,
                42
            )

            canvas.setFont("Helvetica", 8)
            canvas.setFillColor(grey)

            canvas.drawString(
                40,
                27,
                "BOOK MY SEAT | WORKSPACE RESERVATION"
            )

            canvas.drawRightString(
                A4[0] - 40,
                27,
                f"Page {doc.page}"
            )

            canvas.restoreState()

        # Generate PDF.
        pdf.build(
            elements,
            onFirstPage=add_footer,
            onLaterPages=add_footer
        )

        buffer.seek(0)

        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"Booking_{reference}.pdf",
            mimetype="application/pdf"
        )

    except Exception:

        logging.exception(
            "Booking PDF generation failed for booking %s",
            booking_id
        )

        flash("Unable to generate booking PDF.")
        return redirect(url_for("my_bookings"))

    finally:
        conn.close()


# ---------------- CANCEL BOOKING ----------------

@app.route("/cancel-booking/<int:booking_id>", methods=["POST"])
def cancel_booking(booking_id):

    if "user_id" not in session:
        return redirect(url_for("user_login"))

    if session.get("role") != "user":
        flash("User access required.", "error")
        return redirect(url_for("admin_dashboard"))

    conn = connect_db()

    try:
        conn.execute("BEGIN IMMEDIATE")

        booking = conn.execute("""
            SELECT *
            FROM bookings
            WHERE id = ?
            AND user_id = ?
            AND status = 'Booked'
        """, (booking_id, session["user_id"])).fetchone()

        if booking is None:
            conn.rollback()
            flash("Booking not found or already cancelled.")
            return redirect(url_for("my_bookings"))

        # Do not allow cancellation after check-in or check-out.
        if booking["check_in_time"] or booking["check_out_time"]:
            conn.rollback()
            flash("This booking cannot be cancelled after check-in.")
            return redirect(url_for("my_bookings"))

        # Get the booked reservation date and start time.
        try:
            reservation_date = datetime.strptime(
                booking["reservation_date"],
                "%Y-%m-%d"
            ).date()

            start_time_value = booking["slot_start_time"]

            # Legacy booking fallback.
            if not start_time_value:
                slot_starts = {
                    1: "09:00",
                    2: "12:00",
                    3: "15:00"
                }

                slot_number = int(booking["slot_number"])
                start_time_value = slot_starts[slot_number]

            start_time = datetime.strptime(
                start_time_value,
                "%H:%M"
            ).time()

            start_datetime = datetime.combine(
                reservation_date,
                start_time
            )

        except (ValueError, TypeError, KeyError):
            conn.rollback()
            flash("Unable to verify the reservation time.")
            return redirect(url_for("my_bookings"))

        # Cancellation is allowed only before the slot starts.
        if datetime.now() >= start_datetime:
            conn.rollback()
            flash(
                "Cancellation is not allowed after the reservation time has started."
            )
            return redirect(url_for("my_bookings"))

        conn.execute("""
            UPDATE bookings
            SET status = 'Cancelled'
            WHERE id = ?
            AND user_id = ?
        """, (booking_id, session["user_id"]))

        # Update seat status for compatibility.
        remaining_bookings = conn.execute("""
            SELECT COUNT(*)
            FROM bookings
            WHERE seat_id = ?
            AND status = 'Booked'
        """, (booking["seat_id"],)).fetchone()[0]

        new_status = (
            "Booked" if remaining_bookings > 0
            else "Available"
        )

        conn.execute("""
            UPDATE seats
            SET status = ?
            WHERE id = ?
        """, (new_status, booking["seat_id"]))

        conn.commit()
        flash("Booking cancelled successfully.")

    except sqlite3.Error:
        conn.rollback()

        logging.exception(
            "Error while cancelling booking %s",
            booking_id
        )

        flash("Unable to cancel booking.")

    finally:
        conn.close()

    return redirect(url_for("my_bookings"))

# ==================================================
#                    ADMIN MODULE
# ==================================================




# ---------------- ADMIN DASHBOARD ----------------

@app.route("/admin")
@admin_required
def admin_dashboard():

    conn = connect_db()

    today = date.today().isoformat()
    current_time = datetime.now().strftime("%H:%M")

    try:
        # ---------------- DASHBOARD COUNTS ----------------

        total_users = conn.execute("""
            SELECT COUNT(*)
            FROM users
            WHERE role = 'user'
        """).fetchone()[0]

        total_workspaces = conn.execute("""
            SELECT COUNT(*)
            FROM workspaces
            WHERE is_active = 1
        """).fetchone()[0]

        # ---------------- TOTAL ACTIVE SEATS ----------------

        total_seats = conn.execute("""
            SELECT COUNT(*)
            FROM seats s
            JOIN workspaces w ON s.workspace_id = w.id
            WHERE s.is_active = 1
            AND w.is_active = 1
        """).fetchone()[0]

        # ---------------- AVAILABLE SEATS ----------------

        available_seats = conn.execute("""
            SELECT COUNT(*)
            FROM seats s
            JOIN workspaces w ON s.workspace_id = w.id

            WHERE s.is_active = 1
            AND w.is_active = 1

            AND NOT EXISTS (
                SELECT 1
                FROM bookings b
                WHERE b.seat_id = s.id
                AND b.status = 'Booked'
                AND (
                    b.reservation_date > ?
                    OR (
                        b.reservation_date = ?
                        AND (
                            (b.slot_number = 1 AND ? < '12:00')
                            OR
                            (b.slot_number = 2 AND ? < '15:00')
                            OR
                            (b.slot_number = 3 AND ? < '18:00')
                        )
                    )
                )
            )
        """, (
            today,
            today,
            current_time,
            current_time,
            current_time
        )).fetchone()[0]

        # ---------------- BOOKED SEATS ----------------

        booked_seats = conn.execute("""
            SELECT COUNT(*)
            FROM seats s
            JOIN workspaces w ON s.workspace_id = w.id

            WHERE s.is_active = 1
            AND w.is_active = 1

            AND EXISTS (
                SELECT 1
                FROM bookings b
                WHERE b.seat_id = s.id
                AND b.status = 'Booked'
                AND (
                    b.reservation_date > ?
                    OR (
                        b.reservation_date = ?
                        AND (
                            (b.slot_number = 1 AND ? < '12:00')
                            OR
                            (b.slot_number = 2 AND ? < '15:00')
                            OR
                            (b.slot_number = 3 AND ? < '18:00')
                        )
                    )
                )
            )
        """, (
            today,
            today,
            current_time,
            current_time,
            current_time
        )).fetchone()[0]

        # ---------------- BOOKING COUNTS ----------------

        # Count unique reservations, not individual seat rows.

        total_bookings = conn.execute("""
            SELECT COUNT(DISTINCT booking_reference)
            FROM bookings
            WHERE booking_reference IS NOT NULL
        """).fetchone()[0]

        cancelled_bookings = conn.execute("""
            SELECT COUNT(DISTINCT booking_reference)
            FROM bookings
            WHERE status = 'Cancelled'
            AND booking_reference IS NOT NULL
        """).fetchone()[0]

        # ---------------- CURRENT ACTIVE BOOKINGS ----------------

        active_bookings = conn.execute("""
            SELECT COUNT(DISTINCT booking_reference)
            FROM bookings
            WHERE status = 'Booked'
            AND booking_reference IS NOT NULL
            AND (
                reservation_date > ?
                OR (
                    reservation_date = ?
                    AND (
                        (slot_number = 1 AND ? < '12:00')
                        OR
                        (slot_number = 2 AND ? < '15:00')
                        OR
                        (slot_number = 3 AND ? < '18:00')
                    )
                )
            )
        """, (
            today,
            today,
            current_time,
            current_time,
            current_time
        )).fetchone()[0]

        # ---------------- SEAT AVAILABILITY ----------------

        seat_availability_percent = (
            round((available_seats / total_seats) * 100)
            if total_seats > 0 else 0
        )

        booked_seat_percent = (
            round((booked_seats / total_seats) * 100)
            if total_seats > 0 else 0
        )

        # ---------------- RECENT BOOKINGS ----------------

        # Multiple seats with the same reference appear in one row.

        recent_bookings = conn.execute("""
            SELECT
                b.booking_reference,
                MAX(b.reservation_date) AS reservation_date,
                MAX(b.slot_number) AS slot_number,
                MAX(b.status) AS status,
                MAX(u.name) AS user_name,
                MAX(w.workspace_name) AS workspace_name,
                GROUP_CONCAT(DISTINCT s.seat_number) AS seat_numbers,
                MAX(b.id) AS latest_id

            FROM bookings b

            LEFT JOIN users u
                ON b.user_id = u.id

            LEFT JOIN seats s
                ON b.seat_id = s.id

            LEFT JOIN workspaces w
                ON s.workspace_id = w.id

            WHERE b.booking_reference IS NOT NULL

            GROUP BY b.booking_reference

            ORDER BY latest_id DESC

            LIMIT 6
        """).fetchall()

        # ---------------- 7-DAY BOOKING TREND ----------------

        today_date = date.today()
        start_date = today_date - timedelta(days=6)

        trend_rows = conn.execute("""
            SELECT
                reservation_date,
                COUNT(DISTINCT booking_reference) AS total

            FROM bookings

            WHERE reservation_date BETWEEN ? AND ?
            AND booking_reference IS NOT NULL

            GROUP BY reservation_date
        """, (
            start_date.isoformat(),
            today_date.isoformat()
        )).fetchall()

        booking_counts = {
            row["reservation_date"]: row["total"]
            for row in trend_rows
        }

        booking_trend = []

        for day_offset in range(6, -1, -1):

            current_day = today_date - timedelta(days=day_offset)
            day_key = current_day.isoformat()

            booking_trend.append({
                "label": current_day.strftime("%d %b"),
                "count": booking_counts.get(day_key, 0)
            })

        max_daily_bookings = max(
            [item["count"] for item in booking_trend] + [1]
        )

        for item in booking_trend:
            item["height"] = round(
                (item["count"] / max_daily_bookings) * 100
            )

    except sqlite3.Error:

        logging.exception("Admin dashboard database error")
        flash("Unable to load dashboard.")
        return redirect(url_for("admin_login"))

    finally:
        conn.close()

    return render_template(
        "admin_dashboard.html",
        total_users=total_users,
        total_workspaces=total_workspaces,
        total_seats=total_seats,
        available_seats=available_seats,
        booked_seats=booked_seats,
        total_bookings=total_bookings,
        cancelled_bookings=cancelled_bookings,
        active_bookings=active_bookings,
        seat_availability_percent=seat_availability_percent,
        booked_seat_percent=booked_seat_percent,
        recent_bookings=recent_bookings,
        booking_trend=booking_trend
    )


# ---------------- ADMIN CHECK-IN HISTORY ----------------

@app.route("/admin/check-in-history", methods=["GET"])
@admin_required
def admin_check_in_history():

    conn = connect_db()

    try:
        check_in_history = conn.execute("""
            SELECT
                b.booking_reference,
                u.name AS user_name,
                b.check_in_time,
                b.checked_in_by,
                b.check_out_time,
                b.checked_out_by
            FROM bookings b
            LEFT JOIN users u ON b.user_id = u.id
            WHERE b.check_in_time IS NOT NULL
            ORDER BY b.check_in_time DESC
        """).fetchall()

    except sqlite3.Error:
        logging.exception("Admin check-in history error")
        flash("Unable to load check-in history.")
        return redirect(url_for("admin_dashboard"))

    finally:
        conn.close()

    return render_template(
        "admin_check_in_history.html",
        check_in_history=check_in_history
    )



# ---------------- BOOKING REPORT HELPER FUNCTIONS ----------------

def get_booking_report_filters(selected_date, selected_workspace,
                               selected_slot, selected_status):

    filters = []
    params = []

    if selected_date:
        filters.append("b.reservation_date = ?")
        params.append(selected_date)

    if selected_workspace:
        filters.append("w.id = ?")
        params.append(selected_workspace)

    # New owner-created time slots
    if selected_slot.startswith("time_"):
        try:
            time_slot_id = int(selected_slot.replace("time_", ""))
            filters.append("b.time_slot_id = ?")
            params.append(time_slot_id)
        except ValueError:
            pass

    # Old fixed time slots
    elif selected_slot.startswith("legacy_"):
        try:
            slot_number = int(selected_slot.replace("legacy_", ""))
            filters.append(
                "(b.time_slot_id IS NULL AND b.slot_number = ?)"
            )
            params.append(slot_number)
        except ValueError:
            pass

    # Backward compatibility with old dropdown values
    elif selected_slot in ["1", "2", "3"]:
        filters.append(
            "(b.time_slot_id IS NULL AND b.slot_number = ?)"
        )
        params.append(int(selected_slot))

    if selected_status in ["Booked", "Cancelled"]:
        filters.append("b.status = ?")
        params.append(selected_status)

    filter_sql = ""

    if filters:
        filter_sql = " AND " + " AND ".join(filters)

    return filter_sql, params


def get_booking_slot_options(conn):

    rows = conn.execute("""
        SELECT
            time_slot_id,
            slot_number,
            MAX(slot_name) AS slot_name,
            MAX(slot_start_time) AS slot_start_time,
            MAX(slot_end_time) AS slot_end_time
        FROM bookings
        WHERE time_slot_id IS NOT NULL
           OR slot_number IS NOT NULL
        GROUP BY time_slot_id, slot_number
        ORDER BY slot_name, slot_number
    """).fetchall()

    slot_options = []

    for slot in rows:

        if slot["time_slot_id"] is not None:
            value = f'time_{slot["time_slot_id"]}'
        else:
            value = f'legacy_{slot["slot_number"]}'

        slot_name = slot["slot_name"]

        if slot_name:
            label = slot_name

            if slot["slot_start_time"] and slot["slot_end_time"]:
                label += (
                    f' ({slot["slot_start_time"]}'
                    f' - {slot["slot_end_time"]})'
                )

        else:
            legacy_options = {
                1: "9 AM - 12 PM",
                2: "12 PM - 3 PM",
                3: "3 PM - 6 PM"
            }

            label = legacy_options.get(
                slot["slot_number"],
                "Time Slot"
            )

        slot_options.append({
            "value": value,
            "label": label
        })

    return slot_options


# ---------------- ADMIN BOOKING REPORTS ----------------

@app.route("/admin/booking-reports")
@admin_required
def admin_booking_reports():

    selected_date = request.args.get("date", "").strip()
    selected_workspace = request.args.get("workspace", "").strip()
    selected_slot = request.args.get("slot", "").strip()
    selected_status = request.args.get("status", "").strip()

    page = request.args.get("page", 1, type=int)
    page = max(page, 1)

    per_page = 20
    offset = (page - 1) * per_page

    conn = connect_db()

    try:

        filter_sql, params = get_booking_report_filters(
            selected_date,
            selected_workspace,
            selected_slot,
            selected_status
        )

        query = """
            SELECT
                b.id AS booking_id,
                b.booking_reference,
                b.reservation_date,
                b.slot_number,
                b.time_slot_id,
                b.slot_name,
                b.slot_start_time,
                b.slot_end_time,
                CASE
                    WHEN TRIM(COALESCE(b.slot_name, '')) != ''
                    THEN
                        b.slot_name ||
                        CASE
                            WHEN b.slot_start_time IS NOT NULL
                                 AND b.slot_end_time IS NOT NULL
                            THEN
                                ' (' || b.slot_start_time ||
                                ' - ' || b.slot_end_time || ')'
                            ELSE ''
                        END
                    ELSE
                        CASE b.slot_number
                            WHEN 1 THEN '9 AM - 12 PM'
                            WHEN 2 THEN '12 PM - 3 PM'
                            WHEN 3 THEN '3 PM - 6 PM'
                            ELSE 'N/A'
                        END
                END AS slot_display,
                b.status,
                b.check_in_time,
                b.checked_in_by,
                b.check_out_time,
                b.checked_out_by,
                s.seat_number,
                w.workspace_name,
                wb.location AS branch_location,
                wb.city AS branch_city,
                wb.address AS branch_address,
                u.name AS user_name,
                u.email AS user_email
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            JOIN workspace_branches wb ON s.branch_id = wb.id
            JOIN users u ON b.user_id = u.id
            WHERE 1 = 1
        """ + filter_sql

        count_query = """
            SELECT COUNT(*)
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            JOIN workspace_branches wb ON s.branch_id = wb.id
            JOIN users u ON b.user_id = u.id
            WHERE 1 = 1
        """ + filter_sql

        total_records = conn.execute(
            count_query,
            params
        ).fetchone()[0]

        total_pages = max(
            1,
            (total_records + per_page - 1) // per_page
        )

        if page > total_pages:
            page = total_pages

        offset = (page - 1) * per_page

        query += """
            ORDER BY b.id DESC
            LIMIT ? OFFSET ?
        """

        bookings = conn.execute(
            query,
            params + [per_page, offset]
        ).fetchall()

        workspaces = conn.execute("""
            SELECT id, workspace_name
            FROM workspaces
            WHERE is_active = 1
            ORDER BY workspace_name
        """).fetchall()

        slot_options = get_booking_slot_options(conn)

    except sqlite3.Error:
        logging.exception("Admin booking reports error")
        flash("Unable to load booking reports.")
        return redirect(url_for("admin_dashboard"))

    finally:
        conn.close()

    return render_template(
        "admin_booking_reports.html",
        bookings=bookings,
        slot_options=slot_options,
        workspaces=workspaces,
        selected_date=selected_date,
        selected_workspace=selected_workspace,
        selected_slot=selected_slot,
        selected_status=selected_status,
        page=page,
        total_pages=total_pages,
        total_records=total_records
    )


# ---------------- EXPORT BOOKING REPORTS CSV ----------------

@app.route("/admin/booking-reports/export")
@admin_required
def export_booking_reports():

    selected_date = request.args.get("date", "").strip()
    selected_workspace = request.args.get("workspace", "").strip()
    selected_slot = request.args.get("slot", "").strip()
    selected_status = request.args.get("status", "").strip()

    conn = connect_db()

    try:

        filter_sql, params = get_booking_report_filters(
            selected_date,
            selected_workspace,
            selected_slot,
            selected_status
        )

        query = """
            SELECT
                b.booking_reference,
                u.name AS user_name,
                u.email AS user_email,
                w.workspace_name,
                wb.location AS branch_location,
                wb.city AS branch_city,
                s.seat_number,
                b.reservation_date,
                CASE
                    WHEN TRIM(COALESCE(b.slot_name, '')) != ''
                    THEN
                        b.slot_name ||
                        CASE
                            WHEN b.slot_start_time IS NOT NULL
                                 AND b.slot_end_time IS NOT NULL
                            THEN
                                ' (' || b.slot_start_time ||
                                ' - ' || b.slot_end_time || ')'
                            ELSE ''
                        END
                    ELSE
                        CASE b.slot_number
                            WHEN 1 THEN '9 AM - 12 PM'
                            WHEN 2 THEN '12 PM - 3 PM'
                            WHEN 3 THEN '3 PM - 6 PM'
                            ELSE 'N/A'
                        END
                END AS slot_display,
                b.status
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            JOIN workspace_branches wb ON s.branch_id = wb.id
            JOIN users u ON b.user_id = u.id
            WHERE 1 = 1
        """ + filter_sql

        query += " ORDER BY b.id DESC"

        bookings = conn.execute(
            query,
            params
        ).fetchall()

    except sqlite3.Error:
        logging.exception("CSV export error")
        flash("Unable to export booking reports.")
        return redirect(url_for("admin_booking_reports"))

    finally:
        conn.close()

    output = StringIO()
    writer = csv.writer(output)

    writer.writerow([
        "Reference ID",
        "User Name",
        "Email",
        "Workspace",
        "Location",
        "Seat",
        "Reservation Date",
        "Time Slot",
        "Status"
    ])

    for booking in bookings:

        location = (
            f'{booking["branch_location"]}, {booking["branch_city"]}'
            if booking["branch_city"]
            and booking["branch_city"] != booking["branch_location"]
            else booking["branch_city"]
            or booking["branch_location"]
            or "N/A"
        )

        writer.writerow([
            booking["booking_reference"] or "N/A",
            booking["user_name"],
            booking["user_email"],
            booking["workspace_name"],
            location,
            booking["seat_number"],
            booking["reservation_date"] or "N/A",
            booking["slot_display"],
            booking["status"]
        ])

    csv_data = BytesIO(output.getvalue().encode("utf-8-sig"))
    output.close()
    csv_data.seek(0)

    return send_file(
        csv_data,
        mimetype="text/csv",
        as_attachment=True,
        download_name="Booking_Reports.csv"
    )


# ---------------- EXPORT BOOKING REPORTS EXCEL ----------------

@app.route("/admin/booking-reports/export-excel")
@admin_required
def export_booking_reports_excel():

    selected_date = request.args.get("date", "").strip()
    selected_workspace = request.args.get("workspace", "").strip()
    selected_slot = request.args.get("slot", "").strip()
    selected_status = request.args.get("status", "").strip()

    conn = connect_db()

    try:

        filter_sql, params = get_booking_report_filters(
            selected_date,
            selected_workspace,
            selected_slot,
            selected_status
        )

        query = """
            SELECT
                b.booking_reference,
                u.name AS user_name,
                u.email AS user_email,
                w.workspace_name,
                wb.location AS branch_location,
                wb.city AS branch_city,
                s.seat_number,
                b.reservation_date,
                CASE
                    WHEN TRIM(COALESCE(b.slot_name, '')) != ''
                    THEN
                        b.slot_name ||
                        CASE
                            WHEN b.slot_start_time IS NOT NULL
                                 AND b.slot_end_time IS NOT NULL
                            THEN
                                ' (' || b.slot_start_time ||
                                ' - ' || b.slot_end_time || ')'
                            ELSE ''
                        END
                    ELSE
                        CASE b.slot_number
                            WHEN 1 THEN '9 AM - 12 PM'
                            WHEN 2 THEN '12 PM - 3 PM'
                            WHEN 3 THEN '3 PM - 6 PM'
                            ELSE 'N/A'
                        END
                END AS slot_display,
                b.status
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            JOIN workspace_branches wb ON s.branch_id = wb.id
            JOIN users u ON b.user_id = u.id
            WHERE 1 = 1
        """ + filter_sql

        query += " ORDER BY b.id DESC"

        bookings = conn.execute(
            query,
            params
        ).fetchall()

    except sqlite3.Error:
        logging.exception("Excel export error")
        flash("Unable to export booking reports.")
        return redirect(url_for("admin_booking_reports"))

    finally:
        conn.close()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Booking Reports"

    headers = [
        "Reference ID",
        "User Name",
        "Email",
        "Workspace",
        "Location",
        "Seat",
        "Reservation Date",
        "Time Slot",
        "Status"
    ]

    sheet.append(headers)

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="142D4E",
            end_color="142D4E",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    for booking in bookings:

        location = (
            f'{booking["branch_location"]}, {booking["branch_city"]}'
            if booking["branch_city"]
            and booking["branch_city"] != booking["branch_location"]
            else booking["branch_city"]
            or booking["branch_location"]
            or "N/A"
        )

        sheet.append([
            booking["booking_reference"] or "N/A",
            booking["user_name"],
            booking["user_email"],
            booking["workspace_name"],
            location,
            booking["seat_number"],
            booking["reservation_date"] or "N/A",
            booking["slot_display"],
            booking["status"]
        ])

    column_widths = [25, 20, 30, 25, 25, 12, 20, 30, 15]

    for index, width in enumerate(column_widths, start=1):
        sheet.column_dimensions[
            sheet.cell(row=1, column=index).column_letter
        ].width = width

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    excel_file = BytesIO()
    workbook.save(excel_file)
    excel_file.seek(0)

    return send_file(
        excel_file,
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        as_attachment=True,
        download_name="Booking_Reports.xlsx"
    )



# ---------------- ADMIN MANAGE USERS ----------------

@app.route("/admin/users")
@admin_required
def admin_users():

    search = request.args.get("search", "").strip()
    conn = connect_db()

    try:
        users = conn.execute("""
            SELECT
                id,
                name,
                email,
                is_active
            FROM users
            WHERE role = 'user'
            AND (
                name LIKE ?
                OR email LIKE ?
            )
            ORDER BY id DESC
        """, (f"%{search}%", f"%{search}%")).fetchall()

    finally:
        conn.close()

    return render_template(
        "admin_users.html",
        users=users,
        search=search
    )


# ---------------- VIEW USER DETAILS ----------------

@app.route("/admin/users/<int:user_id>")
@admin_required
def view_user(user_id):

    conn = connect_db()

    try:
        user = conn.execute("""
            SELECT id, name, email, is_active
            FROM users
            WHERE id = ?
            AND role = 'user'
        """, (user_id,)).fetchone()

    finally:
        conn.close()

    if not user:
        flash("User not found.")
        return redirect(url_for("admin_users"))

    return render_template(
        "view_user.html",
        user=user
    )


# ---------------- EDIT USER DETAILS ----------------

@app.route(
    "/admin/users/<int:user_id>/edit",
    methods=["GET", "POST"]
)
@admin_required
def edit_user(user_id):

    conn = connect_db()

    try:
        user = conn.execute("""
            SELECT id, name, email, is_active
            FROM users
            WHERE id = ?
            AND role = 'user'
        """, (user_id,)).fetchone()

        if not user:
            flash("User not found.")
            return redirect(url_for("admin_users"))

        if request.method == "POST":

            name = request.form.get("name", "").strip()
            email = request.form.get("email", "").strip().lower()

            if not name or not email:
                flash("Please enter both name and email.")
                return render_template("edit_user.html", user=user)

            if not re.match(
                r"^[^@\s]+@[^@\s]+\.[^@\s]+$",
                email
            ):
                flash("Please enter a valid email address.")
                return render_template("edit_user.html", user=user)

            try:
                conn.execute("""
                    UPDATE users
                    SET name = ?, email = ?
                    WHERE id = ?
                    AND role = 'user'
                """, (name, email, user_id))

                conn.commit()

                flash("User details updated successfully.")

                return redirect(
                    url_for("view_user", user_id=user_id)
                )

            except sqlite3.IntegrityError:
                conn.rollback()
                flash("This email address is already registered.")
                return render_template("edit_user.html", user=user)

    finally:
        conn.close()

    return render_template(
        "edit_user.html",
        user=user
    )


# ---------------- DEACTIVATE / REACTIVATE USER ----------------

@app.route(
    "/admin/users/<int:user_id>/toggle-status",
    methods=["POST"]
)
@admin_required
def toggle_user_status(user_id):

    conn = connect_db()

    try:
        user = conn.execute("""
            SELECT id, is_active
            FROM users
            WHERE id = ?
            AND role = 'user'
        """, (user_id,)).fetchone()

        if not user:
            flash("User not found.")
            return redirect(url_for("admin_users"))

        new_status = 0 if user["is_active"] == 1 else 1

        conn.execute("""
            UPDATE users
            SET is_active = ?
            WHERE id = ?
            AND role = 'user'
        """, (new_status, user_id))

        conn.commit()

        if new_status == 1:
            flash("User account activated successfully.")
        else:
            flash("User account deactivated successfully.")

    except sqlite3.Error:
        conn.rollback()
        logging.exception("User status update error")
        flash("Unable to update user status.")

    finally:
        conn.close()

    return redirect(
        url_for("view_user", user_id=user_id)
    )

# ---------------- ADMIN REVIEW OPERATOR APPLICATIONS ----------------

@app.route("/admin/operator-applications", methods=["GET", "POST"])
@admin_required
def admin_operator_applications():

    conn = connect_db()

    try:

        if request.method == "POST":

            application_id = request.form.get("application_id", "").strip()
            action = request.form.get("action", "").strip()

            if not application_id.isdigit():
                flash("Invalid application.", "error")
                return redirect(url_for("admin_operator_applications"))

            application_id = int(application_id)

            application = conn.execute("""
                SELECT *
                FROM owner_applications
                WHERE id = ?
                AND status = 'Pending'
            """, (application_id,)).fetchone()

            if not application:
                flash("Pending application not found.", "error")
                return redirect(url_for("admin_operator_applications"))

            
            # ---------------- REJECT APPLICATION ----------------

            if action == "reject":

                rejection_reason = request.form.get(
                    "rejection_reason", ""
                ).strip()

                if not rejection_reason:
                    flash(
                        "Please enter a reason for rejecting this operator application.",
                        "error"
                    )
                    return redirect(
                        url_for("admin_operator_applications")
                    )

                conn.execute("""
                    UPDATE owner_applications
                    SET status = 'Rejected',
                        rejection_reason = ?,
                        reviewed_by = ?,
                        reviewed_at = CURRENT_TIMESTAMP
                    WHERE id = ?
                    AND status = 'Pending'
                """, (
                    rejection_reason,
                    session["user_id"],
                    application_id
                ))

                conn.commit()

                flash(
                    "Operator application rejected successfully.",
                    "success"
                )

                return redirect(
                    url_for("admin_operator_applications")
                )


            # ---------------- APPROVE APPLICATION ----------------

            elif action == "approve":

                workspace_id = request.form.get("workspace_id", "").strip()

                if not workspace_id.isdigit():
                    flash("Please select a valid workspace.", "error")
                    return redirect(url_for("admin_operator_applications"))

                workspace_id = int(workspace_id)

                existing_user = conn.execute("""
                    SELECT id
                    FROM users
                    WHERE LOWER(email) = LOWER(?)
                """, (application["email"],)).fetchone()

                if existing_user:
                    flash(
                        "This operator email is already registered. "
                        "Please check the existing owner account.",
                        "error"
                    )
                    return redirect(url_for("admin_operator_applications"))

                # Check workspace availability

                available_workspace = conn.execute("""
                    SELECT w.id
                    FROM workspaces w
                    WHERE w.id = ?
                    AND w.is_active = 1
                    AND NOT EXISTS (
                        SELECT 1
                        FROM workspace_owners wo
                        WHERE wo.workspace_id = w.id
                    )
                """, (workspace_id,)).fetchone()

                if not available_workspace:
                    flash(
                        "This workspace is already assigned or inactive. "
                        "Please select another workspace.",
                        "error"
                    )
                    return redirect(url_for("admin_operator_applications"))

                try:

                    # Create approved owner account

                    cursor = conn.execute("""
                        INSERT INTO users (
                            name,
                            email,
                            password,
                            role,
                            is_active
                        )
                        VALUES (?, ?, ?, 'owner', 1)
                    """, (
                        application["name"],
                        application["email"],
                        application["password"]
                    ))

                    owner_id = cursor.lastrowid

                    # Assign selected workspace

                    conn.execute("""
                        INSERT INTO workspace_owners (
                            owner_id,
                            workspace_id
                        )
                        VALUES (?, ?)
                    """, (owner_id, workspace_id))

                    # Update application status

                    conn.execute("""
                        UPDATE owner_applications
                        SET status = 'Approved',
                            reviewed_by = ?,
                            reviewed_at = CURRENT_TIMESTAMP
                        WHERE id = ?
                        AND status = 'Pending'
                    """, (session["user_id"], application_id))

                    conn.commit()

                    flash(
                        "Operator approved and workspace assigned successfully.",
                        "success"
                    )

                except sqlite3.Error:

                    conn.rollback()
                    logging.exception("Operator approval error")

                    flash(
                        "Unable to approve operator. Please try again.",
                        "error"
                    )

                return redirect(url_for("admin_operator_applications"))

            else:

                flash("Invalid application action.", "error")
                return redirect(url_for("admin_operator_applications"))

        # ---------------- GET PENDING APPLICATIONS ----------------

        applications = conn.execute("""
            SELECT *
            FROM owner_applications
            WHERE status = 'Pending'
            ORDER BY created_at ASC
        """).fetchall()

        # ---------------- GET AVAILABLE WORKSPACES ----------------

        available_workspaces = conn.execute("""
            SELECT
                w.id,
                w.workspace_name,
                w.location
            FROM workspaces w
            WHERE w.is_active = 1
            AND NOT EXISTS (
                SELECT 1
                FROM workspace_owners wo
                WHERE wo.workspace_id = w.id
            )
            ORDER BY w.workspace_name ASC
        """).fetchall()

    except sqlite3.Error:

        conn.rollback()
        logging.exception("Admin operator applications error")

        flash("Unable to load operator applications.", "error")

        return redirect(url_for("admin_dashboard"))

    finally:
        conn.close()

    return render_template(
        "admin_operator_applications.html",
        applications=applications,
        available_workspaces=available_workspaces
    )




# ---------------- ADMIN MANAGE WORKSPACE OWNERS ----------------

@app.route("/admin/owners", methods=["GET"])
@admin_required
def admin_owners():

    conn = connect_db()

    try:

        # ---------------- DISPLAY EXISTING OWNERS ----------------

        owners = conn.execute("""
            SELECT
                u.id,
                u.name,
                u.email,
                u.is_active,
                GROUP_CONCAT(
                    w.workspace_name || ' (' || w.location || ')',
                    ', '
                ) AS assigned_workspaces
            FROM users u
            LEFT JOIN workspace_owners wo
                ON u.id = wo.owner_id
            LEFT JOIN workspaces w
                ON wo.workspace_id = w.id
            WHERE u.role = 'owner'
            GROUP BY u.id, u.name, u.email, u.is_active
            ORDER BY u.id DESC
        """).fetchall()

        # ---------------- DISPLAY ALL ACTIVE WORKSPACES ----------------

        workspaces = conn.execute("""
            SELECT
                w.id,
                w.workspace_name,
                w.location,
                GROUP_CONCAT(u.name, ', ') AS assigned_owner
            FROM workspaces w
            LEFT JOIN workspace_owners wo
                ON w.id = wo.workspace_id
            LEFT JOIN users u
                ON wo.owner_id = u.id
            WHERE w.is_active = 1
            GROUP BY
                w.id,
                w.workspace_name,
                w.location
            ORDER BY w.workspace_name ASC
        """).fetchall()

    except sqlite3.Error:

        logging.exception("Admin owner management error")
        flash("Unable to manage workspace owners.", "error")

        return redirect(url_for("admin_dashboard"))

    finally:
        conn.close()

    return render_template(
        "admin_owners.html",
        owners=owners,
        workspaces=workspaces
    )





# ---------------- ADMIN WORKSPACE LIST / CREATE ----------------

@app.route("/admin/workspaces", methods=["GET", "POST"])
@admin_required
def admin_workspaces():

    conn = connect_db()

    try:
        if request.method == "POST":

            workspace_name = request.form.get(
                "workspace_name", ""
            ).strip()

            location = request.form.get(
                "location", ""
            ).strip()

            if not workspace_name or not location:
                flash("Please enter workspace name and location.")
                return redirect(url_for("admin_workspaces"))

            existing_workspace = conn.execute("""
                SELECT id
                FROM workspaces
                WHERE LOWER(TRIM(workspace_name)) = LOWER(?)
                AND LOWER(TRIM(location)) = LOWER(?)
                AND is_active = 1
            """, (workspace_name, location)).fetchone()

            if existing_workspace:
                flash(
                    "This workspace already exists. "
                    "Duplicate workspaces are not allowed."
                )
                return redirect(url_for("admin_workspaces"))

            cursor = conn.execute("""
                INSERT INTO workspaces (workspace_name, location)
                VALUES (?, ?)
            """, (workspace_name, location))

            workspace_id = cursor.lastrowid

            # Create the primary approved branch
            conn.execute("""
                INSERT INTO workspace_branches (
                    workspace_id,
                    location,
                    status,
                    is_primary,
                    submitted_by,
                    reviewed_by,
                    reviewed_at
                )
                VALUES (?, ?, 'Approved', 1, ?, ?, CURRENT_TIMESTAMP)
            """, (
                workspace_id,
                location,
                session["user_id"],
                session["user_id"]
            ))

            conn.commit()

            flash("Workspace added successfully.")
            return redirect(url_for("admin_workspaces"))

        workspace_rows = conn.execute("""
            SELECT
                w.*,
                u.name AS assigned_owner
            FROM workspaces w
            LEFT JOIN workspace_owners wo
                ON w.id = wo.workspace_id
            LEFT JOIN users u
                ON wo.owner_id = u.id
            WHERE w.is_active = 1
            ORDER BY w.id DESC
        """).fetchall()

        workspace_list = []

        for row in workspace_rows:

            workspace = dict(row)

            workspace["branches"] = conn.execute("""
                SELECT
                    id,
                    location,
                    address,
                    city,
                    status,
                    is_primary
                FROM workspace_branches
                WHERE workspace_id = ?
                ORDER BY
                    is_primary DESC,
                    CASE
                        WHEN status = 'Approved' THEN 0
                        WHEN status = 'Pending' THEN 1
                        ELSE 2
                    END
            """, (workspace["id"],)).fetchall()

            workspace_list.append(workspace)

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Admin workspace error")
        flash("Unable to process workspaces.")
        return redirect(url_for("admin_dashboard"))

    finally:
        conn.close()

    return render_template(
        "admin_workspaces.html",
        workspaces=workspace_list
    )


# ---------------- ADMIN UPDATE WORKSPACE ----------------

@app.route(
    "/admin/workspace/update/<int:workspace_id>",
    methods=["POST"]
)
@admin_required
def admin_update_workspace(workspace_id):

    workspace_name = request.form.get(
        "workspace_name", ""
    ).strip()

    location = request.form.get(
        "location", ""
    ).strip()

    if not workspace_name or not location:
        flash("Please fill all workspace fields.")
        return redirect(url_for("admin_workspaces"))

    conn = connect_db()

    try:
        current_workspace = conn.execute("""
            SELECT id
            FROM workspaces
            WHERE id = ?
            AND is_active = 1
        """, (workspace_id,)).fetchone()

        if not current_workspace:
            flash("Active workspace not found.")
            return redirect(url_for("admin_workspaces"))

        existing_workspace = conn.execute("""
            SELECT id
            FROM workspaces
            WHERE LOWER(TRIM(workspace_name)) = LOWER(?)
            AND LOWER(TRIM(location)) = LOWER(?)
            AND is_active = 1
            AND id != ?
        """, (
            workspace_name,
            location,
            workspace_id
        )).fetchone()

        if existing_workspace:
            flash(
                "Another workspace with the same name "
                "and location already exists."
            )
            return redirect(url_for("admin_workspaces"))

        conn.execute("""
            UPDATE workspaces
            SET workspace_name = ?, location = ?
            WHERE id = ?
            AND is_active = 1
        """, (
            workspace_name,
            location,
            workspace_id
        ))
        conn.execute("""
            UPDATE workspace_branches
            SET location = ?
            WHERE workspace_id = ?
            AND is_primary = 1
        """, (location, workspace_id))

        conn.commit()
        flash("Workspace updated successfully.")

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Workspace update error")
        flash("Unable to update workspace.")

    finally:
        conn.close()

    return redirect(url_for("admin_workspaces"))


# ---------------- ADMIN DEACTIVATE WORKSPACE ----------------

@app.route(
    "/admin/workspace/deactivate/<int:workspace_id>",
    methods=["POST"]
)
@admin_required
def admin_deactivate_workspace(workspace_id):

    conn = connect_db()

    try:
        workspace = conn.execute("""
            SELECT *
            FROM workspaces
            WHERE id = ?
            AND is_active = 1
        """, (workspace_id,)).fetchone()

        if workspace is None:
            flash("Workspace not found or already inactive.")
            return redirect(url_for("admin_workspaces"))

        active_booking = conn.execute("""
            SELECT COUNT(*)
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            WHERE s.workspace_id = ?
            AND b.status = 'Booked'
        """, (workspace_id,)).fetchone()[0]

        if active_booking > 0:
            flash(
                "Cannot deactivate workspace. "
                "It has active bookings."
            )
            return redirect(url_for("admin_workspaces"))

        cursor = conn.execute("""
            UPDATE workspaces
            SET is_active = 0
            WHERE id = ?
            AND is_active = 1
        """, (workspace_id,))

        conn.commit()

        if cursor.rowcount == 0:
            flash("Workspace could not be deactivated.")
        else:
            flash("Workspace deactivated successfully.")

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Workspace deactivation error")
        flash("Unable to deactivate workspace.")

    finally:
        conn.close()

    return redirect(url_for("admin_workspaces"))



# ---------------- ADMIN SEAT LIST / CREATE ----------------

@app.route(
    "/admin/workspace/<int:workspace_id>/seats",
    methods=["GET", "POST"]
)
@admin_required
def admin_seats(workspace_id):

    conn = connect_db()

    try:
        workspace = conn.execute("""
            SELECT *
            FROM workspaces
            WHERE id = ?
        """, (workspace_id,)).fetchone()

        if workspace is None:
            flash("Workspace not found.")
            return redirect(url_for("admin_workspaces"))

        if request.method == "POST":

            if workspace["is_active"] != 1:
                flash("Cannot add seats to an inactive workspace.")
                return redirect(url_for("admin_workspaces"))

            seat_number = request.form.get(
                "seat_number", ""
            ).strip().upper()

            if not seat_number:
                flash("Please enter a seat number.")
                return redirect(url_for(
                    "admin_seats",
                    workspace_id=workspace_id
                ))

            try:
                conn.execute("""
                    INSERT INTO seats
                    (workspace_id, seat_number, status, is_active)
                    VALUES (?, ?, 'Available', 1)
                """, (workspace_id, seat_number))

                conn.commit()
                flash("Seat added successfully.")

            except sqlite3.IntegrityError:
                conn.rollback()
                flash("This seat number already exists in this workspace.")

            return redirect(url_for(
                "admin_seats",
                workspace_id=workspace_id
            ))

        # ---------------- CURRENT DATE AND TIME ----------------

        today = date.today().isoformat()
        current_time = datetime.now().strftime("%H:%M")

        # ---------------- LOAD SEATS WITH CALCULATED STATUS ----------------

        seats = conn.execute("""
            SELECT
                s.id,
                s.workspace_id,
                s.seat_number,
                s.is_active,

                CASE
                    WHEN EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?

                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN 'Booked'
                    ELSE 'Available'
                END AS status

            FROM seats s

            WHERE s.workspace_id = ?
            AND s.is_active = 1

            ORDER BY s.seat_number
        """, (
            today,
            today,
            current_time,
            current_time,
            current_time,
            workspace_id
        )).fetchall()

    except sqlite3.Error:
        logging.exception("Admin seat page error")
        flash("Unable to load seats.")
        return redirect(url_for("admin_workspaces"))

    finally:
        conn.close()

    return render_template(
        "admin_seats.html",
        workspace=workspace,
        seats=seats
    )


# ---------------- ADMIN UPDATE SEAT ----------------

@app.route(
    "/admin/seat/update/<int:seat_id>",
    methods=["POST"]
)
@admin_required
def admin_update_seat(seat_id):

    conn = connect_db()
    workspace_id = None

    try:
        today = date.today().isoformat()
        current_time = datetime.now().strftime("%H:%M")

        seat = conn.execute("""
            SELECT
                s.*,

                CASE
                    WHEN EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?

                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN 'Booked'
                    ELSE 'Available'
                END AS effective_status

            FROM seats s
            WHERE s.id = ?
        """, (
            today,
            today,
            current_time,
            current_time,
            current_time,
            seat_id
        )).fetchone()

        if seat is None:
            flash("Seat not found.")
            return redirect(url_for("admin_workspaces"))

        workspace_id = seat["workspace_id"]

        if seat["is_active"] != 1:
            flash("Cannot update an inactive seat.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=workspace_id
            ))

        if seat["effective_status"] == "Booked":
            flash("Cannot update a currently or upcoming booked seat.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=workspace_id
            ))

        seat_number = request.form.get(
            "seat_number", ""
        ).strip().upper()

        if not seat_number:
            flash("Please enter a seat number.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=workspace_id
            ))

        cursor = conn.execute("""
            UPDATE seats
            SET seat_number = ?
            WHERE id = ?
            AND is_active = 1

            AND NOT EXISTS (
                SELECT 1
                FROM bookings b
                WHERE b.seat_id = seats.id
                AND b.status = 'Booked'
                AND (
                    b.reservation_date > ?

                    OR (
                        b.reservation_date = ?
                        AND (
                            (b.slot_number = 1 AND ? < '12:00')
                            OR
                            (b.slot_number = 2 AND ? < '15:00')
                            OR
                            (b.slot_number = 3 AND ? < '18:00')
                        )
                    )
                )
            )
        """, (
            seat_number,
            seat_id,
            today,
            today,
            current_time,
            current_time,
            current_time
        ))

        conn.commit()

        if cursor.rowcount == 0:
            flash("Seat could not be updated.")
        else:
            flash("Seat updated successfully.")

    except sqlite3.IntegrityError:
        conn.rollback()
        flash("This seat number already exists in the workspace.")

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Seat update error")
        flash("Unable to update seat.")

    finally:
        conn.close()

    if workspace_id is None:
        return redirect(url_for("admin_workspaces"))

    return redirect(url_for(
        "admin_seats",
        workspace_id=workspace_id
    ))


# ---------------- ADMIN DEACTIVATE SEAT ----------------

@app.route(
    "/admin/seat/deactivate/<int:seat_id>",
    methods=["POST"]
)
@admin_required
def admin_deactivate_seat(seat_id):

    conn = connect_db()
    workspace_id = None

    try:
        today = date.today().isoformat()
        current_time = datetime.now().strftime("%H:%M")

        seat = conn.execute("""
            SELECT
                s.*,

                CASE
                    WHEN EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.status = 'Booked'
                        AND (
                            b.reservation_date > ?

                            OR (
                                b.reservation_date = ?
                                AND (
                                    (b.slot_number = 1 AND ? < '12:00')
                                    OR
                                    (b.slot_number = 2 AND ? < '15:00')
                                    OR
                                    (b.slot_number = 3 AND ? < '18:00')
                                )
                            )
                        )
                    )
                    THEN 'Booked'
                    ELSE 'Available'
                END AS effective_status

            FROM seats s
            WHERE s.id = ?
        """, (
            today,
            today,
            current_time,
            current_time,
            current_time,
            seat_id
        )).fetchone()

        if seat is None:
            flash("Seat not found.")
            return redirect(url_for("admin_workspaces"))

        workspace_id = seat["workspace_id"]

        if seat["is_active"] != 1:
            flash("This seat is already inactive.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=workspace_id
            ))

        if seat["effective_status"] == "Booked":
            flash("Cannot deactivate a currently or upcoming booked seat.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=workspace_id
            ))

        cursor = conn.execute("""
            UPDATE seats
            SET is_active = 0
            WHERE id = ?
            AND is_active = 1

            AND NOT EXISTS (
                SELECT 1
                FROM bookings b
                WHERE b.seat_id = seats.id
                AND b.status = 'Booked'
                AND (
                    b.reservation_date > ?

                    OR (
                        b.reservation_date = ?
                        AND (
                            (b.slot_number = 1 AND ? < '12:00')
                            OR
                            (b.slot_number = 2 AND ? < '15:00')
                            OR
                            (b.slot_number = 3 AND ? < '18:00')
                        )
                    )
                )
            )
        """, (
            seat_id,
            today,
            today,
            current_time,
            current_time,
            current_time
        ))

        conn.commit()

        if cursor.rowcount == 0:
            flash("Seat could not be deactivated.")
        else:
            flash("Seat deactivated successfully.")

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Seat deactivation error")
        flash("Unable to deactivate seat.")
        return redirect(url_for("admin_workspaces"))

    finally:
        conn.close()

    return redirect(url_for(
        "admin_seats",
        workspace_id=workspace_id
    ))


# ---------------- ADMIN MANAGE WORKSPACE LOCATIONS ----------------

@app.route("/admin/workspace-locations", methods=["GET", "POST"])
@admin_required
def admin_manage_workspace_locations():

    conn = connect_db()

    try:

        # Handle Approve / Reject
        if request.method == "POST":

            branch_id = request.form.get("branch_id", type=int)
            action = request.form.get("action")
            rejection_reason = request.form.get(
                "rejection_reason", ""
            ).strip()
            print("\n---------- ADMIN REJECTION DEBUG ----------")
            print("Branch ID:", branch_id)
            print("Action:", action)
            print("Reason received:", repr(rejection_reason))
            print("--------------------------------------------\n")

            if not branch_id or action not in ["approve", "reject"]:
                flash("Invalid location request.", "error")

            elif action == "reject" and not rejection_reason:
                flash(
                    "Please enter a reason for rejecting this location.",
                    "error"
                )

            else:

                new_status = (
                    "Approved" if action == "approve" else "Rejected"
                )

                # Save approval or rejection details
                cursor = conn.execute("""
                    UPDATE workspace_branches
                    SET status = ?,
                        rejection_reason = ?,
                        reviewed_by = ?,
                        reviewed_at = CURRENT_TIMESTAMP
                    WHERE id = ?
                    AND status = 'Pending'
                    AND is_primary = 0
                """, (
                    new_status,
                    rejection_reason if action == "reject" else None,
                    session["user_id"],
                    branch_id
                ))

                if cursor.rowcount > 0:
                    conn.commit()

                    flash(
                        f"Location {new_status.lower()} successfully.",
                        "success"
                    )

                else:
                    flash(
                        "Location not found or already reviewed.",
                        "error"
                    )

            return redirect(
                url_for("admin_manage_workspace_locations")
            )

        # Fetch all workspace locations
        branches = conn.execute("""
            SELECT
                wb.*,
                w.workspace_name
            FROM workspace_branches wb
            JOIN workspaces w
                ON wb.workspace_id = w.id
            ORDER BY
                CASE
                    WHEN wb.status = 'Pending' THEN 0
                    WHEN wb.status = 'Approved' THEN 1
                    ELSE 2
                END,
                wb.created_at DESC
        """).fetchall()

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Admin workspace locations error")
        flash("Unable to load workspace locations.", "error")
        return redirect(url_for("admin_dashboard"))

    finally:
        conn.close()
            # TEMPORARY DEBUG: Check saved rejection reasons
    for branch in branches:
        print(
            "Location:", branch["location"],
            "| Status:", branch["status"],
            "| Rejection Reason:", branch["rejection_reason"]
        )

    return render_template(
        "admin_manage_locations.html",
        branches=branches
    )

# ---------------- ERROR HANDLING ----------------

@app.errorhandler(404)
def page_not_found(error):

    logging.warning("404 Error: Page not found")

    return "Page not found. Please check the URL.", 404


@app.errorhandler(500)
def internal_server_error(error):

    logging.exception("500 Error: Internal server error")

    original_error = getattr(error, "original_exception", None)

    if original_error:
        logging.error("Original error: %r", original_error)

    return "Something went wrong. Please try again later.", 500


# ---------------- RUN APPLICATION ----------------
print("REGISTERED WORKSPACE DETAILS ROUTES:")

for rule in app.url_map.iter_rules():
    if rule.endpoint == "workspace_details":
        print(rule)

if __name__ == "__main__":

    create_table()

    print("Database created successfully")
    print("Starting Flask server...")

    app.run(
        host="0.0.0.0",
        port=5000,
        debug=False,
        use_reloader=False
    )
