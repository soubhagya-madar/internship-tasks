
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
from io import StringIO
from functools import wraps
from datetime import datetime, date
from io import BytesIO
from xml.sax.saxutils import escape

from werkzeug.security import generate_password_hash, check_password_hash
from flask_wtf.csrf import CSRFProtect

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle
)



# ---------------- LOGGING CONFIGURATION ----------------

logging.basicConfig(
    filename="app.log",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

logging.info("Application logging started")


# ---------------- FLASK CONFIGURATION ----------------

app = Flask(__name__)
template_source = app.jinja_loader.get_source(
    app.jinja_env, "my_bookings.html"
)[0]

print("MODIFY ENDPOINT IN TEMPLATE:", "modify_booking" in template_source)
print("MODIFY BUTTON TEXT IN TEMPLATE:", "Modify Booking" in template_source)
print("TEMPLATE FILE:", app.jinja_loader.get_source(
    app.jinja_env, "my_bookings.html"
)[1])
print("FLASK ROOT PATH:", app.root_path)
print("TEMPLATE SEARCH PATH:", app.jinja_loader.searchpath)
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
            return redirect(url_for("login"))

        if session.get("role") != "admin":
            flash("Admin access required.")
            return redirect(url_for("workspaces"))

        return function(*args, **kwargs)

    return wrapper




# ---------------- CREATE TABLES ----------------

def create_table():

    conn = connect_db()
    cursor = conn.cursor()

    try:

        # ---------------- CREATE USERS TABLE ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'user'
            )
        """)

        # ---------------- CREATE WORKSPACES TABLE ----------------

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS workspaces (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                workspace_name TEXT NOT NULL,
                location TEXT NOT NULL,
                is_active INTEGER NOT NULL DEFAULT 1
            )
        """)

        # ---------------- CREATE SEATS TABLE ----------------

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

        # ---------------- CREATE BOOKINGS TABLE ----------------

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

        # ---------------- DATABASE MIGRATIONS ----------------

        migrations = {
            "users": [
                ("role", "TEXT NOT NULL DEFAULT 'user'"),
                ("is_active", "INTEGER NOT NULL DEFAULT 1")
            ],

            "workspaces": [
                ("is_active", "INTEGER NOT NULL DEFAULT 1")
            ],

            "seats": [
                ("is_active", "INTEGER NOT NULL DEFAULT 1")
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
    ("checked_out_by", "TEXT")
]
        }

        for table_name, columns_to_add in migrations.items():

            existing_columns = [
                row["name"]
                for row in cursor.execute(
                    f"PRAGMA table_info({table_name})"
                ).fetchall()
            ]

            for column_name, column_definition in columns_to_add:

                if column_name not in existing_columns:

                    cursor.execute(
                        f"ALTER TABLE {table_name} "
                        f"ADD COLUMN {column_name} {column_definition}"
                    )

        # ---------------- UNIQUE WORKSPACE SEAT ----------------

        cursor.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS unique_workspace_seat
            ON seats(workspace_id, seat_number)
        """)

        # ---------------- BOOKING INDEXES ----------------

        # Remove old unique indexes that prevent
        # booking the same seat in different time slots.

        cursor.execute("""
            DROP INDEX IF EXISTS one_active_booking_per_seat
        """)

        cursor.execute("""
            DROP INDEX IF EXISTS unique_active_seat_booking
        """)

        cursor.execute("""
            DROP INDEX IF EXISTS idx_one_active_booking
        """)

        # Allow one active booking per seat, date and time slot.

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

        # ---------------- SAMPLE SEATS ----------------

        workspaces_list = cursor.execute(
            "SELECT id FROM workspaces"
        ).fetchall()

        for workspace in workspaces_list:

            for number in range(1, 6):

                cursor.execute("""
                    INSERT OR IGNORE INTO seats
                    (workspace_id, seat_number, status)
                    VALUES (?, ?, 'Available')
                """, (workspace["id"], f"A{number}"))

        # ---------------- DEBUG: BOOKINGS TABLE ----------------

        table_info = cursor.execute("""
            SELECT sql
            FROM sqlite_master
            WHERE type = 'table'
            AND name = 'bookings'
        """).fetchone()

        print("\nBOOKINGS TABLE SQL:")
        print(table_info["sql"])

        indexes = cursor.execute("""
            PRAGMA index_list(bookings)
        """).fetchall()

        print("\nBOOKINGS INDEXES:")

        for index in indexes:

            print(dict(index))

            index_info = cursor.execute(
                f"PRAGMA index_info('{index['name']}')"
            ).fetchall()

            print(
                "INDEX COLUMNS:",
                [row["name"] for row in index_info]
            )

        conn.commit()

        print("Database created successfully")

    except Exception:

        conn.rollback()
        raise

    finally:
        conn.close()


# ---------------- REGISTER ----------------

@app.route("/register", methods=["GET", "POST"])
def register():

    logging.info("Registration page accessed")

    if request.method == "POST":

        logging.info("Registration form submitted")

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip()
        password = request.form.get("password", "")

        if not name or not email or not password:
            logging.warning("Registration failed: Empty fields")
            flash("Please fill all fields.")
            return redirect(url_for("register"))

        if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
            logging.warning("Registration failed: Invalid email")
            flash("Please enter a valid email address.")
            return redirect(url_for("register"))

        if len(password) < 6:
            logging.warning("Registration failed: Password too short")
            flash("Password must contain at least 6 characters.")
            return redirect(url_for("register"))

        hashed_password = generate_password_hash(password)
        conn = connect_db()

        try:
            existing_user = conn.execute("""
                SELECT id FROM users
                WHERE LOWER(email) = LOWER(?)
            """, (email,)).fetchone()

            if existing_user:
                flash("Email already registered. Please login.")
                return redirect(url_for("login"))

            conn.execute("""
                INSERT INTO users (name, email, password, role)
                VALUES (?, ?, ?, 'user')
            """, (name, email, hashed_password))

            conn.commit()

            logging.info("User registration successful")
            flash("Registration successful. Please login.", "success")

        except sqlite3.IntegrityError:
            logging.warning("Registration failed: Duplicate email")
            flash("Email already registered.")

        finally:
            conn.close()

        return redirect(url_for("login"))

    return render_template("register.html")


# ---------------- LOGIN ----------------

@app.route("/login", methods=["GET", "POST"])
def login():

    logging.info("Login page accessed")

    if request.method == "POST":

        logging.info("Login form submitted")

        email = request.form.get("email", "").strip()
        password = request.form.get("password", "")

        # Input validation
        if not email or not password:
            logging.warning("Login failed: Empty fields")
            flash("Please enter both email and password.", "error")
            return render_template("login.html")

        conn = connect_db()

        try:
            user = conn.execute("""
                SELECT * FROM users WHERE email = ?
            """, (email,)).fetchone()

        except sqlite3.Error:
            logging.exception("Database error during login")
            flash("Something went wrong. Please try again.", "error")
            return render_template("login.html")

        finally:
            conn.close()

        # Check email and password
        if user and check_password_hash(user["password"], password):

            logging.info("User login successful")

            session.clear()
            session["user_id"] = user["id"]
            session["user_name"] = user["name"]
            session["role"] = user["role"]

            if user["role"] == "admin":
                return redirect(url_for("admin_dashboard"))

            return redirect(url_for("workspaces"))

        logging.warning("Login failed: Invalid email or password")
        flash("Invalid email or password.", "error")

    return render_template("login.html")



# ---------------- REST API REGISTER ----------------

@app.route("/api/register", methods=["POST"])
def api_register():

    data = request.get_json(silent=True) or {}

    name = data.get("name", "").strip()
    email = data.get("email", "").strip()
    password = data.get("password", "")

    if not name or not email or not password:
        return jsonify({"message": "Please fill all fields."}), 400

    if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
        return jsonify({"message": "Invalid email address."}), 400

    if len(password) < 6:
        return jsonify({
            "message": "Password must contain at least 6 characters."
        }), 400

    hashed_password = generate_password_hash(password)
    conn = connect_db()

    try:
        conn.execute("""
            INSERT INTO users (name, email, password, role)
            VALUES (?, ?, ?, 'user')
        """, (name, email, hashed_password))

        conn.commit()

        return jsonify({
            "message": "Registration successful."
        }), 201

    except sqlite3.IntegrityError:
        return jsonify({
            "message": "Email already registered."
        }), 409

    finally:
        conn.close()


# ---------------- REST API LOGIN ----------------

@app.route("/api/login", methods=["POST"])
def api_login():

    data = request.get_json(silent=True) or {}

    email = data.get("email", "").strip()
    password = data.get("password", "")

    if not email or not password:
        return jsonify({
            "message": "Email and password are required."
        }), 400

    conn = connect_db()

    user = conn.execute("""
        SELECT * FROM users WHERE email = ?
    """, (email,)).fetchone()

    conn.close()

    if user and check_password_hash(user["password"], password):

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

    session.clear()
    return redirect(url_for("login"))

# ---------------- USER DASHBOARD ----------------

@app.route("/dashboard")
def dashboard():

    if "user_id" not in session:
        return redirect(url_for("login"))

    if session.get("role") == "admin":
        return redirect(url_for("admin_dashboard"))

    return redirect(url_for("workspaces"))


# ==================================================
#                
# ==================================================
# USER WORKSPACES
# ==================================================

@app.route("/workspaces")
def workspaces():

    if "user_id" not in session:
        return redirect(url_for("login"))

    if session.get("role") == "admin":
        return redirect(url_for("admin_dashboard"))

    search = request.args.get("search", "").strip()
    conn = connect_db()

    try:
        workspace_list = conn.execute("""
            SELECT
                w.*,
                COUNT(s.id) AS total_seats

            FROM workspaces w

            LEFT JOIN seats s
            ON w.id = s.workspace_id
            AND s.is_active = 1

            WHERE w.is_active = 1
            AND (
                w.workspace_name LIKE ?
                OR w.location LIKE ?
            )

            GROUP BY w.id
            ORDER BY w.id

        """, (f"%{search}%", f"%{search}%")).fetchall()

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

@app.route("/workspace/<int:workspace_id>")
def workspace_details(workspace_id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    conn = connect_db()

    workspace = conn.execute("""
        SELECT * FROM workspaces
        WHERE id = ? AND is_active = 1
    """, (workspace_id,)).fetchone()

    conn.close()

    if workspace is None:
        flash("Workspace not found or inactive.")
        return redirect(url_for("workspaces"))

    return render_template(
        "workspace_details.html",
        workspace=workspace
    )


# ---------------- DISPLAY SEATS ----------------

@app.route("/workspace/<int:workspace_id>/seats")
def display_seats(workspace_id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    conn = connect_db()

    try:
        workspace = conn.execute("""
            SELECT * FROM workspaces
            WHERE id = ? AND is_active = 1
        """, (workspace_id,)).fetchone()

        if workspace is None:
            flash("Workspace not found or inactive.")
            return redirect(url_for("workspaces"))

        now = datetime.now()
        today = now.date()
        

        # Get selected reservation date
        print("DEBUG - URL parameters:", request.args)
        reservation_date = request.args.get(
            "reservation_date",
            today.strftime("%Y-%m-%d")
        )

        try:
            selected_date = datetime.strptime(
                reservation_date, "%Y-%m-%d"
            ).date()

            if selected_date < today:
                raise ValueError

        except ValueError:
            reservation_date = today.strftime("%Y-%m-%d")
            selected_date = today
            flash("Please select a valid date.")

        # Get selected time slot
        slot_number = request.args.get("slot_number", "")

        if slot_number not in ("1", "2", "3"):
            slot_number = ""

        slot_starts = {
            "1": "09:00",
            "2": "12:00",
            "3": "15:00"
        }

        slot_labels = {
            "1": "9:00 AM - 12:00 PM",
            "2": "12:00 PM - 3:00 PM",
            "3": "3:00 PM - 6:00 PM"
        }

        # Reject slots that have already started
        if slot_number:
            slot_start = datetime.strptime(
                slot_starts[slot_number], "%H:%M"
            ).time()

            if selected_date == today and now.time() >= slot_start:
                flash("This time slot has already started.")
                slot_number = ""
        print("DEBUG - Server date and time:", now)
        print("DEBUG - Today's date:", today)
        print("DEBUG - Selected date:", selected_date)
        print("DEBUG - Is future date:", selected_date > today)

        # Prepare time-slot options
        slot_options = []

        for number, label in slot_labels.items():

            start_time = datetime.strptime(
                slot_starts[number], "%H:%M"
            ).time()

            enabled = (
                selected_date > today
                or now.time() < start_time
            )

            slot_options.append({
                "number": number,
                "label": label,
                "enabled": enabled
            })

        # Get seats and availability for selected date and slot
        seats = conn.execute("""
            SELECT
                s.id,
                s.workspace_id,
                s.seat_number,
                s.status,
                CASE
                    WHEN ? != ''
                    AND EXISTS (
                        SELECT 1
                        FROM bookings b
                        WHERE b.seat_id = s.id
                        AND b.reservation_date = ?
                        AND b.slot_number = ?
                        AND b.status = 'Booked'
                    )
                    THEN 'Booked'
                    ELSE 'Available'
                END AS slot_status

            FROM seats s

            WHERE s.workspace_id = ?
            AND s.is_active = 1

            ORDER BY s.seat_number

        """, (
            slot_number,
            reservation_date,
            slot_number,
            workspace_id
        )).fetchall()

        total_seats = len(seats)

        if slot_number:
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
    seats=seats,
    total_seats=total_seats, 
    available_seats=available_seats,
    booked_seats=booked_seats,
    reservation_date=reservation_date,
    slot_number=slot_number,
    slot_options=slot_options,
    today_date=today.strftime("%Y-%m-%d")
)

    finally:
     conn.close()




# ---------------- BOOK MULTIPLE SEATS ----------------

@app.route("/book-seats", methods=["POST"])
def book_seats():
    print("DEBUG - book_seats route called!")
    print("DEBUG - Request method:", request.method)
    print("DEBUG - Form data:", request.form)

    if "user_id" not in session:
        return redirect(url_for("login"))

    if session.get("role") == "admin":
        return redirect(url_for("admin_dashboard"))

    # Get user details
    full_name = request.form.get("full_name", "").strip()
    phone = request.form.get("phone", "").strip()
    email = request.form.get("email", "").strip()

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

    # Get selected seats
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
    reservation_date = ""
    slot_number = ""

    try:
        conn.execute("BEGIN IMMEDIATE")

        # Get selected seats
        placeholders = ",".join("?" for _ in seat_ids)

        seats = conn.execute(f"""
            SELECT
                s.id,
                s.workspace_id,
                s.seat_number,
                s.status
            FROM seats s
            JOIN workspaces w ON s.workspace_id = w.id
            WHERE s.id IN ({placeholders})
            AND s.is_active = 1
            AND w.is_active = 1
        """, seat_ids).fetchall()

        if len(seats) != len(seat_ids):
            conn.rollback()
            flash("One or more selected seats are unavailable.")
            return redirect(url_for("workspaces"))

        # Check all seats belong to the same workspace
        workspace_ids = {
            seat["workspace_id"] for seat in seats
        }

        if len(workspace_ids) != 1:
            conn.rollback()
            flash("Please select seats from the same workspace.")
            return redirect(url_for("workspaces"))

        workspace_id = seats[0]["workspace_id"]

        # Get selected reservation date and time slot
        reservation_date = request.form.get(
            "reservation_date", ""
        ).strip()

        slot_number = request.form.get(
            "slot_number", ""
        ).strip()
        print("DEBUG - Booking date:", reservation_date)
        print("DEBUG - Booking slot:", slot_number)

        # Validate reservation date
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
                workspace_id=workspace_id
            ))

        # Validate time slot
        if slot_number not in ("1", "2", "3"):
            conn.rollback()
            flash("Please select a valid time slot.")

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                reservation_date=reservation_date
            ))

        slot_number = int(slot_number)

        # Slot starting times
        slot_starts = {
            1: "09:00",
            2: "12:00",
            3: "15:00"
        }

        now = datetime.now()

        slot_start = datetime.strptime(
            slot_starts[slot_number], "%H:%M"
        ).time()

        # Prevent booking a slot that has already started
        if selected_date == today and now.time() >= slot_start:
            conn.rollback()
            flash(
                "This time slot has already started. "
                "Please choose another slot."
            )

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                reservation_date=reservation_date
            ))

        # Check whether selected seats are already booked
        # for this date and time slot
        placeholders = ",".join("?" for _ in seat_ids)

        unavailable_seats = conn.execute(f"""
            SELECT DISTINCT s.seat_number
            FROM seats s
            JOIN bookings b ON b.seat_id = s.id
            WHERE s.id IN ({placeholders})
            AND b.reservation_date = ?
            AND b.slot_number = ?
            AND b.status = 'Booked'
        """, (
            *seat_ids,
            reservation_date,
            slot_number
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
                reservation_date=reservation_date,
                slot_number=slot_number
            ))

        # Booking creation date and time
        booking_date = datetime.now().strftime(
            "%Y-%m-%d %H:%M:%S"
        )

        # Generate booking reference
        booking_reference = (
            "WSP-"
            + datetime.now().strftime("%Y%m%d")
            + "-"
            + uuid.uuid4().hex[:6].upper()
        )

        booking_ids = []

        # Insert bookings for selected seats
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
                    slot_number
                )
                VALUES (?, ?, ?, 'Booked', ?, ?, ?, ?, ?, ?)
            """, (
                session["user_id"],
                seat["id"],
                booking_date,
                booking_reference,
                full_name,
                phone,
                email,
                reservation_date,
                slot_number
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

        if workspace_id is not None:
            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                reservation_date=reservation_date,
                slot_number=slot_number
            ))

        return redirect(url_for("workspaces"))

    except Exception:

        conn.rollback()
        logging.exception("Unexpected error during booking")

        flash("An error occurred while booking seats.")

        if workspace_id is not None:
            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                reservation_date=reservation_date,
                slot_number=slot_number
            ))

        return redirect(url_for("workspaces"))

    finally:
        conn.close()


# ---------------- BOOKING SUCCESS ----------------

@app.route("/booking-success")
def booking_success():

    if "user_id" not in session:
        return redirect(url_for("login"))

    if session.get("role") == "admin":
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
                b.slot_number,
                b.status AS booking_status,
                s.seat_number,
                s.workspace_id,
                w.workspace_name,
                w.location
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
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

    # Remove saved IDs after displaying the booking
    session.pop("last_booking_ids", None)
        # Remove saved IDs after displaying the booking
    session.pop("last_booking_ids", None)

       # Remove saved IDs after displaying the booking
    session.pop("last_booking_ids", None)

        # Generate QR code for booking verification
    booking_reference = bookings[0]["booking_reference"]

    verification_url = (
    f"http://10.127.120.139:5000/verify-booking/{booking_reference}"
)

    qr = qrcode.make(verification_url)

    # Create a unique QR code filename
    qr_filename = f"booking_qr_{booking_reference}.png"

    # Save QR code inside static folder
    qr_path = os.path.join(
        app.root_path,
        "static",
        qr_filename
    )

    qr.save(qr_path)

    # Create a unique QR code filename
    qr_filename = f"booking_qr_{booking_reference}.png"

    # Save QR code inside static folder
    qr_path = os.path.join(
        app.root_path,
        "static",
        qr_filename
    )

    qr.save(qr_path)

    # Available time slots
    slot_options = [
        {"number": 1, "label": "9 AM - 12 PM"},
        {"number": 2, "label": "12 PM - 3 PM"},
        {"number": 3, "label": "3 PM - 6 PM"}
    ]

    # Available time slots
    slot_options = [
        {"number": 1, "label": "9 AM - 12 PM"},
        {"number": 2, "label": "12 PM - 3 PM"},
        {"number": 3, "label": "3 PM - 6 PM"}
    ]

    return render_template(
    "booking_success.html",
    bookings=bookings,
    booking=bookings[0],
    slot_options=slot_options,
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
                b.slot_number,
                b.status,
                b.check_in_time,
                b.check_out_time,
                s.seat_number,
                w.workspace_name,
                w.location
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            WHERE b.booking_reference = ?
        """, (booking_reference,)).fetchall()

    finally:
        conn.close()

    if not bookings:
        return render_template("verify_booking.html", bookings=[])

    slot_options = {
        1: "9 AM - 12 PM",
        2: "12 PM - 3 PM",
        3: "3 PM - 6 PM"
    }

    return render_template(
        "verify_booking.html",
        bookings=bookings,
        slot_options=slot_options
    )

# ---------------- ADMIN QR CHECK IN ----------------

@app.route("/admin/qr-check-in/<booking_reference>", methods=["POST"])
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
            flash("Invalid or cancelled booking.")
            return redirect(url_for(
                "verify_booking",
                booking_reference=booking_reference
            ))

        for booking in bookings:

            if booking["reservation_date"] != today:
                flash("Check-in is allowed only on the reservation date.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            if booking["check_in_time"]:
                flash("Customer has already checked in.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            if booking["check_out_time"]:
                flash("Customer has already checked out.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            slot_starts = {
                1: "09:00",
                2: "12:00",
                3: "15:00"
            }

            slot_ends = {
                1: "12:00",
                2: "15:00",
                3: "18:00"
            }

            slot = booking["slot_number"]

            if slot not in slot_starts:
                flash("Invalid booking time slot.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            start_time = datetime.strptime(
                slot_starts[slot], "%H:%M"
            ).time()

            end_time = datetime.strptime(
                slot_ends[slot], "%H:%M"
            ).time()

            if now.time() < start_time or now.time() >= end_time:
                flash("Check-in is allowed only during the booked time slot.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

        check_in_time = now.strftime("%Y-%m-%d %H:%M:%S")

        conn.execute("""
    UPDATE bookings
    SET check_in_time = ?,
        checked_in_by = 'Admin'
    WHERE booking_reference = ?
    AND status = 'Booked'
    AND check_in_time IS NULL
""", (check_in_time, booking_reference))

        conn.commit()
        flash("Customer checked in successfully!")

    except sqlite3.Error:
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

@app.route("/admin/qr-check-out/<booking_reference>", methods=["POST"])
@admin_required
def admin_qr_check_out(booking_reference):

    conn = connect_db()

    try:
        conn.execute("BEGIN IMMEDIATE")

        bookings = conn.execute("""
            SELECT *
            FROM bookings
            WHERE booking_reference = ?
            AND status = 'Booked'
        """, (booking_reference,)).fetchall()

        if not bookings:
            flash("Invalid or cancelled booking.")
            return redirect(url_for(
                "verify_booking",
                booking_reference=booking_reference
            ))

        now = datetime.now()

        for booking in bookings:

            if not booking["check_in_time"]:
                flash("User must check in before checking out.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            if booking["check_out_time"]:
                flash("User has already checked out.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

            check_in_datetime = datetime.strptime(
                booking["check_in_time"],
                "%Y-%m-%d %H:%M:%S"
            )

            if now <= check_in_datetime:
                flash("Check-out must be after check-in.")
                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

        check_out_time = now.strftime("%Y-%m-%d %H:%M:%S")

        conn.execute("""
            UPDATE bookings
            SET check_out_time = ?,
                checked_out_by = 'Admin'
            WHERE booking_reference = ?
            AND status = 'Booked'
            AND check_in_time IS NOT NULL
            AND check_out_time IS NULL
        """, (check_out_time, booking_reference))

        conn.commit()
        flash("User checked out successfully!")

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
# ---------------- ADMIN CHECK-IN HISTORY ----------------

@app.route("/admin/check-in-history")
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
            JOIN users u ON b.user_id = u.id
            WHERE b.check_in_time IS NOT NULL
            ORDER BY b.check_in_time DESC
        """).fetchall()

    finally:
        conn.close()

    return render_template(
        "admin_check_in_history.html",
        check_in_history=check_in_history
    )

# ---------------- MY BOOKINGS ----------------

@app.route("/my-bookings")
def my_bookings():

    if "user_id" not in session:
        return redirect(url_for("login"))

    conn = connect_db()

    try:
        bookings = conn.execute("""
            SELECT
                b.id AS booking_id,
                b.booking_reference,
                b.reservation_date,
b.slot_number,
b.status,
b.check_in_time,
b.check_out_time,
s.seat_number,
                w.workspace_name,
                w.location
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            WHERE b.user_id = ?
            ORDER BY b.id DESC
        """, (session["user_id"],)).fetchall()
        print(
    "MY BOOKINGS CHECK-IN STATUS:",
    [
        (
            row["booking_reference"],
            row["check_in_time"],
            row["check_out_time"]
        )
        for row in bookings
    ]
)

    finally:
        conn.close()

    slot_options = [
        {"number": 1, "label": "9 AM - 12 PM"},
        {"number": 2, "label": "12 PM - 3 PM"},
        {"number": 3, "label": "3 PM - 6 PM"}
    ]

    return render_template(
        "my_bookings.html",
        bookings=bookings,
        slot_options=slot_options
    )

# ---------------- CHECK IN ----------------

@app.route("/check-in/<int:booking_id>", methods=["POST"])
def check_in(booking_id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    conn = connect_db()

    try:
        booking = conn.execute("""
            SELECT *
            FROM bookings
            WHERE id = ?
            AND user_id = ?
            AND status = 'Booked'
        """, (booking_id, session["user_id"])).fetchone()

        if booking is None:
            flash("Booking not found or cancelled.")
            return redirect(url_for("my_bookings"))

        # Check reservation date
        now = datetime.now()
        today = now.strftime("%Y-%m-%d")

        if booking["reservation_date"] != today:
            flash("Check-in is allowed only on the reservation date.")
            return redirect(url_for("my_bookings"))

        # Prevent duplicate check-in
        if booking["check_in_time"]:
            flash("You have already checked in.")
            return redirect(url_for("my_bookings"))

        if booking["check_out_time"]:
            flash("You have already checked out.")
            return redirect(url_for("my_bookings"))

        # Check booked time slot
        slot_starts = {
            1: "09:00",
            2: "12:00",
            3: "15:00"
        }

        slot_ends = {
            1: "12:00",
            2: "15:00",
            3: "18:00"
        }

        slot_number = booking["slot_number"]

        if slot_number not in slot_starts:
            flash("Invalid booking time slot.")
            return redirect(url_for("my_bookings"))

        start_time = datetime.strptime(
            slot_starts[slot_number], "%H:%M"
        ).time()

        end_time = datetime.strptime(
            slot_ends[slot_number], "%H:%M"
        ).time()

        if now.time() < start_time or now.time() >= end_time:
            flash("Check-in is allowed only during your booked time slot.")
            return redirect(url_for("my_bookings"))

        # Save check-in time
        check_in_time = now.strftime("%Y-%m-%d %H:%M:%S")

        conn.execute("""
    UPDATE bookings
    SET check_in_time = ?,
        checked_in_by = 'User'
    WHERE id = ?
    AND user_id = ?
""", (check_in_time, booking_id, session["user_id"]))

        conn.commit()
        flash("Check-in successful!")

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Check-in error for booking %s", booking_id)
        flash("Unable to check in.")

    finally:
        conn.close()

    return redirect(url_for("my_bookings"))


# ---------------- CHECK OUT ----------------

@app.route("/check-out/<int:booking_id>", methods=["POST"])
def check_out(booking_id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    conn = connect_db()

    try:
        booking = conn.execute("""
            SELECT *
            FROM bookings
            WHERE id = ?
            AND user_id = ?
            AND status = 'Booked'
        """, (booking_id, session["user_id"])).fetchone()

        if booking is None:
            flash("Booking not found or cancelled.")
            return redirect(url_for("my_bookings"))

        if not booking["check_in_time"]:
            flash("Please check in before checking out.")
            return redirect(url_for("my_bookings"))

        if booking["check_out_time"]:
            flash("You have already checked out.")
            return redirect(url_for("my_bookings"))

        # Get current date and time
        now = datetime.now()

        # Convert saved check-in time into datetime
        check_in_datetime = datetime.strptime(
            booking["check_in_time"],
            "%Y-%m-%d %H:%M:%S"
        )

        # Ensure check-out is after check-in
        if now <= check_in_datetime:
            flash("Check-out time must be later than check-in time.")
            return redirect(url_for("my_bookings"))

        # Save check-out time
        check_out_time = now.strftime("%Y-%m-%d %H:%M:%S")

        conn.execute("""
    UPDATE bookings
    SET check_out_time = ?,
        checked_out_by = 'User'
    WHERE id = ?
    AND user_id = ?
    AND check_in_time IS NOT NULL
    AND check_out_time IS NULL
""", (check_out_time, booking_id, session["user_id"]))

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
        return redirect(url_for("login"))

    conn = connect_db()

    try:
        booking = conn.execute("""
            SELECT
                b.id,
                b.booking_reference,
                b.booking_date,
                b.reservation_date,
                b.slot_number,
                b.status,
                b.contact_name,
                b.contact_phone,
                b.contact_email,
                s.seat_number,
                w.workspace_name,
                w.location
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            WHERE b.id = ?
            AND b.user_id = ?
        """, (booking_id, session["user_id"])).fetchone()

        if booking is None:
            flash("Booking not found.")
            return redirect(url_for("my_bookings"))

        # Get all seats belonging to this booking reference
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

        slot_labels = {
            1: "9 AM - 12 PM",
            2: "12 PM - 3 PM",
            3: "3 PM - 6 PM"
        }

        buffer = BytesIO()

        pdf = SimpleDocTemplate(
            buffer,
            pagesize=A4
        )

        styles = getSampleStyleSheet()
        elements = []

        elements.append(Paragraph("BOOK MY SEAT", styles["Title"]))
        elements.append(Spacer(1, 20))

        reference = booking["booking_reference"] or str(booking["id"])

        details = [
            ["Booking Reference", reference],
            ["Workspace", booking["workspace_name"]],
            ["Location", booking["location"]],
            ["Reservation Date", booking["reservation_date"] or "N/A"],
            ["Time Slot", slot_labels.get(booking["slot_number"], "N/A")],
            ["Status", booking["status"]],
            ["Contact Name", booking["contact_name"] or "N/A"],
            ["Contact Phone", booking["contact_phone"] or "N/A"],
            ["Contact Email", booking["contact_email"] or "N/A"]
        ]

        details_table = Table(details, colWidths=[150, 300])

        details_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (0, -1), colors.lightgrey),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("PADDING", (0, 0), (-1, -1), 8),
        ]))

        elements.append(Paragraph("Booking Details", styles["Heading2"]))
        elements.append(details_table)
        elements.append(Spacer(1, 20))

        elements.append(Paragraph("Selected Seats", styles["Heading2"]))

        seat_data = [["Seat Number"]]
        for seat in seats:
            seat_data.append([seat["seat_number"]])

        seat_table = Table(seat_data, colWidths=[450])
        seat_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("PADDING", (0, 0), (-1, -1), 8),
        ]))

        elements.append(seat_table)

        pdf.build(elements)

        buffer.seek(0)

        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"Booking_{reference}.pdf",
            mimetype="application/pdf"
        )

    finally:
        conn.close()
       

# ---------------- CANCEL BOOKING ----------------

@app.route("/cancel-booking/<int:booking_id>", methods=["POST"])
def cancel_booking(booking_id):

    if "user_id" not in session:
        return redirect(url_for("login"))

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

        # Cancel the selected booking
        conn.execute("""
            UPDATE bookings
            SET status = 'Cancelled'
            WHERE id = ?
        """, (booking_id,))

        # Check whether this seat has any other active bookings
        remaining_bookings = conn.execute("""
            SELECT COUNT(*)
            FROM bookings
            WHERE seat_id = ?
            AND status = 'Booked'
        """, (booking["seat_id"],)).fetchone()[0]

        # Update the overall seat status
        if remaining_bookings > 0:
            new_status = "Booked"
        else:
            new_status = "Available"

        conn.execute("""
            UPDATE seats
            SET status = ?
            WHERE id = ?
        """, (new_status, booking["seat_id"]))

        conn.commit()
        flash("Booking cancelled successfully.")

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Error while cancelling booking %s", booking_id)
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

    try:

        # Dashboard statistics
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

        total_seats = conn.execute("""
            SELECT COUNT(*)
            FROM seats
            WHERE is_active = 1
        """).fetchone()[0]

        available_seats = conn.execute("""
            SELECT COUNT(*)
            FROM seats
            WHERE status = 'Available'
            AND is_active = 1
        """).fetchone()[0]

        booked_seats = conn.execute("""
            SELECT COUNT(*)
            FROM seats
            WHERE status = 'Booked'
            AND is_active = 1
        """).fetchone()[0]

        total_bookings = conn.execute("""
            SELECT COUNT(*)
            FROM bookings
        """).fetchone()[0]

        cancelled_bookings = conn.execute("""
            SELECT COUNT(*)
            FROM bookings
            WHERE status = 'Cancelled'
        """).fetchone()[0]

    finally:
        conn.close()
        print("ACTUAL TEMPLATE FILE:", app.jinja_env.get_template("my_bookings.html").filename)

    return render_template(
        "admin_dashboard.html",
        total_users=total_users,
        total_workspaces=total_workspaces,
        total_seats=total_seats,
        available_seats=available_seats,
        booked_seats=booked_seats,
        total_bookings=total_bookings,
        cancelled_bookings=cancelled_bookings
    )



# ---------------- ADMIN BOOKING REPORTS ----------------

@app.route("/admin/booking-reports")
@admin_required
def admin_booking_reports():

    selected_date = request.args.get("date", "").strip()
    selected_workspace = request.args.get("workspace", "").strip()
    selected_slot = request.args.get("slot", "").strip()
    selected_status = request.args.get("status", "").strip()

    # Pagination
    page = request.args.get("page", 1, type=int)
    page = max(page, 1)

    per_page = 20
    offset = (page - 1) * per_page

    conn = connect_db()

    try:
        query = """
            SELECT
                b.id AS booking_id,
                b.booking_reference,
                b.reservation_date,
                b.slot_number,
                b.status,
                b.check_in_time,
                b.check_out_time,
                s.seat_number,
                w.workspace_name,
                w.location,
                u.name AS user_name,
                u.email AS user_email
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            JOIN users u ON b.user_id = u.id
            WHERE 1 = 1
        """

        params = []

        if selected_date:
            query += " AND b.reservation_date = ?"
            params.append(selected_date)

        if selected_workspace:
            query += " AND w.id = ?"
            params.append(selected_workspace)

        if selected_slot in ["1", "2", "3"]:
            query += " AND b.slot_number = ?"
            params.append(int(selected_slot))

        if selected_status in ["Booked", "Cancelled"]:
            query += " AND b.status = ?"
            params.append(selected_status)

        # Count all matching records
        count_query = """
            SELECT COUNT(*)
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            JOIN users u ON b.user_id = u.id
            WHERE 1 = 1
        """

        total_records = conn.execute(
            count_query + query.split("WHERE 1 = 1", 1)[1].split("ORDER BY", 1)[0]
            if "ORDER BY" in query
            else count_query + query.split("WHERE 1 = 1", 1)[1],
            params
        ).fetchone()[0]

        total_pages = max(1, (total_records + per_page - 1) // per_page)

        if page > total_pages:
            page = total_pages
            offset = (page - 1) * per_page

        query += " ORDER BY b.id DESC LIMIT ? OFFSET ?"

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

    finally:
        conn.close()

    slot_options = {
        1: "9 AM - 12 PM",
        2: "12 PM - 3 PM",
        3: "3 PM - 6 PM"
    }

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
        query = """
            SELECT
                b.booking_reference,
                u.name AS user_name,
                u.email AS user_email,
                w.workspace_name,
                w.location,
                s.seat_number,
                b.reservation_date,
                b.slot_number,
                b.status
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            JOIN users u ON b.user_id = u.id
            WHERE 1 = 1
        """

        params = []

        if selected_date:
            query += " AND b.reservation_date = ?"
            params.append(selected_date)

        if selected_workspace:
            query += " AND w.id = ?"
            params.append(selected_workspace)

        if selected_slot in ["1", "2", "3"]:
            query += " AND b.slot_number = ?"
            params.append(int(selected_slot))

        if selected_status in ["Booked", "Cancelled"]:
            query += " AND b.status = ?"
            params.append(selected_status)

        query += " ORDER BY b.id DESC"

        bookings = conn.execute(query, params).fetchall()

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

    slot_options = {
        1: "9 AM - 12 PM",
        2: "12 PM - 3 PM",
        3: "3 PM - 6 PM"
    }

    for booking in bookings:
        writer.writerow([
            booking["booking_reference"] or "N/A",
            booking["user_name"],
            booking["user_email"],
            booking["workspace_name"],
            booking["location"],
            booking["seat_number"],
            booking["reservation_date"] or "N/A",
            slot_options.get(booking["slot_number"], "N/A"),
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
        query = """
            SELECT
                b.booking_reference,
                u.name AS user_name,
                u.email AS user_email,
                w.workspace_name,
                w.location,
                s.seat_number,
                b.reservation_date,
                b.slot_number,
                b.status
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            JOIN users u ON b.user_id = u.id
            WHERE 1 = 1
        """

        params = []

        if selected_date:
            query += " AND b.reservation_date = ?"
            params.append(selected_date)

        if selected_workspace:
            query += " AND w.id = ?"
            params.append(selected_workspace)

        if selected_slot in ["1", "2", "3"]:
            query += " AND b.slot_number = ?"
            params.append(int(selected_slot))

        if selected_status in ["Booked", "Cancelled"]:
            query += " AND b.status = ?"
            params.append(selected_status)

        query += " ORDER BY b.id DESC"

        bookings = conn.execute(query, params).fetchall()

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

    # Format header row
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="142D4E",
            end_color="142D4E",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    slot_options = {
        1: "9 AM - 12 PM",
        2: "12 PM - 3 PM",
        3: "3 PM - 6 PM"
    }

    for booking in bookings:
        sheet.append([
            booking["booking_reference"] or "N/A",
            booking["user_name"],
            booking["user_email"],
            booking["workspace_name"],
            booking["location"],
            booking["seat_number"],
            booking["reservation_date"] or "N/A",
            slot_options.get(booking["slot_number"], "N/A"),
            booking["status"]
        ])

    # Adjust column widths
    column_widths = [25, 20, 30, 25, 20, 12, 20, 20, 15]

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
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="Booking_Reports.xlsx"
    )
# ---------------- ADMIN QR VERIFICATION PAGE ----------------

@app.route("/admin/qr-verification", methods=["GET", "POST"])
@admin_required
def admin_qr_verification():

    if request.method == "POST":

        booking_reference = request.form.get(
            "booking_reference", ""
        ).strip()

        if not booking_reference:
            flash("Please enter a booking reference.")
            return redirect(url_for("admin_qr_verification"))

        return redirect(url_for(
            "verify_booking",
            booking_reference=booking_reference
        ))

    return render_template("admin_qr_verification.html")



# ---------------- ADMIN MANAGE USERS ----------------

# 1. VIEW ALL USERS AND SEARCH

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


# 2. VIEW USER DETAILS

@app.route("/admin/users/<int:user_id>")
@admin_required
def view_user(user_id):

    conn = connect_db()

    try:
        user = conn.execute("""
            SELECT id, name, email, is_active
            FROM users
            WHERE id = ? AND role = 'user'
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


# 3. EDIT USER DETAILS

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
            WHERE id = ? AND role = 'user'
        """, (user_id,)).fetchone()

        if not user:
            flash("User not found.")
            return redirect(url_for("admin_users"))

        if request.method == "POST":

            name = request.form.get("name", "").strip()
            email = request.form.get("email", "").strip()

            if not name or not email:
                flash("Please enter both name and email.")
                return render_template(
                    "edit_user.html",
                    user=user
                )

            if not re.match(
                r"^[^@\s]+@[^@\s]+\.[^@\s]+$",
                email
            ):
                flash("Please enter a valid email address.")
                return render_template(
                    "edit_user.html",
                    user=user
                )

            try:
                conn.execute("""
                    UPDATE users
                    SET name = ?, email = ?
                    WHERE id = ? AND role = 'user'
                """, (name, email, user_id))

                conn.commit()

                flash("User details updated successfully.")

                return redirect(
                    url_for("view_user", user_id=user_id)
                )

            except sqlite3.IntegrityError:
                flash("This email address is already registered.")
                return render_template(
                    "edit_user.html",
                    user=user
                )

    finally:
        conn.close()

    return render_template(
        "edit_user.html",
        user=user
    )


# 4. DEACTIVATE / REACTIVATE USER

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
            WHERE id = ? AND role = 'user'
        """, (user_id,)).fetchone()

        if not user:
            flash("User not found.")
            return redirect(url_for("admin_users"))

        new_status = 0 if user["is_active"] == 1 else 1

        conn.execute("""
            UPDATE users
            SET is_active = ?
            WHERE id = ? AND role = 'user'
        """, (new_status, user_id))

        conn.commit()

        if new_status == 1:
            flash("User account activated successfully.")
        else:
            flash("User account deactivated successfully.")

    finally:
        conn.close()

    return redirect(
        url_for("view_user", user_id=user_id)
    )


# ---------------- ADMIN WORKSPACE LIST / CREATE ----------------


@app.route("/admin/workspaces", methods=["GET", "POST"])
@admin_required
def admin_workspaces():

    conn = connect_db()

    if request.method == "POST":

        workspace_name = request.form.get(
            "workspace_name", ""
        ).strip()

        location = request.form.get(
            "location", ""
        ).strip()

        if not workspace_name or not location:

            conn.close()
            flash("Please enter workspace name and location.")
            return redirect(url_for("admin_workspaces"))

        # Check for duplicate workspace name and location
        existing_workspace = conn.execute("""
            SELECT id FROM workspaces
            WHERE LOWER(TRIM(workspace_name)) = LOWER(?)
            AND LOWER(TRIM(location)) = LOWER(?)
            AND is_active = 1
        """, (workspace_name, location)).fetchone()

        if existing_workspace:

            conn.close()
            flash("This workspace already exists. Duplicate workspaces are not allowed.")
            return redirect(url_for("admin_workspaces"))

        # Insert new workspace
        conn.execute("""
            INSERT INTO workspaces (workspace_name, location)
            VALUES (?, ?)
        """, (workspace_name, location))

        conn.commit()
        conn.close()

        flash("Workspace added successfully.")
        return redirect(url_for("admin_workspaces"))

    workspace_list = conn.execute("""
        SELECT * FROM workspaces
        WHERE is_active = 1
        ORDER BY id DESC
    """).fetchall()

    conn.close()

    return render_template(
        "admin_workspaces.html",
        workspaces=workspace_list
    )


#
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

    # Check whether the active workspace exists
    current_workspace = conn.execute("""
        SELECT id FROM workspaces
        WHERE id = ? AND is_active = 1
    """, (workspace_id,)).fetchone()

    if not current_workspace:

        conn.close()
        flash("Active workspace not found.")
        return redirect(url_for("admin_workspaces"))

    # Check for duplicate workspace name and location
    existing_workspace = conn.execute("""
        SELECT id FROM workspaces
        WHERE LOWER(TRIM(workspace_name)) = LOWER(?)
        AND LOWER(TRIM(location)) = LOWER(?)
        AND is_active = 1
        AND id != ?
    """, (workspace_name, location, workspace_id)).fetchone()

    if existing_workspace:

        conn.close()
        flash("Another workspace with the same name and location already exists.")
        return redirect(url_for("admin_workspaces"))

    # Update workspace
    conn.execute("""
        UPDATE workspaces
        SET workspace_name = ?, location = ?
        WHERE id = ? AND is_active = 1
    """, (workspace_name, location, workspace_id))

    conn.commit()
    conn.close()

    flash("Workspace updated successfully.")

    return redirect(url_for("admin_workspaces"))



# ---------------- ADMIN DEACTIVATE WORKSPACE ----------------

@app.route(
    "/admin/workspace/deactivate/<int:workspace_id>",
    methods=["POST"]
)
@admin_required
def admin_deactivate_workspace(workspace_id):

    conn = connect_db()

    workspace = conn.execute("""
        SELECT * FROM workspaces
        WHERE id = ? AND is_active = 1
    """, (workspace_id,)).fetchone()

    if workspace is None:

        conn.close()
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

        conn.close()
        flash("Cannot deactivate workspace. It has active bookings.")

        return redirect(url_for("admin_workspaces"))

    cursor = conn.execute("""
        UPDATE workspaces
        SET is_active = 0
        WHERE id = ? AND is_active = 1
    """, (workspace_id,))

    conn.commit()
    updated = cursor.rowcount
    conn.close()

    if updated == 0:
        flash("Workspace could not be deactivated.")
    else:
        flash("Workspace deactivated successfully.")

    return redirect(url_for("admin_workspaces"))


# ---------------- ADMIN SEAT LIST / CREATE ----------------

@app.route(
    "/admin/workspace/<int:workspace_id>/seats",
    methods=["GET", "POST"]
)
@admin_required
def admin_seats(workspace_id):

    conn = connect_db()

    workspace = conn.execute("""
        SELECT * FROM workspaces
        WHERE id = ?
    """, (workspace_id,)).fetchone()

    if workspace is None:

        conn.close()
        flash("Workspace not found.")
        return redirect(url_for("admin_workspaces"))

    if request.method == "POST":

        if workspace["is_active"] != 1:

            conn.close()
            flash("Cannot add seats to an inactive workspace.")

            return redirect(url_for("admin_workspaces"))

        seat_number = request.form.get(
            "seat_number", ""
        ).strip().upper()

        if not seat_number:

            conn.close()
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

            flash("This seat number already exists in this workspace.")

        finally:
            conn.close()

        return redirect(url_for(
            "admin_seats",
            workspace_id=workspace_id
        ))

    seats = conn.execute("""
        SELECT * FROM seats
        WHERE workspace_id = ?
        AND is_active = 1
        ORDER BY seat_number
    """, (workspace_id,)).fetchall()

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

    seat = conn.execute("""
        SELECT * FROM seats WHERE id = ?
    """, (seat_id,)).fetchone()

    if seat is None:

        conn.close()
        flash("Seat not found.")
        return redirect(url_for("admin_workspaces"))

    if seat["is_active"] != 1:

        conn.close()
        flash("Cannot update an inactive seat.")

        return redirect(url_for(
            "admin_seats",
            workspace_id=seat["workspace_id"]
        ))

    if seat["status"] == "Booked":

        conn.close()
        flash("Cannot update a booked seat.")

        return redirect(url_for(
            "admin_seats",
            workspace_id=seat["workspace_id"]
        ))

    seat_number = request.form.get(
        "seat_number", ""
    ).strip().upper()

    if not seat_number:

        conn.close()
        flash("Please enter a seat number.")

        return redirect(url_for(
            "admin_seats",
            workspace_id=seat["workspace_id"]
        ))

    try:

        cursor = conn.execute("""
            UPDATE seats
            SET seat_number = ?
            WHERE id = ?
            AND is_active = 1
            AND status = 'Available'
        """, (seat_number, seat_id))

        conn.commit()

        if cursor.rowcount == 0:
            flash("Seat could not be updated.")
        else:
            flash("Seat updated successfully.")

    except sqlite3.IntegrityError:

        flash("This seat number already exists in the workspace.")

    finally:
        conn.close()

    return redirect(url_for(
        "admin_seats",
        workspace_id=seat["workspace_id"]
    ))


# ---------------- ADMIN DEACTIVATE SEAT ----------------

@app.route(
    "/admin/seat/deactivate/<int:seat_id>",
    methods=["POST"]
)
@admin_required
def admin_deactivate_seat(seat_id):

    conn = connect_db()

    seat = conn.execute("""
        SELECT * FROM seats WHERE id = ?
    """, (seat_id,)).fetchone()

    if seat is None:

        conn.close()
        flash("Seat not found.")
        return redirect(url_for("admin_workspaces"))

    if seat["is_active"] != 1:

        conn.close()
        flash("This seat is already inactive.")

        return redirect(url_for(
            "admin_seats",
            workspace_id=seat["workspace_id"]
        ))

    if seat["status"] == "Booked":

        conn.close()
        flash("Cannot deactivate a booked seat.")

        return redirect(url_for(
            "admin_seats",
            workspace_id=seat["workspace_id"]
        ))

    conn.execute("""
        UPDATE seats
        SET is_active = 0
        WHERE id = ?
        AND is_active = 1
        AND status = 'Available'
    """, (seat_id,))

    conn.commit()
    conn.close()

    flash("Seat deactivated successfully.")

    return redirect(url_for(
        "admin_seats",
        workspace_id=seat["workspace_id"]
    ))
# ---------------- ERROR HANDLING ----------------

@app.errorhandler(404)
def page_not_found(error):
    logging.warning("404 Error: Page not found")
    return "Page not found. Please check the URL.", 404

@app.errorhandler(500)
def internal_server_error(error):
    print("500 ERROR:", repr(error))
    print("ORIGINAL ERROR:", repr(getattr(error, "original_exception", None)))

    logging.exception("500 Error: Internal server error")

    return "Something went wrong. Please try again later.", 500


# ---------------- RUN APPLICATION ----------------
print(app.url_map)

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