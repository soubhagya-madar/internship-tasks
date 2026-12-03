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
                ("is_active", "INTEGER NOT NULL DEFAULT 1"),
                ("description", "TEXT"),
                ("facilities", "TEXT"),
                ("image", "TEXT")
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

        # ---------------- UNIQUE WORKSPACE SEAT ----------------

        cursor.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS unique_workspace_seat
            ON seats(workspace_id, seat_number)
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

        # One active booking per seat, reservation date and slot.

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
            flash("Please fill all fields.")
            return redirect(url_for("register"))

        if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
            flash("Please enter a valid email address.")
            return redirect(url_for("register"))

        if len(password) < 6:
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
                INSERT INTO users (name, email, password, role, is_active)
                VALUES (?, ?, ?, 'user', 1)
            """, (name, email, hashed_password))

            conn.commit()
            flash("Registration successful. Please login.", "success")

        except sqlite3.IntegrityError:
            conn.rollback()
            flash("Email already registered.")

        finally:
            conn.close()

        return redirect(url_for("login"))

    return render_template("register.html")


# ---------------- LOGIN ----------------

@app.route("/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not email or not password:
            flash("Please enter both email and password.", "error")
            return render_template("login.html")

        conn = connect_db()

        try:
            user = conn.execute("""
                SELECT *
                FROM users
                WHERE LOWER(email) = LOWER(?)
            """, (email,)).fetchone()

        except sqlite3.Error:
            logging.exception("Database error during login")
            flash("Unable to login. Please try again.", "error")
            return render_template("login.html")

        finally:
            conn.close()

        if user is None:
            flash("Invalid email or password.", "error")
            return render_template("login.html")

        if not check_password_hash(user["password"], password):
            flash("Invalid email or password.", "error")
            return render_template("login.html")

        if "is_active" in user.keys() and user["is_active"] != 1:
            flash("Your account is inactive. Please contact the administrator.", "error")
            return render_template("login.html")

        # Start a fresh authenticated session.
        session.clear()
        session["user_id"] = user["id"]
        session["user_name"] = user["name"]
        session["role"] = user["role"]

        logging.info(
            "Login successful for user ID %s with role %s",
            user["id"],
            user["role"]
        )

        if user["role"] == "admin":
            return redirect(url_for("admin_dashboard"))

        return redirect(url_for("workspaces"))

    return render_template("login.html")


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


# ---------------- USER WORKSPACES ----------------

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

    try:
        workspace = conn.execute("""
            SELECT *
            FROM workspaces
            WHERE id = ?
            AND is_active = 1
        """, (workspace_id,)).fetchone()

    finally:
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
            SELECT *
            FROM workspaces
            WHERE id = ?
            AND is_active = 1
        """, (workspace_id,)).fetchone()

        if workspace is None:
            flash("Workspace not found or inactive.")
            return redirect(url_for("workspaces"))

        now = datetime.now()
        today = now.date()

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

        if slot_number:
            slot_start = datetime.strptime(
                slot_starts[slot_number], "%H:%M"
            ).time()

            if selected_date == today and now.time() >= slot_start:
                flash("This time slot has already started.")
                slot_number = ""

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

    if "user_id" not in session:
        return redirect(url_for("login"))

    if session.get("role") == "admin":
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
    reservation_date = ""
    slot_number = ""

    try:
        conn.execute("BEGIN IMMEDIATE")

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

        workspace_ids = {
            seat["workspace_id"] for seat in seats
        }

        if len(workspace_ids) != 1:
            conn.rollback()
            flash("Please select seats from the same workspace.")
            return redirect(url_for("workspaces"))

        workspace_id = seats[0]["workspace_id"]

        reservation_date = request.form.get(
            "reservation_date", ""
        ).strip()

        slot_number = request.form.get(
            "slot_number", ""
        ).strip()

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

        if slot_number not in ("1", "2", "3"):
            conn.rollback()
            flash("Please select a valid time slot.")

            return redirect(url_for(
                "display_seats",
                workspace_id=workspace_id,
                reservation_date=reservation_date
            ))

        slot_number = int(slot_number)

        slot_starts = {
            1: "09:00",
            2: "12:00",
            3: "15:00"
        }

        now = datetime.now()

        slot_start = datetime.strptime(
            slot_starts[slot_number], "%H:%M"
        ).time()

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
                b.checked_in_by,
                b.check_out_time,
                b.checked_out_by,
                s.seat_number,
                w.workspace_name,
                w.location
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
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

    slot_options = {
        1: "9 AM - 12 PM",
        2: "12 PM - 3 PM",
        3: "3 PM - 6 PM"
    }

    return render_template(
        "verify_booking.html",
        bookings=bookings,
        slot_options=slot_options,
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

            slot = booking["slot_number"]

            if slot not in slot_starts:
                conn.rollback()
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
                conn.rollback()
                flash("Check-in is allowed only during the booked time slot.")

                return redirect(url_for(
                    "verify_booking",
                    booking_reference=booking_reference
                ))

        check_in_time = now.strftime("%Y-%m-%d %H:%M:%S")

        conn.execute("""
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
        return redirect(url_for("login"))

    conn = connect_db()

    try:
        rows = conn.execute("""
            SELECT
                b.id AS booking_id,
                b.booking_reference,
                b.reservation_date,
                b.slot_number,
                b.status,
                b.check_in_time,
                b.checked_in_by,
                b.check_out_time,
                b.checked_out_by,
                s.seat_number,
                w.workspace_name,
                w.location
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
            WHERE b.user_id = ?
            ORDER BY b.id DESC
        """, (session["user_id"],)).fetchall()

    finally:
        conn.close()

    slot_options = [
        {"number": 1, "label": "9 AM - 12 PM"},
        {"number": 2, "label": "12 PM - 3 PM"},
        {"number": 3, "label": "3 PM - 6 PM"}
    ]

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

                slot_number = int(booking["slot_number"])

                start_time = datetime.strptime(
                    slot_starts[slot_number],
                    "%H:%M"
                ).time()

                end_time = datetime.strptime(
                    slot_ends[slot_number],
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
                # Invalid or legacy booking details.
                # Do not display actions for these records.
                pass

        bookings.append(booking)

    return render_template(
        "my_bookings.html",
        bookings=bookings,
        slot_options=slot_options
    )


# ---------------- USER CHECK IN ----------------

@app.route("/check-in/<int:booking_id>", methods=["POST"])
def check_in(booking_id):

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

        slot_number = int(booking["slot_number"])

        if slot_number not in slot_starts:
            conn.rollback()
            flash("Invalid booking time slot.")
            return redirect(url_for("my_bookings"))

        start_time = datetime.strptime(
            slot_starts[slot_number], "%H:%M"
        ).time()

        end_time = datetime.strptime(
            slot_ends[slot_number], "%H:%M"
        ).time()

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

    except sqlite3.Error:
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
                b.check_in_time,
                b.checked_in_by,
                b.check_out_time,
                b.checked_out_by,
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

        # Time slot labels.
        slot_labels = {
            1: "9 AM - 12 PM",
            2: "12 PM - 3 PM",
            3: "3 PM - 6 PM"
        }

        try:
            slot_number = int(booking["slot_number"])
        except (ValueError, TypeError):
            slot_number = None

        slot_label = slot_labels.get(slot_number, "N/A")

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
                ("Location", booking["location"] or "N/A"),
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

        # Do not allow cancellation after check-in or check-out.
        if booking["check_in_time"] or booking["check_out_time"]:
            conn.rollback()
            flash("This booking cannot be cancelled after check-in.")
            return redirect(url_for("my_bookings"))

        # Check whether the reservation time has already started.
        slot_starts = {
            1: "09:00",
            2: "12:00",
            3: "15:00"
        }

        try:
            reservation_date = datetime.strptime(
                booking["reservation_date"],
                "%Y-%m-%d"
            ).date()

            slot_number = int(booking["slot_number"])

            start_time = datetime.strptime(
                slot_starts[slot_number],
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

        if datetime.now() >= start_datetime:
            conn.rollback()
            flash("Cancellation is not allowed after the reservation time has started.")
            return redirect(url_for("my_bookings"))

        conn.execute("""
            UPDATE bookings
            SET status = 'Cancelled'
            WHERE id = ?
            AND user_id = ?
        """, (booking_id, session["user_id"]))

        # Seat status is maintained for compatibility with
        # the existing admin seat-management pages.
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

        active_bookings = conn.execute("""
            SELECT COUNT(DISTINCT booking_reference)
            FROM bookings
            WHERE status = 'Booked'
            AND booking_reference IS NOT NULL
        """).fetchone()[0]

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

        today = date.today()
        start_date = today - timedelta(days=6)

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
            today.isoformat()
        )).fetchall()

        booking_counts = {
            row["reservation_date"]: row["total"]
            for row in trend_rows
        }

        booking_trend = []

        for day_offset in range(6, -1, -1):

            current_day = today - timedelta(days=day_offset)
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
        return redirect(url_for("login"))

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
        query = """
            SELECT
                b.id AS booking_id,
                b.booking_reference,
                b.reservation_date,
                b.slot_number,
                b.status,
                b.check_in_time,
                b.checked_in_by,
                b.check_out_time,
                b.checked_out_by,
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

        filters = []
        params = []

        if selected_date:
            filters.append("b.reservation_date = ?")
            params.append(selected_date)

        if selected_workspace:
            filters.append("w.id = ?")
            params.append(selected_workspace)

        if selected_slot in ["1", "2", "3"]:
            filters.append("b.slot_number = ?")
            params.append(int(selected_slot))

        if selected_status in ["Booked", "Cancelled"]:
            filters.append("b.status = ?")
            params.append(selected_status)

        if filters:
            filter_sql = " AND " + " AND ".join(filters)
            query += filter_sql
        else:
            filter_sql = ""

        count_query = """
            SELECT COUNT(*)
            FROM bookings b
            JOIN seats s ON b.seat_id = s.id
            JOIN workspaces w ON s.workspace_id = w.id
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

    except sqlite3.Error:
        logging.exception("Admin booking reports error")
        flash("Unable to load booking reports.")
        return redirect(url_for("admin_dashboard"))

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

        filters = []
        params = []

        if selected_date:
            filters.append("b.reservation_date = ?")
            params.append(selected_date)

        if selected_workspace:
            filters.append("w.id = ?")
            params.append(selected_workspace)

        if selected_slot in ["1", "2", "3"]:
            filters.append("b.slot_number = ?")
            params.append(int(selected_slot))

        if selected_status in ["Booked", "Cancelled"]:
            filters.append("b.status = ?")
            params.append(selected_status)

        if filters:
            query += " AND " + " AND ".join(filters)

        query += " ORDER BY b.id DESC"

        bookings = conn.execute(query, params).fetchall()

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

        filters = []
        params = []

        if selected_date:
            filters.append("b.reservation_date = ?")
            params.append(selected_date)

        if selected_workspace:
            filters.append("w.id = ?")
            params.append(selected_workspace)

        if selected_slot in ["1", "2", "3"]:
            filters.append("b.slot_number = ?")
            params.append(int(selected_slot))

        if selected_status in ["Booked", "Cancelled"]:
            filters.append("b.status = ?")
            params.append(selected_status)

        if filters:
            query += " AND " + " AND ".join(filters)

        query += " ORDER BY b.id DESC"

        bookings = conn.execute(query, params).fetchall()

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

            conn.execute("""
                INSERT INTO workspaces (workspace_name, location)
                VALUES (?, ?)
            """, (workspace_name, location))

            conn.commit()
            flash("Workspace added successfully.")
            return redirect(url_for("admin_workspaces"))

        workspace_list = conn.execute("""
            SELECT *
            FROM workspaces
            WHERE is_active = 1
            ORDER BY id DESC
        """).fetchall()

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

        seats = conn.execute("""
            SELECT *
            FROM seats
            WHERE workspace_id = ?
            AND is_active = 1
            ORDER BY seat_number
        """, (workspace_id,)).fetchall()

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

    try:
        seat = conn.execute("""
            SELECT *
            FROM seats
            WHERE id = ?
        """, (seat_id,)).fetchone()

        if seat is None:
            flash("Seat not found.")
            return redirect(url_for("admin_workspaces"))

        if seat["is_active"] != 1:
            flash("Cannot update an inactive seat.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=seat["workspace_id"]
            ))

        if seat["status"] == "Booked":
            flash("Cannot update a booked seat.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=seat["workspace_id"]
            ))

        seat_number = request.form.get(
            "seat_number", ""
        ).strip().upper()

        if not seat_number:
            flash("Please enter a seat number.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=seat["workspace_id"]
            ))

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
        conn.rollback()
        flash("This seat number already exists in the workspace.")

    except sqlite3.Error:
        conn.rollback()
        logging.exception("Seat update error")
        flash("Unable to update seat.")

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

    try:
        seat = conn.execute("""
            SELECT *
            FROM seats
            WHERE id = ?
        """, (seat_id,)).fetchone()

        if seat is None:
            flash("Seat not found.")
            return redirect(url_for("admin_workspaces"))

        if seat["is_active"] != 1:
            flash("This seat is already inactive.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=seat["workspace_id"]
            ))

        if seat["status"] == "Booked":
            flash("Cannot deactivate a booked seat.")
            return redirect(url_for(
                "admin_seats",
                workspace_id=seat["workspace_id"]
            ))

        cursor = conn.execute("""
            UPDATE seats
            SET is_active = 0
            WHERE id = ?
            AND is_active = 1
            AND status = 'Available'
        """, (seat_id,))

        conn.commit()

        if cursor.rowcount == 0:
            flash("Seat could not be deactivated.")
        else:
            flash("Seat deactivated successfully.")

        workspace_id = seat["workspace_id"]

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