
from flask import Flask, render_template, request, redirect, session, send_file
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from functools import wraps
from datetime import timedelta, date
import os
import secrets
import uuid
import psycopg2
from psycopg2 import pool
from psycopg2 import IntegrityError, Error
from openpyxl import Workbook
from io import BytesIO
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from dotenv import load_dotenv
from flask_mail import Mail

load_dotenv()

app = Flask(__name__)

# ==========================================
# UPLOAD CONFIGURATION
# ==========================================

# EMPLOYEE PROFILE PHOTO UPLOAD

EMPLOYEE_UPLOAD_FOLDER = os.path.join(
    app.static_folder, "uploads", "employee_profiles"
)
os.makedirs(EMPLOYEE_UPLOAD_FOLDER, exist_ok=True)

ALLOWED_IMAGE_EXTENSIONS = {"png", "jpg", "jpeg", "webp"}

# PRODUCTION FINAL PROOF PHOTO UPLOAD

PRODUCTION_PROOF_FOLDER = os.path.join(
    app.static_folder, "uploads", "production_proofs"
)
os.makedirs(PRODUCTION_PROOF_FOLDER, exist_ok=True)

PRODUCTION_ALLOWED_EXTENSIONS = {"png", "jpg", "jpeg", "webp"}

app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024

app.secret_key = os.environ.get("SECRET_KEY") or secrets.token_hex(32)

app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.getenv(
        "SESSION_COOKIE_SECURE", "False"
    ).lower() == "true",
    PERMANENT_SESSION_LIFETIME=timedelta(minutes=30)
)

DATABASE_URL = os.environ.get("DATABASE_URL")

# EMAIL CONFIGURATION

app.config["MAIL_SERVER"] = os.getenv("MAIL_SERVER", "smtp.gmail.com")
app.config["MAIL_PORT"] = int(os.getenv("MAIL_PORT", 587))
app.config["MAIL_USE_TLS"] = os.getenv(
    "MAIL_USE_TLS", "True"
).lower() == "true"
app.config["MAIL_USERNAME"] = os.getenv("MAIL_USERNAME")
app.config["MAIL_PASSWORD"] = os.getenv("MAIL_PASSWORD")
app.config["MAIL_DEFAULT_SENDER"] = os.getenv("MAIL_USERNAME")

mail = Mail(app)

SUPER_ADMIN_EMAIL = os.getenv("SUPER_ADMIN_EMAIL")


# ==========================================
# DATABASE CONNECTION POOL
# ==========================================

if not DATABASE_URL:
    raise RuntimeError("DATABASE_URL is missing. Check your .env file.")

connection_pool = pool.ThreadedConnectionPool(
    1,
    10,
    dsn=DATABASE_URL,
    sslmode="require",
    connect_timeout=15
)


class Database:

    def __init__(self):
        self.connection = connection_pool.getconn()

    def execute(self, query, params=()):
        cursor = self.connection.cursor()
        query = query.replace("?", "%s")
        cursor.execute(query, params)
        return cursor

    def executemany(self, query, params):
        cursor = self.connection.cursor()
        query = query.replace("?", "%s")
        cursor.executemany(query, params)
        return cursor

    def commit(self):
        self.connection.commit()

    def rollback(self):
        self.connection.rollback()

    def close(self):

        if self.connection is not None:

            conn = self.connection
            self.connection = None

            try:
                conn.rollback()
                connection_pool.putconn(conn)

            except psycopg2.Error:
                connection_pool.putconn(conn, close=True)


def get_db():
    return Database()


# ==========================================
# PRODUCTION STAGE SETTINGS
# ==========================================

PRODUCTION_STAGES = [
    "Designing",
    "Manufacturing",
    "Finishing",
    "Quality Checking",
    "Ready for Delivery"
]


def allowed_image(filename):
    return (
        bool(filename)
        and "." in filename
        and filename.rsplit(".", 1)[1].lower()
        in PRODUCTION_ALLOWED_EXTENSIONS
    )


# ==========================================
# DATABASE TABLE CREATION
# ==========================================

def init_db():

    conn = get_db()

    try:

        # USERS TABLE

        conn.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id BIGSERIAL PRIMARY KEY,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'super_admin',
                email TEXT
            )
        """)

        conn.execute("""
            ALTER TABLE users
            ADD COLUMN IF NOT EXISTS role TEXT NOT NULL DEFAULT 'super_admin'
        """)

        conn.execute("""
            ALTER TABLE users
            ADD COLUMN IF NOT EXISTS email TEXT
        """)

        conn.execute("""
            ALTER TABLE users
            ADD COLUMN IF NOT EXISTS profile_photo TEXT
        """)

        conn.execute("""
            UPDATE users
            SET role = 'super_admin'
            WHERE role IS NULL OR role = ''
        """)

        conn.execute("""
            UPDATE users
            SET role = 'employee'
            WHERE LOWER(role) = 'staff'
        """)

        # PATIENTS TABLE

        conn.execute("""
            CREATE TABLE IF NOT EXISTS patients (
                id BIGSERIAL PRIMARY KEY,
                name TEXT NOT NULL,
                phone TEXT NOT NULL,
                address TEXT NOT NULL
            )
        """)

        conn.execute("""
            ALTER TABLE patients
            ADD COLUMN IF NOT EXISTS created_by BIGINT
        """)

        # DENTISTS TABLE

        conn.execute("""
            CREATE TABLE IF NOT EXISTS dentists (
                id BIGSERIAL PRIMARY KEY,
                name TEXT NOT NULL,
                specialization TEXT NOT NULL,
                phone TEXT NOT NULL,
                email TEXT NOT NULL
            )
        """)

        conn.execute("""
            ALTER TABLE dentists
            ADD COLUMN IF NOT EXISTS created_by BIGINT
        """)

        # JOBS TABLE

        conn.execute("""
            CREATE TABLE IF NOT EXISTS jobs (
                id BIGSERIAL PRIMARY KEY,
                patient_name TEXT NOT NULL,
                dentist_name TEXT NOT NULL,
                job_type TEXT NOT NULL,
                order_date TEXT NOT NULL,
                due_date TEXT NOT NULL,
                status TEXT NOT NULL
            )
        """)

        conn.execute("""
            ALTER TABLE jobs
            ADD COLUMN IF NOT EXISTS assigned_employee_id BIGINT
        """)

        # PRODUCTIONS TABLE

        conn.execute("""
            CREATE TABLE IF NOT EXISTS productions (
                id BIGSERIAL PRIMARY KEY,
                job_id BIGINT NOT NULL,
                technician TEXT NOT NULL,
                stage TEXT NOT NULL,
                start_date TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'Pending'
            )
        """)

        conn.execute("""
            ALTER TABLE productions
            ADD COLUMN IF NOT EXISTS status TEXT NOT NULL DEFAULT 'Pending'
        """)

        conn.execute("""
            ALTER TABLE productions
            ADD COLUMN IF NOT EXISTS proof_photo TEXT
        """)

        # BILLS TABLE

        conn.execute("""
            CREATE TABLE IF NOT EXISTS bills (
                id BIGSERIAL PRIMARY KEY,
                job_id BIGINT NOT NULL,
                patient_name TEXT NOT NULL,
                amount DOUBLE PRECISION NOT NULL,
                bill_date TEXT NOT NULL,
                payment_method TEXT NOT NULL,
                payment_status TEXT NOT NULL
            )
        """)

        conn.execute("""
            ALTER TABLE bills
            ADD COLUMN IF NOT EXISTS created_by BIGINT
        """)

        # SETTINGS TABLE

        conn.execute("""
            CREATE TABLE IF NOT EXISTS settings (
                setting_name TEXT PRIMARY KEY,
                setting_value TEXT
            )
        """)

        default_settings = [
            ("clinic_name", "Dental Factory"),
            ("phone", ""),
            ("email", ""),
            ("address", "")
        ]

        conn.executemany("""
            INSERT INTO settings (setting_name, setting_value)
            VALUES (?, ?)
            ON CONFLICT (setting_name) DO NOTHING
        """, default_settings)

        conn.commit()

    except Error:
        conn.rollback()
        raise

    finally:
        conn.close()


# ==========================================
# LOGIN AUTHENTICATION
# ==========================================

def login_required(view):

    @wraps(view)
    def wrapped_view(*args, **kwargs):

        if "user_id" not in session:
            return redirect("/login")

        conn = get_db()

        try:
            user = conn.execute("""
                SELECT id, username, role
                FROM users
                WHERE id = ?
            """, (session["user_id"],)).fetchone()

        finally:
            conn.close()

        if not user:
            session.clear()
            return redirect("/login")

        session["username"] = user[1]
        session["role"] = user[2]

        return view(*args, **kwargs)

    return wrapped_view



# ==========================================
# ROLE-BASED ACCESS CONTROL
# ==========================================

def role_required(*allowed_roles):

    valid_roles = {"super_admin", "admin", "employee"}

    if not allowed_roles or not set(allowed_roles).issubset(valid_roles):
        raise ValueError("Invalid role configuration.")

    def decorator(f):

        @wraps(f)
        def decorated_function(*args, **kwargs):

            if "user_id" not in session:
                return redirect("/login")

            # login_required already refreshes the role from database.
            user_role = session.get("role")

            if not user_role:
                session.clear()
                return redirect("/login")

            if user_role not in allowed_roles:
                return "Access Denied - You don't have permission.", 403

            return f(*args, **kwargs)

        return decorated_function

    return decorator

# ==========================================
# CREATE ADMIN ACCOUNT
# ==========================================

@app.route("/create_admin", methods=["GET", "POST"])
@login_required
@role_required("super_admin")
def create_admin():

    error = None

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not username or not email or not password:
            error = "All fields are required."

        elif len(password) < 8:
            error = "Password must contain at least 8 characters."

        elif "@" not in email or "." not in email:
            error = "Enter a valid email address."

        else:

            conn = get_db()

            try:
                conn.execute("""
                    INSERT INTO users (username, email, password_hash, role)
                    VALUES (?, ?, ?, 'admin')
                """, (
                    username,
                    email,
                    generate_password_hash(password)
                ))

                conn.commit()
                return redirect("/")

            except IntegrityError:
                conn.rollback()
                error = "Username or email already exists."

            except Error:
                conn.rollback()
                error = "Unable to create admin account."

            finally:
                conn.close()

    return render_template("create_admin.html", error=error)


# ==========================================
# CREATE EMPLOYEE ACCOUNT
# ==========================================

@app.route("/create_employee", methods=["GET", "POST"])
@login_required
@role_required("admin")
def create_employee():

    error = None

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not username or not email or not password:
            error = "All fields are required."

        elif len(password) < 8:
            error = "Password must contain at least 8 characters."

        elif "@" not in email or "." not in email:
            error = "Enter a valid email address."

        else:

            conn = get_db()

            try:
                conn.execute("""
                    INSERT INTO users (username, email, password_hash, role)
                    VALUES (?, ?, ?, 'employee')
                """, (
                    username,
                    email,
                    generate_password_hash(password)
                ))

                conn.commit()
                return redirect("/admin_dashboard")

            except IntegrityError:
                conn.rollback()
                error = "Username or email already exists."

            except Error:
                conn.rollback()
                error = "Unable to create employee account."

            finally:
                conn.close()

    return render_template("create_employee.html", error=error)


# ==========================================
# INITIAL SUPER ADMIN SETUP
# ==========================================

@app.route("/setup-admin", methods=["GET", "POST"])
def setup_admin():

    conn = get_db()

    try:
        admin_exists = conn.execute("""
            SELECT id FROM users LIMIT 1
        """).fetchone()

    finally:
        conn.close()

    if admin_exists:
        return redirect("/login")

    error = None

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        if not username or not password:
            error = "Please enter a username and password."

        elif len(password) < 8:
            error = "Password must contain at least 8 characters."

        elif password != confirm_password:
            error = "Passwords do not match."

        else:

            conn = get_db()

            try:
                existing_user = conn.execute("""
                    SELECT id FROM users LIMIT 1
                """).fetchone()

                if existing_user:
                    return redirect("/login")

                conn.execute("""
                    INSERT INTO users (username, password_hash, role)
                    VALUES (?, ?, 'super_admin')
                """, (
                    username,
                    generate_password_hash(password)
                ))

                conn.commit()
                return redirect("/login")

            except IntegrityError:
                conn.rollback()
                error = "That username already exists."

            except Error:
                conn.rollback()
                error = "Unable to create Super Admin account."

            finally:
                conn.close()

    return render_template("setup_admin.html", error=error)


# ==========================================
# LOGIN
# ==========================================

@app.route("/login", methods=["GET", "POST"])
def login():

    error = None

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        conn = get_db()

        try:
            user = conn.execute("""
                SELECT id, username, password_hash, role
                FROM users
                WHERE username = ?
            """, (username,)).fetchone()

        finally:
            conn.close()

        if user and check_password_hash(user[2], password):

            if user[3] not in ("super_admin", "admin", "employee"):
                error = "Invalid account role."

            else:
                session.clear()
                session["user_id"] = user[0]
                session["username"] = user[1]
                session["role"] = user[3]
                session.permanent = True

                if user[3] == "super_admin":
                    return redirect("/")

                if user[3] == "admin":
                    return redirect("/admin_dashboard")

                return redirect("/employee_dashboard")

        else:
            error = "Invalid username or password."

    return render_template("login.html", error=error)


# ==========================================
# CHECK USER ROLE
# ==========================================

@app.route("/my-role")
@login_required
def my_role():

    return f"""
        Username: {session['username']}<br>
        Role: {session['role']}
    """


# ==========================================
# LOGOUT
# ==========================================

@app.route("/logout")
@login_required
def logout():

    session.clear()
    return redirect("/login")


# ==========================================
# SUPER ADMIN DASHBOARD
# ==========================================

@app.route("/")
@login_required
@role_required("super_admin")
def home():

    conn = get_db()

    try:

        total_jobs = conn.execute(
            "SELECT COUNT(*) FROM jobs"
        ).fetchone()[0]

        pending_jobs = conn.execute("""
            SELECT COUNT(*) FROM jobs
            WHERE status = 'Pending'
        """).fetchone()[0]

        in_progress_jobs = conn.execute("""
            SELECT COUNT(*) FROM jobs
            WHERE status = 'In Progress'
        """).fetchone()[0]

        completed_jobs = conn.execute("""
            SELECT COUNT(*) FROM jobs
            WHERE status = 'Completed'
        """).fetchone()[0]

        total_patients = conn.execute(
            "SELECT COUNT(*) FROM patients"
        ).fetchone()[0]

        total_dentists = conn.execute(
            "SELECT COUNT(*) FROM dentists"
        ).fetchone()[0]

        total_production = conn.execute(
            "SELECT COUNT(*) FROM productions"
        ).fetchone()[0]

        todays_production = conn.execute("""
            SELECT COUNT(*) FROM productions
            WHERE start_date = CURRENT_DATE::text
        """).fetchone()[0]

        total_revenue = conn.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM bills
            WHERE payment_status = 'Paid'
        """).fetchone()[0]

        pending_payment = conn.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM bills
            WHERE payment_status = 'Pending'
        """).fetchone()[0]

        total_bills = conn.execute(
            "SELECT COUNT(*) FROM bills"
        ).fetchone()[0]

        monthly_revenue = conn.execute("""
            SELECT
                TO_CHAR(months.month, 'Mon YYYY'),
                COALESCE(SUM(b.amount), 0)
            FROM generate_series(
                DATE_TRUNC('month', CURRENT_DATE) - INTERVAL '5 months',
                DATE_TRUNC('month', CURRENT_DATE),
                INTERVAL '1 month'
            ) AS months(month)
            LEFT JOIN bills b
                ON DATE_TRUNC('month', b.bill_date::date) = months.month
                AND b.payment_status = 'Paid'
            GROUP BY months.month
            ORDER BY months.month
        """).fetchall()

        revenue_labels = [row[0] for row in monthly_revenue]
        revenue_values = [float(row[1]) for row in monthly_revenue]

        job_status_data = [
            pending_jobs,
            in_progress_jobs,
            completed_jobs
        ]

        recent_jobs = conn.execute("""
            SELECT id, patient_name, job_type, status, due_date
            FROM jobs
            ORDER BY id DESC
            LIMIT 5
        """).fetchall()

        notifications = []

        overdue_jobs = conn.execute("""
            SELECT patient_name, job_type, due_date
            FROM jobs
            WHERE due_date::date < CURRENT_DATE
            AND status != 'Completed'
        """).fetchall()

        for job in overdue_jobs:
            notifications.append(
                f"Overdue Job: {job[0]} - {job[1]} (Due: {job[2]})"
            )

        pending_bills = conn.execute("""
            SELECT patient_name, amount
            FROM bills
            WHERE payment_status = 'Pending'
        """).fetchall()

        for bill in pending_bills:
            notifications.append(
                f"Pending Payment: {bill[0]} - INR {bill[1]:,.2f}"
            )

    finally:
        conn.close()

    return render_template(
        "index.html",
        total_patients=total_patients,
        total_dentists=total_dentists,
        total_jobs=total_jobs,
        pending_jobs=pending_jobs,
        in_progress_jobs=in_progress_jobs,
        completed_jobs=completed_jobs,
        total_production=total_production,
        todays_production=todays_production,
        total_revenue=total_revenue,
        pending_payment=pending_payment,
        total_bills=total_bills,
        revenue_labels=revenue_labels,
        revenue_values=revenue_values,
        job_status_data=job_status_data,
        recent_jobs=recent_jobs,
        notifications=notifications
    )


# ==========================================
# ADMIN DASHBOARD
# ==========================================

@app.route("/admin_dashboard")
@login_required
@role_required("admin")
def admin_dashboard():

    conn = get_db()

    try:

        total_employees = conn.execute("""
            SELECT COUNT(*) FROM users
            WHERE role = 'employee'
        """).fetchone()[0]

        assigned_jobs = conn.execute("""
            SELECT COUNT(*) FROM jobs
            WHERE assigned_employee_id IS NOT NULL
        """).fetchone()[0]

        pending_jobs = conn.execute("""
            SELECT COUNT(*) FROM jobs
            WHERE status = 'Pending'
        """).fetchone()[0]

        completed_jobs = conn.execute("""
            SELECT COUNT(*) FROM jobs
            WHERE status = 'Completed'
        """).fetchone()[0]

        notifications = []

        overdue_jobs = conn.execute("""
            SELECT patient_name, job_type, due_date
            FROM jobs
            WHERE due_date::date < CURRENT_DATE
            AND status != 'Completed'
        """).fetchall()

        for job in overdue_jobs:
            notifications.append(
                f"Overdue Job: {job[0]} - {job[1]} (Due: {job[2]})"
            )

    finally:
        conn.close()

    return render_template(
        "admin_dashboard.html",
        total_employees=total_employees,
        assigned_jobs=assigned_jobs,
        pending_jobs=pending_jobs,
        completed_jobs=completed_jobs,
        notifications=notifications
    )


# ==========================================
# ADMIN PRODUCTION - VIEW ONLY
# ==========================================

@app.route("/admin_production")
@login_required
@role_required("admin")
def admin_production():

    conn = get_db()

    try:

        total_production = conn.execute("""
            SELECT COUNT(*) FROM productions
        """).fetchone()[0]

        pending_production = conn.execute("""
            SELECT COUNT(*) FROM productions
            WHERE LOWER(status) = 'pending'
        """).fetchone()[0]

        in_progress_production = conn.execute("""
            SELECT COUNT(*) FROM productions
            WHERE LOWER(status) = 'in progress'
        """).fetchone()[0]

        completed_production = conn.execute("""
            SELECT COUNT(*) FROM productions
            WHERE LOWER(status) = 'completed'
        """).fetchone()[0]

        productions = conn.execute("""
            SELECT
                p.id,
                p.job_id,
                j.patient_name,
                j.job_type,
                p.technician,
                p.stage,
                p.start_date,
                p.status,
                p.proof_photo
            FROM productions p
            LEFT JOIN jobs j ON p.job_id = j.id
            ORDER BY p.job_id DESC,
                CASE p.stage
                    WHEN 'Designing' THEN 1
                    WHEN 'Manufacturing' THEN 2
                    WHEN 'Finishing' THEN 3
                    WHEN 'Quality Checking' THEN 4
                    WHEN 'Ready for Delivery' THEN 5
                    ELSE 6
                END
        """).fetchall()

    finally:
        conn.close()

    return render_template(
        "admin_production.html",
        total_production=total_production,
        pending_production=pending_production,
        in_progress_production=in_progress_production,
        completed_production=completed_production,
        productions=productions
    )


# ==========================================
# EMPLOYEE DASHBOARD
# ==========================================

@app.route("/employee_dashboard")
@login_required
@role_required("employee")
def employee_dashboard():

    conn = get_db()

    try:

        assigned_jobs = conn.execute("""
            SELECT COUNT(*) FROM jobs
            WHERE assigned_employee_id = ?
        """, (session["user_id"],)).fetchone()[0]

        pending_jobs = conn.execute("""
            SELECT COUNT(*) FROM jobs
            WHERE assigned_employee_id = ?
            AND status = 'Pending'
        """, (session["user_id"],)).fetchone()[0]

        completed_jobs = conn.execute("""
            SELECT COUNT(*) FROM jobs
            WHERE assigned_employee_id = ?
            AND status = 'Completed'
        """, (session["user_id"],)).fetchone()[0]

        employee = conn.execute("""
            SELECT profile_photo
            FROM users
            WHERE id = ?
        """, (session["user_id"],)).fetchone()

        profile_photo = employee[0] if employee else None

    finally:
        conn.close()

    return render_template(
        "employee_dashboard.html",
        assigned_jobs=assigned_jobs,
        pending_jobs=pending_jobs,
        completed_jobs=completed_jobs,
        profile_photo=profile_photo
    )


# ==========================================
# EMPLOYEE PROFILE
# ==========================================

@app.route("/employee_profile")
@login_required
@role_required("employee")
def employee_profile():

    conn = get_db()

    try:
        employee = conn.execute("""
            SELECT id, username, email, role
            FROM users
            WHERE id = ?
        """, (session["user_id"],)).fetchone()

    finally:
        conn.close()

    if not employee:
        return "Employee not found", 404

    return render_template(
        "employee_profile.html",
        employee=employee
    )

# ==========================================
# EMPLOYEE - VIEW ASSIGNED JOBS
# ==========================================

@app.route("/employee_jobs")
@login_required
@role_required("employee")
def employee_jobs():

    conn = get_db()

    try:

        jobs = conn.execute("""
            SELECT id, patient_name, dentist_name,
                   job_type, due_date, status
            FROM jobs
            WHERE assigned_employee_id = ?
            ORDER BY id DESC
        """, (session["user_id"],)).fetchall()

        productions = conn.execute("""
            SELECT p.id, p.job_id, p.technician,
                   p.stage, p.start_date, p.status
            FROM productions p
            JOIN jobs j ON p.job_id = j.id
            WHERE j.assigned_employee_id = ?
            ORDER BY p.job_id ASC,
                CASE p.stage
                    WHEN 'Designing' THEN 1
                    WHEN 'Manufacturing' THEN 2
                    WHEN 'Finishing' THEN 3
                    WHEN 'Quality Checking' THEN 4
                    WHEN 'Ready for Delivery' THEN 5
                    ELSE 6
                END
        """, (session["user_id"],)).fetchall()

    finally:
        conn.close()

    return render_template(
        "employee_jobs.html",
        jobs=jobs,
        productions=productions
    )


# ==========================================
# EMPLOYEE PRODUCTION - STAGE INITIALIZATION
# ==========================================

def initialize_job_stages(conn, job_id, technician):

    """
    Create only missing production stages.
    Existing production records are preserved.
    """

    existing_rows = conn.execute("""
        SELECT stage
        FROM productions
        WHERE job_id = ?
    """, (job_id,)).fetchall()

    existing_stages = {
        row[0].strip().lower()
        for row in existing_rows
        if row[0]
    }

    today = date.today().isoformat()

    for stage in PRODUCTION_STAGES:

        if stage.lower() not in existing_stages:

            conn.execute("""
                INSERT INTO productions
                (job_id, technician, stage, start_date, status)
                VALUES (?, ?, ?, ?, 'Pending')
            """, (
                job_id,
                technician,
                stage,
                today
            ))


# ==========================================
# EMPLOYEE PRODUCTION PAGE
# ==========================================

@app.route("/employee_production")
@login_required
@role_required("employee")
def employee_production():

    conn = get_db()

    try:

        assigned_jobs = conn.execute("""
            SELECT id, patient_name, dentist_name,
                   job_type, due_date, status
            FROM jobs
            WHERE assigned_employee_id = ?
            ORDER BY id DESC
        """, (session["user_id"],)).fetchall()

        # Initialize only missing stages for assigned jobs.
        for job in assigned_jobs:
            initialize_job_stages(
                conn,
                job[0],
                session["username"]
            )

        conn.commit()

        production_jobs = []

        for job in assigned_jobs:

            stages = conn.execute("""
                SELECT id, job_id, technician, stage,
                       start_date, status, proof_photo
                FROM productions
                WHERE job_id = ?
                ORDER BY CASE stage
                    WHEN 'Designing' THEN 1
                    WHEN 'Manufacturing' THEN 2
                    WHEN 'Finishing' THEN 3
                    WHEN 'Quality Checking' THEN 4
                    WHEN 'Ready for Delivery' THEN 5
                    ELSE 6
                END
            """, (job[0],)).fetchall()

            completed_count = sum(
                1 for stage in stages
                if stage[5] and stage[5].lower() == "completed"
            )

            production_jobs.append({
                "job": job,
                "stages": stages,
                "completed_count": completed_count,
                "progress": int((completed_count / 5) * 100)
            })

    except Error:
        conn.rollback()
        raise

    finally:
        conn.close()

    return render_template(
        "employee_production.html",
        production_jobs=production_jobs
    )




# ==========================================
# EMPLOYEE - COMPLETE PRODUCTION STAGE
# FINAL STAGE REQUIRES PROOF PHOTO
# ==========================================

@app.route(
    "/complete_production_stage/<int:production_id>",
    methods=["POST"]
)
@login_required
@role_required("employee")
def complete_production_stage(production_id):

    # TEMPORARY DIAGNOSTIC
    print("====================================")
    print("UPLOAD ROUTE REACHED")
    print("PRODUCTION ID:", production_id)
    print("USERNAME:", session.get("username"))
    print("ROLE:", session.get("role"))
    print("USER ID:", session.get("user_id"))
    print("====================================")

    conn = get_db()
    saved_path = None

    try:

        # Get production and verify employee ownership
        production = conn.execute("""
            SELECT
                p.id,
                p.job_id,
                p.stage,
                p.status,
                p.proof_photo,
                j.assigned_employee_id
            FROM productions p
            JOIN jobs j ON p.job_id = j.id
            WHERE p.id = ?
            AND j.assigned_employee_id = ?
            FOR UPDATE OF p, j
        """, (
            production_id,
            session["user_id"]
        )).fetchone()

        if not production:
            conn.rollback()
            return "Production stage not found or access denied.", 404

        job_id = production[1]
        current_stage = production[2]
        current_status = production[3]

        if current_stage not in PRODUCTION_STAGES:
            conn.rollback()
            return "Invalid production stage.", 400

        if current_status == "Completed":
            conn.rollback()
            return redirect("/employee_production")

        stage_index = PRODUCTION_STAGES.index(current_stage)

        # Check previous stages
        previous_stages = conn.execute("""
            SELECT stage, status
            FROM productions
            WHERE job_id = ?
        """, (job_id,)).fetchall()

        status_by_stage = {
            row[0]: row[1]
            for row in previous_stages
        }

        for previous_stage in PRODUCTION_STAGES[:stage_index]:

            if status_by_stage.get(previous_stage) != "Completed":
                conn.rollback()
                return (
                    "Please complete the previous production stage first.",
                    400
                )

        # ==================================
        # FINAL STAGE - PROOF PHOTO REQUIRED
        # ==================================

        if current_stage == "Ready for Delivery":

            uploaded_photo = request.files.get("proof_photo")

            if not uploaded_photo or not uploaded_photo.filename:
                conn.rollback()
                return (
                    "Please select the final production proof photo.",
                    400
                )

            if not allowed_image(uploaded_photo.filename):
                conn.rollback()
                return (
                    "Only PNG, JPG, JPEG and WEBP images are allowed.",
                    400
                )

            extension = uploaded_photo.filename.rsplit(
                ".", 1
            )[-1].lower()

            unique_filename = f"{uuid.uuid4().hex}.{extension}"

            os.makedirs(
                PRODUCTION_PROOF_FOLDER,
                exist_ok=True
            )

            saved_path = os.path.join(
                PRODUCTION_PROOF_FOLDER,
                unique_filename
            )

            relative_path = (
                "uploads/production_proofs/" + unique_filename
            )

            # Save uploaded photo
            uploaded_photo.save(saved_path)

            # Save photo path in database
            conn.execute("""
                UPDATE productions
                SET status = 'Completed',
                    proof_photo = ?
                WHERE id = ?
            """, (
                relative_path,
                production_id
            ))

            # Mark job as completed
            conn.execute("""
                UPDATE jobs
                SET status = 'Completed'
                WHERE id = ?
                AND assigned_employee_id = ?
            """, (
                job_id,
                session["user_id"]
            ))

            conn.commit()

            saved_path = None

        # ==================================
        # NORMAL STAGES - NO PHOTO REQUIRED
        # ==================================

        else:

            conn.execute("""
                UPDATE productions
                SET status = 'Completed'
                WHERE id = ?
            """, (production_id,))

            # Unlock next stage
            if stage_index + 1 < len(PRODUCTION_STAGES):

                next_stage = PRODUCTION_STAGES[
                    stage_index + 1
                ]

                conn.execute("""
                    UPDATE productions
                    SET status = 'In Progress'
                    WHERE job_id = ?
                    AND stage = ?
                    AND status = 'Pending'
                """, (
                    job_id,
                    next_stage
                ))

            # Update job status
            conn.execute("""
                UPDATE jobs
                SET status = 'In Progress'
                WHERE id = ?
                AND assigned_employee_id = ?
                AND status != 'Completed'
            """, (
                job_id,
                session["user_id"]
            ))

            conn.commit()

    except Exception:

        conn.rollback()

        # Remove uploaded file if database update fails
        if saved_path and os.path.exists(saved_path):
            os.remove(saved_path)

        app.logger.exception(
            "Production stage completion failed. Production ID: %s",
            production_id
        )

        raise

    finally:
        conn.close()

    return redirect("/employee_production")


# ==========================================
# EMPLOYEE MANAGEMENT
# ==========================================

@app.route("/employees", methods=["GET", "POST"])
@login_required
@role_required("admin")
def employees():

    error = None

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        photo = request.files.get("profile_photo")
        photo_path = None
        saved_photo_path = None

        if not username or not email or not password:
            error = "All fields are required."

        elif len(password) < 8:
            error = "Password must contain at least 8 characters."

        elif "@" not in email or "." not in email:
            error = "Enter a valid email address."

        elif photo and photo.filename:

            filename = secure_filename(photo.filename)

            extension = (
                filename.rsplit(".", 1)[-1].lower()
                if "." in filename else ""
            )

            if extension not in ALLOWED_IMAGE_EXTENSIONS:
                error = "Only PNG, JPG, JPEG and WEBP images are allowed."

        if error is None:

            if photo and photo.filename:

                filename = secure_filename(photo.filename)
                extension = filename.rsplit(".", 1)[-1].lower()

                unique_filename = f"{uuid.uuid4().hex}.{extension}"

                saved_photo_path = os.path.join(
                    EMPLOYEE_UPLOAD_FOLDER,
                    unique_filename
                )

                photo.save(saved_photo_path)

                photo_path = (
                    "uploads/employee_profiles/" + unique_filename
                )

            conn = get_db()

            try:

                conn.execute("""
                    INSERT INTO users
                    (username, email, password_hash, role, profile_photo)
                    VALUES (?, ?, ?, 'employee', ?)
                """, (
                    username,
                    email,
                    generate_password_hash(password),
                    photo_path
                ))

                conn.commit()
                return redirect("/employees")

            except IntegrityError:

                conn.rollback()
                error = "Username or email already exists."

            except Error:

                conn.rollback()
                error = "Unable to create employee account."

            finally:

                conn.close()

                if (
                    error
                    and saved_photo_path
                    and os.path.exists(saved_photo_path)
                ):
                    os.remove(saved_photo_path)

    conn = get_db()

    try:

        employee_list = conn.execute("""
            SELECT id, username, email, profile_photo
            FROM users
            WHERE role = 'employee'
            ORDER BY id DESC
        """).fetchall()

    finally:
        conn.close()

    return render_template(
        "employees.html",
        employees=employee_list,
        error=error
    )

# ==========================================
# DELETE EMPLOYEE - ADMIN ONLY
# ==========================================

@app.route("/delete_employee/<int:employee_id>", methods=["POST"])
@login_required
@role_required("admin")
def delete_employee(employee_id):

    conn = get_db()

    try:

        employee = conn.execute("""
            SELECT id, username
            FROM users
            WHERE id = ?
            AND role = 'employee'
        """, (employee_id,)).fetchone()

        if not employee:
            return "Employee not found.", 404

        conn.execute("""
            DELETE FROM users
            WHERE id = ?
            AND role = 'employee'
        """, (employee_id,))

        conn.commit()
        return redirect("/employees")

    except Error:
        conn.rollback()
        return (
            "Unable to remove employee. Check whether this employee has linked records.",
            400
        )

    finally:
        conn.close()


# ==========================================
# PATIENT MANAGEMENT - ADMIN ONLY
# ==========================================

@app.route("/patients", methods=["GET", "POST"])
@login_required
@role_required("admin")
def patients():

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        phone = request.form.get("phone", "").strip()
        address = request.form.get("address", "").strip()

        if not name or not phone or not address:
            return "All fields are required."

        conn = get_db()

        try:
            conn.execute("""
                INSERT INTO patients
                (name, phone, address, created_by)
                VALUES (?, ?, ?, ?)
            """, (
                name,
                phone,
                address,
                session.get("user_id")
            ))

            conn.commit()

        except Error:
            conn.rollback()
            return "Unable to add patient."

        finally:
            conn.close()

        return redirect("/patients")

    search_query = request.args.get("q", "").strip()

    conn = get_db()

    try:

        if search_query:

            patient_list = conn.execute("""
                SELECT * FROM patients
                WHERE name ILIKE ? OR phone ILIKE ?
                ORDER BY id DESC
            """, (
                f"%{search_query}%",
                f"%{search_query}%"
            )).fetchall()

        else:

            patient_list = conn.execute("""
                SELECT * FROM patients
                ORDER BY id DESC
            """).fetchall()

    finally:
        conn.close()

    return render_template(
        "patients.html",
        patients=patient_list,
        search_query=search_query
    )


# ==========================================
# EDIT PATIENT - ADMIN ONLY
# ==========================================

@app.route("/edit_patient/<int:id>", methods=["GET", "POST"])
@login_required
@role_required("admin")
def edit_patient(id):

    conn = get_db()

    try:

        if request.method == "POST":

            name = request.form.get("name", "").strip()
            phone = request.form.get("phone", "").strip()
            address = request.form.get("address", "").strip()

            if not name or not phone or not address:
                return "All fields are required."

            conn.execute("""
                UPDATE patients
                SET name = ?, phone = ?, address = ?
                WHERE id = ?
            """, (name, phone, address, id))

            conn.commit()
            return redirect("/patients")

        patient = conn.execute("""
            SELECT * FROM patients
            WHERE id = ?
        """, (id,)).fetchone()

    finally:
        conn.close()

    if patient is None:
        return redirect("/patients")

    return render_template(
        "edit_patient.html",
        patient=patient
    )


# ==========================================
# DELETE PATIENT - ADMIN ONLY
# ==========================================

@app.route("/delete_patient/<int:id>", methods=["POST"])
@login_required
@role_required("admin")
def delete_patient(id):

    conn = get_db()

    try:

        conn.execute("""
            DELETE FROM patients
            WHERE id = ?
        """, (id,))

        conn.commit()

    except Error:
        conn.rollback()
        return "Unable to delete patient. Related records may exist."

    finally:
        conn.close()

    return redirect("/patients")


# ==========================================
# DENTIST MANAGEMENT - ADMIN ONLY
# ==========================================

@app.route("/dentists", methods=["GET", "POST"])
@login_required
@role_required("admin")
def dentists():

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        specialization = request.form.get("specialization", "").strip()
        phone = request.form.get("phone", "").strip()
        email = request.form.get("email", "").strip()

        if not name or not specialization or not phone or not email:
            return "All fields are required."

        conn = get_db()

        try:

            conn.execute("""
                INSERT INTO dentists
                (name, specialization, phone, email, created_by)
                VALUES (?, ?, ?, ?, ?)
            """, (
                name,
                specialization,
                phone,
                email,
                session.get("user_id")
            ))

            conn.commit()

        except Error:
            conn.rollback()
            return "Unable to add dentist."

        finally:
            conn.close()

        return redirect("/dentists")

    search_query = request.args.get("q", "").strip()

    conn = get_db()

    try:

        if search_query:

            dentist_list = conn.execute("""
                SELECT * FROM dentists
                WHERE name ILIKE ?
                OR specialization ILIKE ?
                OR phone ILIKE ?
                ORDER BY id DESC
            """, (
                f"%{search_query}%",
                f"%{search_query}%",
                f"%{search_query}%"
            )).fetchall()

        else:

            dentist_list = conn.execute("""
                SELECT * FROM dentists
                ORDER BY id DESC
            """).fetchall()

    finally:
        conn.close()

    return render_template(
        "dentists.html",
        dentists=dentist_list,
        search_query=search_query
    )


# ==========================================
# EDIT DENTIST - ADMIN ONLY
# ==========================================

@app.route("/edit_dentist/<int:id>", methods=["GET", "POST"])
@login_required
@role_required("admin")
def edit_dentist(id):

    conn = get_db()

    try:

        if request.method == "POST":

            name = request.form.get("name", "").strip()
            specialization = request.form.get("specialization", "").strip()
            phone = request.form.get("phone", "").strip()
            email = request.form.get("email", "").strip()

            if not name or not specialization or not phone or not email:
                return "All fields are required."

            conn.execute("""
                UPDATE dentists
                SET name = ?, specialization = ?, phone = ?, email = ?
                WHERE id = ?
            """, (name, specialization, phone, email, id))

            conn.commit()
            return redirect("/dentists")

        dentist = conn.execute("""
            SELECT * FROM dentists
            WHERE id = ?
        """, (id,)).fetchone()

    finally:
        conn.close()

    if dentist is None:
        return redirect("/dentists")

    return render_template(
        "edit_dentist.html",
        dentist=dentist
    )


# ==========================================
# DELETE DENTIST - ADMIN ONLY
# ==========================================

@app.route("/delete_dentist/<int:id>", methods=["POST"])
@login_required
@role_required("admin")
def delete_dentist(id):

    conn = get_db()

    try:

        conn.execute("""
            DELETE FROM dentists
            WHERE id = ?
        """, (id,))

        conn.commit()

    except Error:
        conn.rollback()
        return "Unable to delete dentist. Related records may exist."

    finally:
        conn.close()

    return redirect("/dentists")


# ==========================================
# JOB TRACKING - SUPER ADMIN VIEW ONLY
# ==========================================

@app.route("/job_tracking", methods=["GET"])
@login_required
@role_required("super_admin")
def job_tracking():

    search_query = request.args.get("q", "").strip()

    conn = get_db()

    try:

        if search_query:

            job_list = conn.execute("""
                SELECT * FROM jobs
                WHERE patient_name ILIKE ?
                OR dentist_name ILIKE ?
                OR job_type ILIKE ?
                OR status ILIKE ?
                ORDER BY id DESC
            """, (
                f"%{search_query}%",
                f"%{search_query}%",
                f"%{search_query}%",
                f"%{search_query}%"
            )).fetchall()

        else:

            job_list = conn.execute("""
                SELECT * FROM jobs
                ORDER BY id DESC
            """).fetchall()

    finally:
        conn.close()

    return render_template(
        "job_tracking.html",
        jobs=job_list,
        search_query=search_query
    )


# ==========================================
# EDIT JOB - ADMIN ONLY
# ==========================================

@app.route("/edit_job/<int:id>", methods=["GET", "POST"])
@login_required
@role_required("admin")
def edit_job(id):

    conn = get_db()

    try:

        if request.method == "POST":

            patient_name = request.form.get("patient_name", "").strip()
            dentist_name = request.form.get("dentist_name", "").strip()
            job_type = request.form.get("job_type", "").strip()
            order_date = request.form.get("order_date", "").strip()
            due_date = request.form.get("due_date", "").strip()
            status = request.form.get("status", "").strip()

            if not (
                patient_name
                and dentist_name
                and job_type
                and order_date
                and due_date
                and status in ["Pending", "In Progress", "Completed"]
            ):
                return "Please enter valid job details."

            conn.execute("""
                UPDATE jobs
                SET patient_name = ?,
                    dentist_name = ?,
                    job_type = ?,
                    order_date = ?,
                    due_date = ?,
                    status = ?
                WHERE id = ?
            """, (
                patient_name,
                dentist_name,
                job_type,
                order_date,
                due_date,
                status,
                id
            ))

            conn.commit()
            return redirect("/job_tracking")

        job = conn.execute("""
            SELECT * FROM jobs
            WHERE id = ?
        """, (id,)).fetchone()

    finally:
        conn.close()

    if job is None:
        return redirect("/job_tracking")

    return render_template(
        "edit_job.html",
        job=job
    )


# ==========================================
# DELETE JOB - ADMIN ONLY
# ==========================================

@app.route("/delete_job/<int:id>", methods=["POST"])
@login_required
@role_required("admin")
def delete_job(id):

    conn = get_db()

    try:

        conn.execute(
            "DELETE FROM jobs WHERE id = ?",
            (id,)
        )

        conn.commit()

    except Error:
        conn.rollback()
        return redirect("/admin_jobs")

    finally:
        conn.close()

    return redirect("/admin_jobs")


# ==========================================
# ADMIN - ASSIGN JOBS TO EMPLOYEES
# ==========================================

@app.route("/admin_jobs", methods=["GET", "POST"])
@login_required
@role_required("admin")
def admin_jobs():

    conn = get_db()

    try:

        if request.method == "POST":

            job_id = request.form.get("job_id", "").strip()
            employee_id = request.form.get("employee_id", "").strip()

            if job_id.isdigit() and employee_id.isdigit():

                employee = conn.execute("""
                    SELECT id FROM users
                    WHERE id = ?
                    AND role = 'employee'
                """, (int(employee_id),)).fetchone()

                job = conn.execute("""
                    SELECT id FROM jobs
                    WHERE id = ?
                """, (int(job_id),)).fetchone()

                if employee and job:

                    conn.execute("""
                        UPDATE jobs
                        SET assigned_employee_id = ?
                        WHERE id = ?
                    """, (
                        int(employee_id),
                        int(job_id)
                    ))

                    conn.commit()

            return redirect("/admin_jobs")

        jobs = conn.execute("""
            SELECT id, patient_name, dentist_name,
                   job_type, due_date, status,
                   assigned_employee_id
            FROM jobs
            ORDER BY id DESC
        """).fetchall()

        employees = conn.execute("""
            SELECT id, username
            FROM users
            WHERE role = 'employee'
            ORDER BY username
        """).fetchall()

    finally:
        conn.close()

    return render_template(
        "admin_jobs.html",
        jobs=jobs,
        employees=employees
    )
@app.route("/check-david-jobs")
@login_required
@role_required("admin")
def check_david_jobs():

    conn = get_db()

    try:
        result = conn.execute("""
            SELECT
                u.id,
                u.username,
                u.role,
                j.id,
                j.patient_name,
                j.assigned_employee_id
            FROM users u
            LEFT JOIN jobs j
                ON j.assigned_employee_id = u.id
            WHERE LOWER(u.username) = 'david'
            ORDER BY j.id DESC
        """).fetchall()

    finally:
        conn.close()

    return "<pre>" + str(result) + "</pre>"


# ==========================================
# PRODUCTION MANAGEMENT - ADMIN ONLY
# ==========================================

@app.route("/production", methods=["GET", "POST"])
@login_required
@role_required("admin")
def production():

    conn = get_db()

    error = None
    success = None

    allowed_status = ["Pending", "In Progress", "Completed"]

    search_query = request.args.get("q", "").strip()

    try:

        if request.method == "POST":

            job_id = request.form.get("job_id", "").strip()
            technician = request.form.get("technician", "").strip()
            stage = request.form.get("stage", "").strip()
            start_date = request.form.get("start_date", "").strip()
            status = request.form.get("status", "").strip()

            if not job_id.isdigit():
                error = "Please select a valid Job ID."

            elif not technician:
                error = "Technician name is required."

            elif stage not in PRODUCTION_STAGES:
                error = "Please select a valid production stage."

            elif not start_date:
                error = "Start date is required."

            elif status not in allowed_status:
                error = "Please select a valid status."

            else:

                job = conn.execute("""
                    SELECT id FROM jobs
                    WHERE id = ?
                """, (int(job_id),)).fetchone()

                if not job:
                    error = "Selected job does not exist."

                else:

                    existing_stage = conn.execute("""
                        SELECT id FROM productions
                        WHERE job_id = ?
                        AND LOWER(stage) = LOWER(?)
                    """, (int(job_id), stage)).fetchone()

                    if existing_stage:
                        error = (
                            "This production stage already exists "
                            "for the selected job."
                        )

                    else:

                        # Admin can create a missing stage,
                        # but cannot mark it completed manually.
                        if status == "Completed":
                            error = (
                                "Stages must be completed by the assigned employee."
                            )

                        else:

                            conn.execute("""
                                INSERT INTO productions
                                (job_id, technician, stage, start_date, status)
                                VALUES (?, ?, ?, ?, ?)
                            """, (
                                int(job_id),
                                technician,
                                stage,
                                start_date,
                                status
                            ))

                            conn.commit()
                            success = "Production stage added successfully!"

        if search_query:

            production_list = conn.execute("""
                SELECT p.id, p.job_id, j.patient_name, j.job_type,
                       p.technician, p.stage, p.start_date, p.status
                FROM productions p
                JOIN jobs j ON p.job_id = j.id
                WHERE CAST(p.job_id AS TEXT) ILIKE ?
                   OR j.patient_name ILIKE ?
                   OR j.job_type ILIKE ?
                   OR p.technician ILIKE ?
                   OR p.stage ILIKE ?
                   OR p.status ILIKE ?
                ORDER BY p.id DESC
            """, (f"%{search_query}%",) * 6).fetchall()

        else:

            production_list = conn.execute("""
                SELECT p.id, p.job_id, j.patient_name, j.job_type,
                       p.technician, p.stage, p.start_date, p.status
                FROM productions p
                JOIN jobs j ON p.job_id = j.id
                ORDER BY p.id DESC
            """).fetchall()

        job_list = conn.execute("""
            SELECT id, patient_name, job_type
            FROM jobs
            ORDER BY id DESC
        """).fetchall()

    except Error:
        conn.rollback()
        error = "Unable to process production details."
        production_list = []
        job_list = []

    finally:
        conn.close()

    return render_template(
        "production.html",
        productions=production_list,
        jobs=job_list,
        search_query=search_query,
        error=error,
        success=success
    )


# ==========================================
# EDIT PRODUCTION - ADMIN ONLY
# EMPLOYEE CANNOT BYPASS STAGE WORKFLOW
# ==========================================

@app.route("/edit_production/<int:id>", methods=["GET", "POST"])
@login_required
@role_required("admin")
def edit_production(id):

    conn = get_db()

    try:

        if request.method == "POST":

            technician = request.form.get("technician", "").strip()
            stage = request.form.get("stage", "").strip()
            start_date = request.form.get("start_date", "").strip()
            status = request.form.get("status", "").strip()

            if (
                technician
                and stage in PRODUCTION_STAGES
                and start_date
                and status in ["Pending", "In Progress"]
            ):

                conn.execute("""
                    UPDATE productions
                    SET technician = ?,
                        stage = ?,
                        start_date = ?,
                        status = ?
                    WHERE id = ?
                """, (
                    technician,
                    stage,
                    start_date,
                    status,
                    id
                ))

                conn.commit()

            return redirect("/production")

        production_item = conn.execute("""
            SELECT id, job_id, technician, stage, start_date, status
            FROM productions
            WHERE id = ?
        """, (id,)).fetchone()

    finally:
        conn.close()

    if production_item is None:
        return redirect("/production")

    return render_template(
        "edit_production.html",
        item=production_item
    )


# ==========================================
# DELETE PRODUCTION - ADMIN ONLY
# ==========================================

@app.route("/delete_production/<int:id>", methods=["POST"])
@login_required
@role_required("admin")
def delete_production(id):

    conn = get_db()

    try:

        # Do not allow deleting completed production stages.
        conn.execute("""
            DELETE FROM productions
            WHERE id = ?
            AND status != 'Completed'
        """, (id,))

        conn.commit()

    except Error:
        conn.rollback()
        return redirect("/production")

    finally:
        conn.close()

    return redirect("/production")

# ==========================================
# BILLING - EXCEL EXPORT
# SUPER ADMIN & ADMIN
# ==========================================

@app.route("/export_billing")
@login_required
@role_required("super_admin", "admin")
def export_billing():

    conn = get_db()

    try:

        bills = conn.execute("""
            SELECT id, job_id, patient_name, amount,
                   bill_date, payment_method, payment_status
            FROM bills
            ORDER BY id DESC
        """).fetchall()

    finally:
        conn.close()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Billing Records"

    sheet.append([
        "Bill ID",
        "Job ID",
        "Patient Name",
        "Amount",
        "Bill Date",
        "Payment Method",
        "Payment Status"
    ])

    for bill in bills:
        sheet.append(list(bill))

    for column in sheet.columns:

        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )

        sheet.column_dimensions[
            column[0].column_letter
        ].width = max_length + 4

    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="Billing_Records.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# ==========================================
# BILLING - PDF INVOICE
# SUPER ADMIN & ADMIN
# ==========================================

@app.route("/download_invoice/<int:id>")
@login_required
@role_required("super_admin", "admin")
def download_invoice(id):

    conn = get_db()

    try:

        bill = conn.execute("""
            SELECT * FROM bills
            WHERE id = ?
        """, (id,)).fetchone()

        settings_rows = conn.execute("""
            SELECT setting_name, setting_value
            FROM settings
        """).fetchall()

        settings_data = dict(settings_rows)

    finally:
        conn.close()

    if not bill:
        return redirect("/billing")

    buffer = BytesIO()

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4
    )

    styles = getSampleStyleSheet()
    content = []

    clinic_name = settings_data.get(
        "clinic_name", "Lumident Dental Works"
    )

    clinic_phone = settings_data.get("phone", "")
    clinic_email = settings_data.get("email", "")
    clinic_address = settings_data.get("address", "")

    content.append(
        Paragraph(clinic_name, styles["Title"])
    )

    content.append(Spacer(1, 15))

    content.append(
        Paragraph("DENTAL INVOICE", styles["Heading1"])
    )

    content.append(Spacer(1, 15))

    content.append(
        Paragraph(f"Invoice ID: {bill[0]}", styles["Normal"])
    )

    content.append(
        Paragraph(f"Job ID: {bill[1]}", styles["Normal"])
    )

    content.append(
        Paragraph(f"Patient Name: {bill[2]}", styles["Normal"])
    )

    content.append(
        Paragraph(f"Amount: INR {bill[3]:,.2f}", styles["Normal"])
    )

    content.append(
        Paragraph(f"Bill Date: {bill[4]}", styles["Normal"])
    )

    content.append(
        Paragraph(f"Payment Method: {bill[5]}", styles["Normal"])
    )

    content.append(
        Paragraph(f"Payment Status: {bill[6]}", styles["Normal"])
    )

    content.append(Spacer(1, 25))

    content.append(
        Paragraph(f"Phone: {clinic_phone}", styles["Normal"])
    )

    content.append(
        Paragraph(f"Email: {clinic_email}", styles["Normal"])
    )

    content.append(
        Paragraph(f"Address: {clinic_address}", styles["Normal"])
    )

    content.append(Spacer(1, 25))

    content.append(
        Paragraph(
            "Thank you for your business!",
            styles["Italic"]
        )
    )

    pdf.build(content)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Invoice_{bill[0]}.pdf",
        mimetype="application/pdf"
    )


# ==========================================
# BILLING MANAGEMENT
# SUPER ADMIN - VIEW ONLY
# ADMIN - FULL BILLING ACCESS
# ==========================================

@app.route("/billing", methods=["GET", "POST"])
@login_required
@role_required("super_admin", "admin")
def billing():

    if request.method == "POST":

        if session.get("role") != "admin":
            return "Access Denied", 403

        job_id = request.form.get("job_id", "").strip()
        patient_name = request.form.get("patient_name", "").strip()
        amount = request.form.get("amount", "").strip()
        bill_date = request.form.get("bill_date", "").strip()
        payment_method = request.form.get("payment_method", "").strip()
        payment_status = request.form.get("payment_status", "").strip()

        try:
            amount = float(amount)
        except (ValueError, TypeError):
            amount = -1

        if (
            job_id.isdigit()
            and patient_name
            and amount >= 0
            and bill_date
            and payment_method
            and payment_status in ["Paid", "Pending"]
        ):

            conn = get_db()

            try:

                conn.execute("""
                    INSERT INTO bills
                    (
                        job_id,
                        patient_name,
                        amount,
                        bill_date,
                        payment_method,
                        payment_status
                    )
                    VALUES (?, ?, ?, ?, ?, ?)
                """, (
                    int(job_id),
                    patient_name,
                    amount,
                    bill_date,
                    payment_method,
                    payment_status
                ))

                conn.commit()

            except Error:
                conn.rollback()
                return "Unable to add billing record."

            finally:
                conn.close()

        return redirect("/billing")

    search_query = request.args.get("q", "").strip()

    conn = get_db()

    try:

        if search_query:

            bill_list = conn.execute("""
                SELECT * FROM bills
                WHERE CAST(job_id AS TEXT) ILIKE ?
                OR patient_name ILIKE ?
                OR payment_method ILIKE ?
                OR payment_status ILIKE ?
                ORDER BY id DESC
            """, (
                f"%{search_query}%",
                f"%{search_query}%",
                f"%{search_query}%",
                f"%{search_query}%"
            )).fetchall()

        else:

            bill_list = conn.execute("""
                SELECT * FROM bills
                ORDER BY id DESC
            """).fetchall()

        total_bills = conn.execute("""
            SELECT COUNT(*) FROM bills
        """).fetchone()[0]

        total_revenue = conn.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM bills
            WHERE payment_status = 'Paid'
        """).fetchone()[0]

        pending_amount = conn.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM bills
            WHERE payment_status = 'Pending'
        """).fetchone()[0]

        paid_count = conn.execute("""
            SELECT COUNT(*) FROM bills
            WHERE payment_status = 'Paid'
        """).fetchone()[0]

        pending_count = conn.execute("""
            SELECT COUNT(*) FROM bills
            WHERE payment_status = 'Pending'
        """).fetchone()[0]

        monthly_rows = conn.execute("""
            SELECT
                TO_CHAR(
                    DATE_TRUNC('month', bill_date::date),
                    'Mon YYYY'
                ),
                COALESCE(SUM(amount), 0)
            FROM bills
            WHERE payment_status = 'Paid'
            GROUP BY DATE_TRUNC('month', bill_date::date)
            ORDER BY DATE_TRUNC('month', bill_date::date)
        """).fetchall()

        monthly_labels = [row[0] for row in monthly_rows]
        monthly_revenue = [
            float(row[1]) for row in monthly_rows
        ]

        method_rows = conn.execute("""
            SELECT payment_method, COUNT(*)
            FROM bills
            GROUP BY payment_method
            ORDER BY payment_method
        """).fetchall()

        method_labels = [row[0] for row in method_rows]
        method_counts = [row[1] for row in method_rows]

    finally:
        conn.close()

    return render_template(
        "billing.html",
        bills=bill_list,
        search_query=search_query,
        total_bills=total_bills,
        total_revenue=float(total_revenue),
        pending_amount=float(pending_amount),
        paid_count=paid_count,
        pending_count=pending_count,
        monthly_labels=monthly_labels,
        monthly_revenue=monthly_revenue,
        method_labels=method_labels,
        method_counts=method_counts
    )


# ==========================================
# EDIT BILL - ADMIN ONLY
# ==========================================

@app.route("/edit_bill/<int:id>", methods=["GET", "POST"])
@login_required
@role_required("admin")
def edit_bill(id):

    conn = get_db()

    try:

        if request.method == "POST":

            job_id = request.form.get("job_id", "").strip()
            patient_name = request.form.get("patient_name", "").strip()
            amount = request.form.get("amount", "").strip()
            bill_date = request.form.get("bill_date", "").strip()
            payment_method = request.form.get("payment_method", "").strip()
            payment_status = request.form.get("payment_status", "").strip()

            try:
                amount = float(amount)
            except (ValueError, TypeError):
                amount = -1

            if (
                job_id.isdigit()
                and patient_name
                and amount >= 0
                and bill_date
                and payment_method
                and payment_status in ["Paid", "Pending"]
            ):

                conn.execute("""
                    UPDATE bills
                    SET job_id = ?,
                        patient_name = ?,
                        amount = ?,
                        bill_date = ?,
                        payment_method = ?,
                        payment_status = ?
                    WHERE id = ?
                """, (
                    int(job_id),
                    patient_name,
                    amount,
                    bill_date,
                    payment_method,
                    payment_status,
                    id
                ))

                conn.commit()

            return redirect("/billing")

        bill = conn.execute("""
            SELECT * FROM bills
            WHERE id = ?
        """, (id,)).fetchone()

    finally:
        conn.close()

    if bill is None:
        return redirect("/billing")

    return render_template(
        "edit_bill.html",
        bill=bill
    )


# ==========================================
# DELETE BILL - ADMIN ONLY
# ==========================================

@app.route("/delete_bill/<int:id>", methods=["POST"])
@login_required
@role_required("admin")
def delete_bill(id):

    conn = get_db()

    try:

        conn.execute("""
            DELETE FROM bills
            WHERE id = ?
        """, (id,))

        conn.commit()

    except Error:
        conn.rollback()
        return "Unable to delete bill."

    finally:
        conn.close()

    return redirect("/billing")


# ==========================================
# REPORTS - SUPER ADMIN VIEW ONLY
# ==========================================

@app.route("/reports")
@login_required
@role_required("super_admin")
def reports():

    conn = get_db()

    try:

        total_jobs = conn.execute(
            "SELECT COUNT(*) FROM jobs"
        ).fetchone()[0]

        total_productions = conn.execute(
            "SELECT COUNT(*) FROM productions"
        ).fetchone()[0]

        total_bills = conn.execute(
            "SELECT COUNT(*) FROM bills"
        ).fetchone()[0]

        total_revenue = conn.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM bills
            WHERE payment_status = 'Paid'
        """).fetchone()[0]

        pending_amount = conn.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM bills
            WHERE payment_status = 'Pending'
        """).fetchone()[0]

        job_status = conn.execute("""
            SELECT status, COUNT(*)
            FROM jobs
            GROUP BY status
        """).fetchall()

        production_stages = conn.execute("""
            SELECT stage, COUNT(*)
            FROM productions
            GROUP BY stage
        """).fetchall()

    finally:
        conn.close()

    return render_template(
        "reports.html",
        total_jobs=total_jobs,
        total_productions=total_productions,
        total_bills=total_bills,
        total_revenue=float(total_revenue),
        pending_amount=float(pending_amount),
        job_status=job_status,
        production_stages=production_stages
    )


# ==========================================
# SETTINGS - SUPER ADMIN ONLY
# ==========================================

@app.route("/settings", methods=["GET", "POST"])
@login_required
@role_required("super_admin")
def settings():

    conn = get_db()

    if request.method == "POST":

        clinic_name = request.form.get("clinic_name", "").strip()
        phone = request.form.get("phone", "").strip()
        email = request.form.get("email", "").strip()
        address = request.form.get("address", "").strip()

        settings_data = [
            ("clinic_name", clinic_name),
            ("phone", phone),
            ("email", email),
            ("address", address)
        ]

        try:

            conn.executemany("""
                INSERT INTO settings (setting_name, setting_value)
                VALUES (?, ?)
                ON CONFLICT (setting_name)
                DO UPDATE SET setting_value = EXCLUDED.setting_value
            """, settings_data)

            conn.commit()

        except Error as e:
            conn.rollback()
            print("Settings Save Error:", e)

        finally:
            conn.close()

        return redirect("/settings?saved=1")

    try:

        settings_rows = conn.execute("""
            SELECT setting_name, setting_value
            FROM settings
        """).fetchall()

    finally:
        conn.close()

    settings_data = dict(settings_rows)

    return render_template(
        "settings.html",
        settings=settings_data,
        saved=request.args.get("saved") == "1"
    )


# ==========================================
# ADMIN PROFILE
# ==========================================

@app.route("/admin_profile")
@login_required
@role_required("admin")
def admin_profile():

    conn = get_db()

    try:

        admin = conn.execute("""
            SELECT username, email, role
            FROM users
            WHERE id = ?
        """, (session["user_id"],)).fetchone()

    finally:
        conn.close()

    if not admin:
        return "Admin account not found", 404

    return render_template(
        "admin_profile.html",
        admin=admin
    )


# ==========================================
# INITIALIZE DATABASE
# ==========================================

init_db()


# ==========================================
# RUN APPLICATION
# ==========================================

if __name__ == "__main__":
    app.run(debug=False)
