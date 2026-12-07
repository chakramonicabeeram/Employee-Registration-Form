
import os
from dotenv import load_dotenv
import re
import uuid
from io import BytesIO
from datetime import date, datetime

import mysql.connector
from mysql.connector import IntegrityError
from flask import (
    Flask, render_template, request, redirect,
    url_for, session, flash, send_file, make_response
)
from flask_bcrypt import Bcrypt
from werkzeug.utils import secure_filename
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from itsdangerous import URLSafeTimedSerializer, BadSignature, SignatureExpired

load_dotenv()

# --------------------------------------------------
# FLASK CONFIGURATION
# --------------------------------------------------

app = Flask(__name__)
load_dotenv(os.path.join(os.path.dirname(__file__), ".env"))

app.secret_key = os.environ.get("FLASK_SECRET_KEY")
if not app.secret_key:
    raise RuntimeError("FLASK_SECRET_KEY is not configured.")

app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024

# --------------------------------------------------
# FORGOT PASSWORD TOKEN FUNCTIONS
# --------------------------------------------------

def generate_reset_token(email, password_hash):
    serializer = URLSafeTimedSerializer(app.secret_key)
    return serializer.dumps(
        {"email": email, "password_hash": password_hash},
        salt="password-reset-salt"
    )


def verify_reset_token(token):
    serializer = URLSafeTimedSerializer(app.secret_key)
    try:
        data = serializer.loads(
            token,
            salt="password-reset-salt",
            max_age=1800
        )
        if not isinstance(data, dict):
            return None
        if "email" not in data or "password_hash" not in data:
            return None
        return data
    except (BadSignature, SignatureExpired):
        return None


# --------------------------------------------------
# EMAIL CONFIGURATION
# --------------------------------------------------

app.config["MAIL_SERVER"] = "smtp.gmail.com"
app.config["MAIL_PORT"] = 587
app.config["MAIL_USE_TLS"] = True
app.config["MAIL_USERNAME"] = os.getenv("MAIL_USERNAME")
app.config["MAIL_PASSWORD"] = os.getenv("MAIL_PASSWORD")
app.config["MAIL_DEFAULT_SENDER"] = os.getenv("MAIL_DEFAULT_SENDER")

bcrypt = Bcrypt(app)

# --------------------------------------------------
# EMAIL SENDING FUNCTION
# --------------------------------------------------

from flask_backend.smtp import send_email

# --------------------------------------------------
# DATABASE CONFIGURATION
# --------------------------------------------------

def get_db_connection():
    import certifi
    return mysql.connector.connect(
        host=os.getenv("TIDB_HOST"),
        port=int(os.getenv("TIDB_PORT", "4000")),
        user=os.getenv("TIDB_USER"),
        password=os.getenv("TIDB_PASSWORD"),
        database=os.getenv("TIDB_DATABASE"),
        ssl_ca=certifi.where(),
        ssl_verify_cert=True,
        ssl_verify_identity=True
    )


# --------------------------------------------------
# FILE UPLOAD CONFIGURATION
# --------------------------------------------------

UPLOAD_FOLDER = os.path.join(app.root_path, "static", "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

PHOTO_EXTENSIONS = {"jpg", "jpeg", "png"}
RESUME_EXTENSIONS = {"pdf", "doc", "docx"}

DEPARTMENTS = {
    "Human Resources", "Information Technology", "Finance",
    "Marketing", "Sales", "Operations"
}

EMPLOYMENT_TYPES = {"Full-time", "Part-time", "Internship", "Contract"}

QUALIFICATIONS = {
    "High School", "Diploma", "Bachelor's Degree",
    "Master's Degree", "PhD", "Other"
}


# --------------------------------------------------
# FORGOT PASSWORD ROUTE
# --------------------------------------------------

@app.route("/forgot_password", methods=["GET", "POST"])
def forgot_password():
    if request.method == "POST":
        email = (request.form.get("email") or "").strip()

        if email:
            connection = None
            cursor = None
            try:
                connection = get_db_connection()
                cursor = connection.cursor()
                cursor.execute(
                    """
                    SELECT email, password_hash
                    FROM users
                    WHERE email = %s
                    """,
                    (email,)
                )
                user = cursor.fetchone()

                if user:
                    token = generate_reset_token(user[0], user[1])
                    base_url = request.url_root.rstrip("/")
                    reset_link = f"{base_url}/reset_password/{token}"

                    email_subject = "Password Reset Request"
                    email_body = f"""
Hello,

We received a request to reset your Employee Management System password.

Click the link below to reset your password:

{reset_link}

This link is valid for 30 minutes.

If you did not request this password reset, please ignore this email.

Thank you,
Apical Soft Solutions
"""
                    try:
                        if not send_email(user[0], email_subject, email_body):
                            app.logger.error("Unable to send password reset email.")
                    except Exception:
                        app.logger.exception("Password reset email sending failed.")

            except mysql.connector.Error:
                app.logger.exception("Forgot password database error.")
            finally:
                if cursor:
                    cursor.close()
                if connection and connection.is_connected():
                    connection.close()

        flash(
            "If your email address is registered, "
            "you will receive a password reset link."
        )
        return redirect(url_for("forgot_password"))

    return render_template("forgot_password.html")


# --------------------------------------------------
# LOGIN CHECKS
# --------------------------------------------------

def logged_in():
    return "user_id" in session


def is_admin():
    return logged_in() and session.get("user_role") == "admin"


def is_employee():
    return logged_in() and session.get("user_role") == "employee"


# --------------------------------------------------
# FILE FUNCTIONS
# --------------------------------------------------

def allowed_file(filename, allowed_extensions):
    return (
        "." in filename
        and filename.rsplit(".", 1)[1].lower() in allowed_extensions
    )


def save_upload(file_storage, allowed_extensions, prefix):
    original_name = secure_filename(file_storage.filename or "")
    if not original_name:
        raise ValueError("Please select a file.")
    if not allowed_file(original_name, allowed_extensions):
        raise ValueError("Invalid file type.")

    file_storage.stream.seek(0, os.SEEK_END)
    file_size = file_storage.stream.tell()
    file_storage.stream.seek(0)

    limit = 2 * 1024 * 1024 if prefix == "photo" else 5 * 1024 * 1024
    if file_size > limit:
        if prefix == "photo":
            raise ValueError("Profile photograph must be 2 MB or smaller.")
        raise ValueError("Resume must be 5 MB or smaller.")

    extension = original_name.rsplit(".", 1)[1].lower()
    saved_name = f"{prefix}_{uuid.uuid4().hex}.{extension}"
    file_path = os.path.join(UPLOAD_FOLDER, saved_name)
    file_storage.save(file_path)
    return saved_name


def remove_saved_files(filenames):
    for filename in filenames:
        if not filename:
            continue
        safe_name = os.path.basename(filename)
        file_path = os.path.join(UPLOAD_FOLDER, safe_name)
        if os.path.isfile(file_path):
            try:
                os.remove(file_path)
            except OSError:
                app.logger.exception("Unable to remove uploaded file.")


# --------------------------------------------------
# FORM ERROR HANDLING
# --------------------------------------------------

def form_error(
    message,
    template="add_employee.html",
    form_data=None,
    employee=None
):
    flash(message)
    if form_data is None:
        form_data = request.form.to_dict()

    if template == "edit_employee.html":
        return render_template(
            template,
            today=date.today().isoformat(),
            form_data=form_data,
            employee=employee
        )

    return render_template(
        template,
        today=date.today().isoformat(),
        form_data=form_data
    )


# --------------------------------------------------
# EMPLOYEE FORM VALIDATION
# --------------------------------------------------

def validate_employee_form(form):
    data = {}

    first_name = (form.get("first_name") or "").strip()
    if not re.fullmatch(r"[A-Za-z ]{1,50}", first_name):
        return None, (
            "First Name is required and must contain "
            "letters only (maximum 50 characters)."
        )
    data["first_name"] = first_name

    last_name = (form.get("last_name") or "").strip()
    if not re.fullmatch(r"[A-Za-z ]{1,50}", last_name):
        return None, (
            "Last Name is required and must contain "
            "letters only (maximum 50 characters)."
        )
    data["last_name"] = last_name

    try:
        dob = datetime.strptime(
            (form.get("dob") or "").strip(), "%Y-%m-%d"
        ).date()
        if dob >= date.today():
            return None, "Date of Birth must be before today."
    except ValueError:
        return None, "Please enter a valid Date of Birth."
    data["dob"] = dob

    gender = (form.get("gender") or "").strip()
    if gender not in {"Male", "Female", "Other"}:
        return None, "Please select a valid Gender."
    data["gender"] = gender

    email = (form.get("email") or "").strip()
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        return None, "Please enter a valid email address."
    data["email"] = email

    mobile = (form.get("mobile") or "").strip()
    if not re.fullmatch(r"[0-9]{10}", mobile):
        return None, "Mobile Number must contain exactly 10 digits."
    data["mobile"] = mobile

    department = (form.get("department") or "").strip()
    if department not in DEPARTMENTS:
        return None, "Please select a valid Department."
    data["department"] = department

    designation = (form.get("designation") or "").strip()
    if not 2 <= len(designation) <= 50:
        return None, "Designation must contain 2 to 50 characters."
    data["designation"] = designation

    try:
        joining_date = datetime.strptime(
            (form.get("joining_date") or "").strip(), "%Y-%m-%d"
        ).date()
        if joining_date > date.today():
            return None, "Date of Joining cannot be in the future."
        if joining_date < dob:
            return None, (
                "Date of Joining cannot be earlier than Date of Birth."
            )
    except ValueError:
        return None, "Please enter a valid Date of Joining."
    data["joining_date"] = joining_date

    employment_type = (form.get("employment_type") or "").strip()
    if employment_type not in EMPLOYMENT_TYPES:
        return None, "Please select a valid Employment Type."
    data["employment_type"] = employment_type

    try:
        salary = float((form.get("salary") or "").strip())
        if not 0 < salary <= 99999999.99:
            return None, "Please enter a valid Annual Salary."
    except ValueError:
        return None, "Annual Salary must be a valid number."
    data["salary"] = salary

    qualification = (form.get("qualification") or "").strip()
    if qualification not in QUALIFICATIONS:
        return None, "Please select a valid Highest Qualification."
    data["qualification"] = qualification

    college = (form.get("college") or "").strip()
    if not 2 <= len(college) <= 100:
        return None, "College Name must contain 2 to 100 characters."
    data["college"] = college

    try:
        graduation_year = int(
            (form.get("graduation_year") or "").strip()
        )
        if not 1950 <= graduation_year <= date.today().year:
            return None, "Please enter a valid Graduation Year."
    except ValueError:
        return None, "Graduation Year must be a valid year."
    data["graduation_year"] = graduation_year

    skills = (form.get("skills") or "").strip()
    if not skills or len(skills) > 500:
        return None, "Technical Skills are required (maximum 500 characters)."
    data["skills"] = skills

    try:
        experience = float((form.get("experience") or "").strip())
        if not 0 <= experience <= 50:
            return None, "Years of Experience must be between 0 and 50."
    except ValueError:
        return None, "Years of Experience must be a valid number."
    data["experience"] = experience

    house_number = (form.get("house_number") or "").strip()
    if not house_number or len(house_number) > 30:
        return None, "House Number is required (maximum 30 characters)."
    data["house_number"] = house_number

    street = (form.get("street") or "").strip()
    if not 2 <= len(street) <= 100:
        return None, "Street must contain 2 to 100 characters."
    data["street"] = street

    city = (form.get("city") or "").strip()
    if not re.fullmatch(r"[A-Za-z ]{2,50}", city):
        return None, "City must contain 2 to 50 letters."
    data["city"] = city

    state = (form.get("state") or "").strip()
    if not re.fullmatch(r"[A-Za-z ]{2,50}", state):
        return None, "State must contain 2 to 50 letters."
    data["state"] = state

    pincode = (form.get("pincode") or "").strip()
    if not re.fullmatch(r"[0-9]{6}", pincode):
        return None, "PIN Code must contain exactly 6 digits."
    data["pincode"] = pincode

    emergency_contact = (form.get("emergency_contact") or "").strip()
    if not re.fullmatch(r"[0-9]{10}", emergency_contact):
        return None, (
            "Emergency Contact Number must contain exactly 10 digits."
        )
    data["emergency_contact"] = emergency_contact

    return data, None

@app.route("/create_cookie")
def create_cookie():
    response = make_response("Cookie created successfully!")
    response.set_cookie("username", "Monica", max_age=3600)
    return response

@app.route("/read_cookie")
def read_cookie():
    username = request.cookies.get("username")
    return f"Cookie value is: {username}"

@app.route("/delete_cookie")
def delete_cookie():
    response = make_response("Cookie deleted successfully!")
    response.delete_cookie("username")
    return response

@app.route("/set_theme/<theme>")
def set_theme(theme):
    if theme not in ["light", "dark"]:
        return "Invalid theme"

    response = make_response(redirect(url_for("home")))
    response.set_cookie("theme", theme, max_age=31536000)
    return response

@app.route("/get_theme")
def get_theme():
    theme = request.cookies.get("theme", "light")
    return f"Your saved theme is: {theme}"
# --------------------------------------------------
# HOME / LOGIN
# --------------------------------------------------

@app.route("/")
def index():
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        email = (request.form.get("email") or "").strip()
        password = request.form.get("password") or ""
        connection = None
        cursor = None

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                """
                SELECT id, full_name, email, password_hash, role
                FROM users
                WHERE email = %s
                """,
                (email,)
            )
            user = cursor.fetchone()

            if user and bcrypt.check_password_hash(user[3], password):
                role = (user[4] or "employee").lower()
                if role not in {"admin", "employee"}:
                    flash("This account has an invalid role.")
                    return redirect(url_for("login"))

                session.clear()
                session["user_id"] = user[0]
                session["user_name"] = user[1]
                session["user_email"] = user[2]
                session["user_role"] = role
                return redirect(url_for("home"))

            flash("Invalid email address or password.")

        except mysql.connector.Error:
            app.logger.exception("Login database error.")
            flash("Unable to log in. Please check the database connection.")
        finally:
            if cursor:
                cursor.close()
            if connection and connection.is_connected():
                connection.close()

        return redirect(url_for("login"))

    theme = request.cookies.get("theme", "light")
    return render_template("login.html", theme=theme)

# --------------------------------------------------
# ACCOUNT REGISTRATION
# --------------------------------------------------

@app.route("/register", methods=["GET", "POST"])
def register():
    if request.method == "POST":
        full_name = (request.form.get("full_name") or "").strip()
        username = (request.form.get("username") or "").strip()
        email = (request.form.get("email") or "").strip()
        password = request.form.get("password") or ""
        confirm_password = request.form.get("confirm_password") or ""

        if not all([full_name, username, email, password, confirm_password]):
            flash("Please fill in all required fields.")
            return redirect(url_for("register"))

        if len(password) < 8:
            flash("Password must contain at least 8 characters.")
            return redirect(url_for("register"))

        if not re.search(r"[A-Z]", password):
            flash("Password must contain at least one uppercase letter.")
            return redirect(url_for("register"))

        if password != confirm_password:
            flash("Passwords do not match.")
            return redirect(url_for("register"))

        if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
            flash("Please enter a valid email address.")
            return redirect(url_for("register"))

        connection = None
        cursor = None
        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                """
                SELECT id
                FROM users
                WHERE email = %s OR username = %s
                """,
                (email, username)
            )
            if cursor.fetchone():
                flash("Email or username already registered.")
                return redirect(url_for("register"))

            hashed_password = bcrypt.generate_password_hash(
                password
            ).decode("utf-8")

            # Public registrations are always assigned the employee role.
            cursor.execute(
                """
                INSERT INTO users
                (full_name, username, email, password_hash, role)
                VALUES (%s, %s, %s, %s, 'employee')
                """,
                (full_name, username, email, hashed_password)
            )
            connection.commit()

            email_subject = "Employee Registration Successful"
            email_body = f"""
Hello {full_name},

Your account has been successfully created in the Employee Management System.

Your registration details:
Name: {full_name}
Username: {username}
Email: {email}

You can now log in to the Employee Management System.

Thank you,
Apical Soft Solutions
"""
            try:
                send_email(email, email_subject, email_body)
            except Exception:
                app.logger.exception(
                    "Account created, but confirmation email could not be sent."
                )

            flash("Account created successfully. Please log in.")
            return redirect(url_for("login"))

        except IntegrityError:
            if connection:
                connection.rollback()
            flash("Email or username already registered.")
        except mysql.connector.Error:
            if connection:
                connection.rollback()
            app.logger.exception("Registration database error.")
            flash("Unable to create account. Please check the database.")
        finally:
            if cursor:
                cursor.close()
            if connection and connection.is_connected():
                connection.close()

        return redirect(url_for("register"))

    return render_template("register.html")


# --------------------------------------------------
# HOME ROUTE
# --------------------------------------------------

@app.route("/home")
def home():
    if not logged_in():
        return redirect(url_for("login"))
    if is_admin():
        return redirect(url_for("admin_dashboard"))
    if is_employee():
        return redirect(url_for("employee_dashboard"))
    session.clear()
    return redirect(url_for("login"))


# --------------------------------------------------
# EMPLOYEE DASHBOARD
# --------------------------------------------------

@app.route("/employee_dashboard")
def employee_dashboard():
    if not is_employee():
        flash("Employee access is required.")
        return redirect(url_for("home"))

    connection = None
    cursor = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT * FROM employees WHERE user_id = %s",
            (session["user_id"],)
        )
        employee = cursor.fetchone()
        return render_template(
            "employee_dashboard.html",
            employee=employee,
            user_name=session.get("user_name")
        )
    except mysql.connector.Error:
        app.logger.exception("Unable to load Employee Dashboard.")
        flash("Unable to load your employee details.")
        return render_template(
            "employee_dashboard.html",
            employee=None,
            user_name=session.get("user_name")
        )
    finally:
        if cursor:
            cursor.close()
        if connection and connection.is_connected():
            connection.close()



# --------------------------------------------------
# ADMIN DASHBOARD
# --------------------------------------------------

@app.route("/admin")
def admin_dashboard():
    if not is_admin():
        flash("Admin access is required.")
        return redirect(url_for("home"))

    search = (request.args.get("search") or "").strip()
    connection = None
    cursor = None

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)

        # Fetch employee records
        if search:
            like = f"%{search}%"

            cursor.execute(
                """
                SELECT *
                FROM employees
                WHERE employee_id LIKE %s
                   OR first_name LIKE %s
                   OR last_name LIKE %s
                   OR CONCAT(first_name, ' ', last_name) LIKE %s
                   OR department LIKE %s
                ORDER BY id ASC
                """,
                (like, like, like, like, like)
            )
        else:
            cursor.execute(
                "SELECT * FROM employees ORDER BY id ASC"
            )

        employees = cursor.fetchall()

        # Fetch Contact Us tickets, including their current status
        cursor.execute(
            """
            SELECT
                id,
                employee_name,
                employee_email,
                subject,
                message,
                COALESCE(status, 'Open') AS status,
                created_at
            FROM employee_issues
            ORDER BY created_at DESC
            """
        )

        issues = cursor.fetchall()

        return render_template(
            "home.html",
            employees=employees,
            issues=issues,
            user_name=session.get("user_name"),
            theme=request.cookies.get("theme", "light"),
            search=search
        )

    except mysql.connector.Error:
        app.logger.exception(
            "Unable to load Admin Dashboard."
        )

        flash("Unable to load Admin Dashboard records.")

        return render_template(
            "home.html",
            employees=[],
            issues=[],
            user_name=session.get("user_name"),
            theme=request.cookies.get("theme", "light"),
            search=search
        )

    finally:
        if cursor:
            cursor.close()

        if connection and connection.is_connected():
            connection.close()
# --------------------------------------------------
# UPDATE EMPLOYEE ISSUE STATUS - ADMIN ONLY
# --------------------------------------------------

@app.route("/update_issue_status/<int:issue_id>", methods=["POST"])
def update_issue_status(issue_id):
    if not is_admin():
        flash("Only Admins can update issue statuses.")
        return redirect(url_for("login"))

    new_status = (request.form.get("status") or "").strip()

    allowed_statuses = {"Open", "In Progress", "Resolved"}

    if new_status not in allowed_statuses:
        flash("Please select a valid issue status.")
        return redirect(url_for("admin_dashboard"))

    connection = None
    cursor = None

    try:
        connection = get_db_connection()
        cursor = connection.cursor()

        cursor.execute(
            "SELECT id FROM employee_issues WHERE id = %s",
            (issue_id,)
        )

        if not cursor.fetchone():
            flash("Issue not found.")
            return redirect(url_for("admin_dashboard"))

        cursor.execute(
            """
            UPDATE employee_issues
            SET status = %s
            WHERE id = %s
            """,
            (new_status, issue_id)
        )

        connection.commit()
        flash("Issue status updated successfully.")

    except mysql.connector.Error:
        if connection:
            connection.rollback()

        app.logger.exception("Unable to update issue status.")
        flash("Unable to update issue status. Please try again.")

    finally:
        if cursor:
            cursor.close()

        if connection and connection.is_connected():
            connection.close()

    return redirect(url_for("admin_dashboard"))

# --------------------------------------------------
# EMPLOYEE'S OWN PROFILE
# --------------------------------------------------

@app.route("/my_profile")
def my_profile():
    if not is_employee():
        flash("Employee access is required.")
        return redirect(url_for("home"))

    connection = None
    cursor = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT * FROM employees WHERE user_id = %s",
            (session["user_id"],)
        )
        employee = cursor.fetchone()

        if not employee:
            flash("Please complete your employee registration form.")
            return redirect(url_for("add_employee"))

        return render_template(
            "employee_profile.html",
            employee=employee,
            user_name=session.get("user_name"),
            is_admin=False
        )
    except mysql.connector.Error:
        app.logger.exception("Unable to load employee profile.")
        flash("Unable to load your profile.")
        return redirect(url_for("login"))
    finally:
        if cursor:
            cursor.close()
        if connection and connection.is_connected():
            connection.close()


# --------------------------------------------------
# INDIVIDUAL EMPLOYEE PROFILE
# Supports both endpoint names for template compatibility.
# --------------------------------------------------

@app.route(
    "/employee_profile/<int:employee_id>",
    endpoint="view_employee_profile"
)
@app.route(
    "/employee_profile/<int:employee_id>",
    endpoint="employee_profile"
)
def view_employee_profile(employee_id):
    if not logged_in():
        return redirect(url_for("login"))

    connection = None
    cursor = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)

        if is_admin():
            cursor.execute(
                "SELECT * FROM employees WHERE id = %s",
                (employee_id,)
            )
        elif is_employee():
            cursor.execute(
                """
                SELECT *
                FROM employees
                WHERE id = %s AND user_id = %s
                """,
                (employee_id, session["user_id"])
            )
        else:
            flash("You do not have permission to view this profile.")
            return redirect(url_for("login"))

        employee = cursor.fetchone()
        if not employee:
            flash("Employee record not found or access denied.")
            return redirect(url_for("home"))

        return render_template(
            "employee_profile.html",
            employee=employee,
            user_name=session.get("user_name"),
            is_admin=is_admin()
        )
    except mysql.connector.Error:
        app.logger.exception("Unable to load employee profile.")
        flash("Unable to load the employee profile.")
        return redirect(url_for("home"))
    finally:
        if cursor:
            cursor.close()
        if connection and connection.is_connected():
            connection.close()


# --------------------------------------------------
# ADD EMPLOYEE
# --------------------------------------------------

@app.route("/add_employee", methods=["GET", "POST"])
def add_employee():
    if not logged_in():
        return redirect(url_for("login"))
    if not (is_admin() or is_employee()):
        return redirect(url_for("login"))

    if is_employee():
        connection = None
        cursor = None
        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "SELECT id FROM employees WHERE user_id = %s",
                (session["user_id"],)
            )
            if cursor.fetchone():
                return redirect(url_for("my_profile"))
        finally:
            if cursor:
                cursor.close()
            if connection and connection.is_connected():
                connection.close()

    if request.method == "POST":
        connection = None
        cursor = None
        saved_files = []

        data, error = validate_employee_form(request.form)
        if error:
            return form_error(error)

        photo = request.files.get("profile_picture")
        resume = request.files.get("resume")
        if not photo or not photo.filename:
            return form_error("Please upload a profile photograph.")
        if not resume or not resume.filename:
            return form_error("Please upload your resume.")

        try:
            photo_name = save_upload(photo, PHOTO_EXTENSIONS, "photo")
            saved_files.append(photo_name)
            resume_name = save_upload(resume, RESUME_EXTENSIONS, "resume")
            saved_files.append(resume_name)

            connection = get_db_connection()
            cursor = connection.cursor()

            temporary_id = "TMP" + uuid.uuid4().hex[:10]
            columns = [
                "employee_id", "user_id", "first_name", "last_name",
                "dob", "gender", "email", "mobile", "department",
                "designation", "joining_date", "employment_type", "salary",
                "qualification", "college", "graduation_year", "skills",
                "experience", "house_number", "street", "city", "state",
                "pincode", "emergency_contact", "profile_picture", "resume"
            ]
            linked_user_id = session["user_id"] if is_employee() else None
            values = [
                temporary_id, linked_user_id, data["first_name"],
                data["last_name"], data["dob"], data["gender"],
                data["email"], data["mobile"], data["department"],
                data["designation"], data["joining_date"],
                data["employment_type"], data["salary"],
                data["qualification"], data["college"],
                data["graduation_year"], data["skills"],
                data["experience"], data["house_number"], data["street"],
                data["city"], data["state"], data["pincode"],
                data["emergency_contact"], photo_name, resume_name
            ]
            placeholders = ", ".join(["%s"] * len(values))
            cursor.execute(
                f"""
                INSERT INTO employees ({", ".join(columns)})
                VALUES ({placeholders})
                """,
                values
            )
            new_id = cursor.lastrowid
            cursor.execute(
                "UPDATE employees SET employee_id = %s WHERE id = %s",
                (f"EMP{new_id:04d}", new_id)
            )
            connection.commit()

            flash("Employee registered successfully!")
            if is_employee():
                return redirect(url_for("my_profile"))
            return redirect(url_for("admin_dashboard"))

        except IntegrityError:
            if connection:
                connection.rollback()
            remove_saved_files(saved_files)
            return form_error(
                "This email address or mobile number is already registered."
            )
        except (mysql.connector.Error, OSError, ValueError) as error:
            if connection:
                connection.rollback()
            remove_saved_files(saved_files)
            app.logger.exception("Employee registration error: %s", error)
            message = (
                str(error) if isinstance(error, ValueError)
                else "Unable to save employee details. Please check the database and uploaded files."
            )
            return form_error(message)
        finally:
            if cursor:
                cursor.close()
            if connection and connection.is_connected():
                connection.close()

    return render_template(
        "add_employee.html",
        today=date.today().isoformat(),
        form_data={}
    )


# --------------------------------------------------
# EDIT EMPLOYEE
# --------------------------------------------------

@app.route("/edit_employee/<int:employee_id>", methods=["GET", "POST"])
def edit_employee(employee_id):
    if not logged_in():
        return redirect(url_for("login"))
    if not (is_admin() or is_employee()):
        return redirect(url_for("login"))

    connection = None
    cursor = None
    saved_files = []

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)

        if is_admin():
            cursor.execute(
                "SELECT * FROM employees WHERE id = %s",
                (employee_id,)
            )
        else:
            cursor.execute(
                """
                SELECT *
                FROM employees
                WHERE id = %s AND user_id = %s
                """,
                (employee_id, session["user_id"])
            )

        employee = cursor.fetchone()
        if not employee:
            flash("Employee record not found or access denied.")
            return redirect(url_for("home"))

        if request.method == "GET":
            return render_template(
                "edit_employee.html",
                employee=employee,
                form_data=employee,
                today=date.today().isoformat()
            )

        data, error = validate_employee_form(request.form)
        if error:
            return form_error(
                error, "edit_employee.html",
                request.form.to_dict(), employee
            )

        cursor.execute(
            """
            SELECT id
            FROM employees
            WHERE (email = %s OR mobile = %s)
              AND id <> %s
            """,
            (data["email"], data["mobile"], employee_id)
        )
        if cursor.fetchone():
            return form_error(
                "That email address or mobile number is already used by another employee.",
                "edit_employee.html",
                request.form.to_dict(),
                employee
            )

        new_photo = employee.get("profile_picture")
        new_resume = employee.get("resume")
        photo = request.files.get("profile_picture")
        resume = request.files.get("resume")

        if photo and photo.filename:
            new_photo = save_upload(photo, PHOTO_EXTENSIONS, "photo")
            saved_files.append(new_photo)
        if resume and resume.filename:
            new_resume = save_upload(resume, RESUME_EXTENSIONS, "resume")
            saved_files.append(new_resume)

        cursor.execute(
            """
            UPDATE employees SET
                first_name = %s,
                last_name = %s,
                dob = %s,
                gender = %s,
                email = %s,
                mobile = %s,
                department = %s,
                designation = %s,
                joining_date = %s,
                employment_type = %s,
                salary = %s,
                qualification = %s,
                college = %s,
                graduation_year = %s,
                skills = %s,
                experience = %s,
                house_number = %s,
                street = %s,
                city = %s,
                state = %s,
                pincode = %s,
                emergency_contact = %s,
                profile_picture = %s,
                resume = %s
            WHERE id = %s
            """,
            (
                data["first_name"], data["last_name"], data["dob"],
                data["gender"], data["email"], data["mobile"],
                data["department"], data["designation"],
                data["joining_date"], data["employment_type"],
                data["salary"], data["qualification"], data["college"],
                data["graduation_year"], data["skills"],
                data["experience"], data["house_number"], data["street"],
                data["city"], data["state"], data["pincode"],
                data["emergency_contact"], new_photo, new_resume,
                employee_id
            )
        )
        connection.commit()

        if photo and photo.filename:
            remove_saved_files([employee.get("profile_picture")])
        if resume and resume.filename:
            remove_saved_files([employee.get("resume")])

        flash("Employee details updated successfully.")
        if is_employee():
            return redirect(url_for("my_profile"))
        return redirect(url_for("admin_dashboard"))

    except IntegrityError:
        if connection:
            connection.rollback()
        remove_saved_files(saved_files)
        flash("Email address or mobile number is already registered.")
        return redirect(url_for("edit_employee", employee_id=employee_id))
    except (mysql.connector.Error, OSError, ValueError):
        if connection:
            connection.rollback()
        remove_saved_files(saved_files)
        app.logger.exception("Employee update error.")
        flash("Unable to update employee details.")
        return redirect(url_for("edit_employee", employee_id=employee_id))
    finally:
        if cursor:
            cursor.close()
        if connection and connection.is_connected():
            connection.close()


# --------------------------------------------------
# DELETE EMPLOYEE - ADMIN ONLY
# --------------------------------------------------

@app.route("/delete_employee/<int:employee_id>", methods=["POST"])
def delete_employee(employee_id):
    if not is_admin():
        flash("Only Admins can delete employee records.")
        return redirect(url_for("home"))

    connection = None
    cursor = None

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)

        # Get employee details and linked login account
        cursor.execute(
            """
            SELECT profile_picture, resume, user_id
            FROM employees
            WHERE id = %s
            """,
            (employee_id,)
        )
        employee = cursor.fetchone()

        if not employee:
            flash("Employee record not found.")
            return redirect(url_for("admin_dashboard"))

        user_id = employee.get("user_id")
        delete_user_account = False

        # Delete the linked account only if its role is employee
        if user_id is not None:
            cursor.execute(
                "SELECT role FROM users WHERE id = %s",
                (user_id,)
            )
            user = cursor.fetchone()

            if user and user.get("role") == "employee":
                delete_user_account = True

        # Delete employee profile
        cursor.execute(
            "DELETE FROM employees WHERE id = %s",
            (employee_id,)
        )

        # Delete linked employee login account
        if delete_user_account:
            cursor.execute(
                "DELETE FROM users WHERE id = %s",
                (user_id,)
            )

        # Commit both database changes together
        connection.commit()

        # Remove uploaded files only after successful database deletion
        remove_saved_files([
            employee.get("profile_picture"),
            employee.get("resume")
        ])

        if delete_user_account:
            flash("Employee record and linked login account permanently deleted.")
        else:
            flash("Employee record permanently deleted.")

    except mysql.connector.Error:
        if connection:
            connection.rollback()

        app.logger.exception("Employee delete error.")
        flash("Unable to delete employee record.")

    finally:
        if cursor:
            cursor.close()

        if connection and connection.is_connected():
            connection.close()

    return redirect(url_for("admin_dashboard"))


# --------------------------------------------------
# EXCEL EXPORT - ADMIN ONLY
# --------------------------------------------------

@app.route("/export_excel")
def export_excel():
    if not is_admin():
        flash("Only Admins can export employee records.")
        return redirect(url_for("home"))

    connection = None
    cursor = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            """
            SELECT
                employee_id, first_name, last_name, dob,
                gender, email, mobile, department, designation,
                joining_date, employment_type, salary,
                qualification, college, graduation_year,
                skills, experience, house_number, street,
                city, state, pincode, emergency_contact
            FROM employees
            ORDER BY id DESC
            """
        )
        employees = cursor.fetchall()
    except mysql.connector.Error:
        app.logger.exception("Excel export query failed.")
        flash("Unable to export employee records.")
        return redirect(url_for("admin_dashboard"))
    finally:
        if cursor:
            cursor.close()
        if connection and connection.is_connected():
            connection.close()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    headers = [
        "Employee ID", "First Name", "Last Name", "Date of Birth",
        "Gender", "Email", "Mobile", "Department", "Designation",
        "Date of Joining", "Employment Type", "Annual Salary",
        "Highest Qualification", "University / College",
        "Graduation Year", "Technical Skills", "Years of Experience",
        "House Number", "Street", "City", "State", "PIN Code",
        "Emergency Contact"
    ]
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1E40AF")

    keys = [
        "employee_id", "first_name", "last_name", "dob", "gender",
        "email", "mobile", "department", "designation", "joining_date",
        "employment_type", "salary", "qualification", "college",
        "graduation_year", "skills", "experience", "house_number",
        "street", "city", "state", "pincode", "emergency_contact"
    ]
    for employee in employees:
        row = []
        for key in keys:
            value = employee.get(key)
            if isinstance(value, (date, datetime)):
                value = value.isoformat()
            row.append(value)
        sheet.append(row)

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for column_cells in sheet.columns:
        max_length = max(
            len(str(cell.value or "")) for cell in column_cells
        )
        sheet.column_dimensions[
            column_cells[0].column_letter
        ].width = min(max_length + 2, 35)

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name="employee_records.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# --------------------------------------------------
# CONTACT US - EMPLOYEE CAN SEND ISSUES TO ADMIN
# --------------------------------------------------

@app.route("/contact_us", methods=["GET", "POST"])
def contact_us():
    if not is_employee():
        flash("Employee access is required.")
        return redirect(url_for("login"))

    if request.method == "POST":
        subject = (request.form.get("subject") or "").strip()
        message = (request.form.get("message") or "").strip()

        if not subject or not message:
            flash("Please fill in all fields.")
            return redirect(url_for("contact_us"))
        if len(subject) > 150 or len(message) > 3000:
            flash("Your subject or message is too long.")
            return redirect(url_for("contact_us"))

        employee_name = session.get("user_name", "Employee")
        employee_email = session.get("user_email", "")
        connection = None
        cursor = None
        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                """
                INSERT INTO employee_issues
                (employee_name, employee_email, subject, message)
                VALUES (%s, %s, %s, %s)
                """,
                (employee_name, employee_email, subject, message)
            )
            connection.commit()
        except mysql.connector.Error:
            if connection:
                connection.rollback()
            app.logger.exception("Unable to save employee issue.")
            flash("Unable to submit your issue. Please try again.")
            return redirect(url_for("contact_us"))
        finally:
            if cursor:
                cursor.close()
            if connection and connection.is_connected():
                connection.close()

        admin_email = os.getenv("MAIL_USERNAME")
        if admin_email:
            email_subject = f"Employee Issue: {subject}"
            email_body = f"""
Hello Admin,

An employee has submitted an issue through the Contact Us form.

Employee Name: {employee_name}
Employee Email: {employee_email}

Subject: {subject}

Issue Description:
{message}

Please review this issue.

Thank you,
Employee Management System
"""
            try:
                if not send_email(admin_email, email_subject, email_body):
                    app.logger.error(
                        "Issue saved, but admin notification email failed."
                    )
            except Exception:
                app.logger.exception(
                    "Issue saved, but admin notification email failed."
                )

        flash("Your issue has been submitted successfully.")
        return redirect(url_for("contact_us"))

    return render_template("contact_us.html")


# --------------------------------------------------
# RESET PASSWORD
# --------------------------------------------------

@app.route("/reset_password/<token>", methods=["GET", "POST"])
def reset_password(token):
    token_data = verify_reset_token(token)

    if not token_data:
        flash("This password reset link is invalid or has expired.")
        return redirect(url_for("login"))

    email = token_data["email"]
    original_password_hash = token_data["password_hash"]

    if request.method == "POST":
        password = request.form.get("password") or ""
        confirm_password = request.form.get("confirm_password") or ""

        if len(password) < 8:
            flash("Password must contain at least 8 characters.")
            return render_template("reset_password.html")

        if not re.search(r"[A-Z]", password):
            flash("Password must contain at least one uppercase letter.")
            return render_template("reset_password.html")

        if password != confirm_password:
            flash("Passwords do not match.")
            return render_template("reset_password.html")

        connection = None
        cursor = None

        try:
            connection = get_db_connection()
            cursor = connection.cursor()

            cursor.execute(
                "SELECT password_hash FROM users WHERE email = %s",
                (email,)
            )
            current_user = cursor.fetchone()

            if not current_user:
                flash("User account not found.")
                return redirect(url_for("login"))

            current_hash = current_user[0]

            # Diagnostic checks: these log only True or False.
            token_match = bcrypt.check_password_hash(
                original_password_hash, password
            )
            database_match = bcrypt.check_password_hash(
                current_hash, password
            )
            token_current = (current_hash == original_password_hash)

            app.logger.warning(
                "RESET DEBUG: token password match = %s", token_match
            )
            app.logger.warning(
                "RESET DEBUG: database password match = %s", database_match
            )
            app.logger.warning(
                "RESET DEBUG: token hash matches database hash = %s",
                token_current
            )

            # Reject the existing password.
            if token_match or database_match:
                flash(
                    "Your new password cannot be the same as your old password."
                )
                return render_template("reset_password.html")

            # Reject expired-in-state or previously used reset links.
            if not token_current:
                flash(
                    "This reset link is invalid or has already been used. "
                    "Please request a new link."
                )
                return redirect(url_for("login"))

            new_password_hash = bcrypt.generate_password_hash(
                password
            ).decode("utf-8")

            cursor.execute(
                """
                UPDATE users
                SET password_hash = %s
                WHERE email = %s
                """,
                (new_password_hash, email)
            )

            if cursor.rowcount != 1:
                connection.rollback()
                flash("Unable to update password. Please try again.")
                return render_template("reset_password.html")

            connection.commit()

            flash("Your password has been reset successfully. Please log in.")
            return redirect(url_for("login"))

        except (mysql.connector.Error, ValueError, TypeError):
            if connection:
                connection.rollback()

            app.logger.exception("Password reset failed.")
            flash("Unable to reset your password. Please try again.")
            return render_template("reset_password.html")

        finally:
            if cursor:
                cursor.close()

            if connection and connection.is_connected():
                connection.close()

    return render_template("reset_password.html")
# --------------------------------------------------
# LOGOUT
# --------------------------------------------------

@app.route("/logout")
def logout():
    session.clear()
    flash("You have been logged out.")
    return redirect(url_for("login"))


# --------------------------------------------------
# RUN APPLICATION
# --------------------------------------------------

if __name__ == "__main__":
    app.run(debug=True)
