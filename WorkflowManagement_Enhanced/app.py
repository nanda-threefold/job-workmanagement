from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    session,
    send_file,
    flash
)

import bcrypt
import re

from database import get_connection

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from io import BytesIO

from datetime import datetime, date, timedelta
from decimal import Decimal, InvalidOperation


app = Flask(__name__)

# Additive Job Workflow & Time Entry module (separate routes and tables).
from job_time_management import (jobtime_bp, ensure_tables as ensure_jobtime_tables, job_is_closed)
app.register_blueprint(jobtime_bp)

# Additive client document-request approval module.
from document_requests import docreq_bp
app.register_blueprint(docreq_bp)

app.secret_key = "change-this-secret-key-123456"

@app.template_filter("date_us")
def format_date_us(value):
    """Render date/datetime values as MM/DD/YYYY without a time component."""
    if value is None or value == "":
        return ""
    if isinstance(value, datetime):
        return value.strftime("%m/%d/%Y")
    if isinstance(value, date):
        return value.strftime("%m/%d/%Y")
    text_value = str(value).strip()
    if not text_value:
        return ""
    # Handle ISO date and timestamp strings returned by PostgreSQL.
    try:
        return datetime.fromisoformat(text_value.replace("Z", "+00:00")).strftime("%m/%d/%Y")
    except (TypeError, ValueError):
        pass
    try:
        return date.fromisoformat(text_value[:10]).strftime("%m/%d/%Y")
    except (TypeError, ValueError):
        return text_value



# Session expires after 30 minutes of inactivity
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(minutes=30)

# Refresh session while employee is active
app.config["SESSION_REFRESH_EACH_REQUEST"] = True

# Separate session cookie for Workflow Management
app.config["SESSION_COOKIE_NAME"] = "workflow_management_session"

# Security settings
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"


def ensure_job_date_columns():
    """Create Year End and Date of EL columns if they do not exist."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS year_end VARCHAR(30)")
        # Preserve existing date values while allowing year ranges such as 2024 - 2026.
        cursor.execute("""
            DO $$
            BEGIN
                IF EXISTS (
                    SELECT 1 FROM information_schema.columns
                    WHERE table_schema = current_schema()
                      AND table_name = 'jobs'
                      AND column_name = 'year_end'
                      AND data_type <> 'character varying'
                ) THEN
                    ALTER TABLE jobs ALTER COLUMN year_end TYPE VARCHAR(30)
                    USING CASE WHEN year_end IS NULL THEN NULL ELSE TO_CHAR(year_end, 'MM/DD/YYYY') END;
                END IF;
            END $$;
        """)
        cursor.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS date_of_el DATE")
        cursor.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS priority VARCHAR(20)")
        cursor.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS management_company VARCHAR(255)")
        cursor.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS order_reference VARCHAR(100)")
        cursor.execute("""
            UPDATE jobs SET priority = CASE LOWER(priority)
                WHEN 'critical' THEN '1' WHEN 'high' THEN '2'
                WHEN 'medium' THEN '3' WHEN 'low' THEN '4'
                ELSE priority END
            WHERE LOWER(COALESCE(priority,'')) IN ('critical','high','medium','low')
        """)
        conn.commit()
    finally:
        cursor.close()
        conn.close()



def parse_year_end(value):
    """Accept a US date or a year range (for example 2024 - 2026)."""
    if value is None:
        raise ValueError("Year End is required.")
    if isinstance(value, (datetime, date)):
        return value.strftime("%m/%d/%Y")
    text = str(value).strip()
    if not text:
        raise ValueError("Year End is required.")
    # A single calendar year or a range of years is valid.
    if re.fullmatch(r"(19|20)\d{2}(\s*[-–/]\s*((19|20)\d{2}))?", text):
        return re.sub(r"\s*[-–/]\s*", " - ", text)
    # US date is the preferred date entry format.
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).strftime("%m/%d/%Y")
        except ValueError:
            pass
    raise ValueError("Invalid Year End. Enter MM/DD/YYYY or a year range such as 2024 - 2026.")


def parse_job_date(value, field_name):
    """Convert form/Excel date values to a Python date."""
    if value is None or value == "":
        raise ValueError(f"{field_name} is required.")
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        raise ValueError(f"{field_name} is required.")
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Invalid {field_name}. Use MM/DD/YYYY.")



# ============================================================
# CONSTANTS
# ============================================================

STAGES = [
    "Admin",
    "Preparer",
    "Internal Review",
    "Manager Review",
    "Partner Review"
]


# ============================================================
# HELPER FUNCTIONS
# ============================================================

def ensure_notifications_table(cursor):
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS wm_notifications (
            notification_id BIGSERIAL PRIMARY KEY,
            recipient_user_id INTEGER NOT NULL,
            job_id VARCHAR(120),
            event_type VARCHAR(40) NOT NULL,
            title VARCHAR(200) NOT NULL,
            message TEXT NOT NULL,
            created_by INTEGER,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            read_at TIMESTAMP
        )
    """)
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_wm_notifications_user_unread ON wm_notifications(recipient_user_id, read_at, created_at DESC)")


def notify_job_participants(cursor, job_id, event_type, title, message, actor_id=None,
                            include_actor=False, extra_recipient_ids=None):
    """Notify current job participants and Admin/Partner users; optionally include actor and previous assignees."""
    ensure_notifications_table(cursor)
    cursor.execute("""
        SELECT preparer_id, internal_reviewer_id, manager_reviewer_id, partner_reviewer_id
        FROM jobs WHERE job_id = %s
    """, (job_id,))
    row = cursor.fetchone()
    recipients = {int(x) for x in row if x is not None} if row else set()
    cursor.execute("""
        SELECT DISTINCT u.user_id
        FROM users u
        LEFT JOIN user_roles ur ON ur.user_id=u.user_id
        WHERE u.active=TRUE AND (u.role IN ('ADMIN','PARTNER') OR ur.role IN ('ADMIN','PARTNER'))
    """)
    recipients.update(int(r[0]) for r in cursor.fetchall() if r[0] is not None)
    if extra_recipient_ids:
        recipients.update(int(x) for x in extra_recipient_ids if x is not None)
    if actor_id is not None and include_actor:
        recipients.add(int(actor_id))
    elif actor_id is not None:
        recipients.discard(int(actor_id))
    for recipient_id in recipients:
        cursor.execute("""
            INSERT INTO wm_notifications(recipient_user_id, job_id, event_type, title, message, created_by)
            VALUES (%s,%s,%s,%s,%s,%s)
        """, (recipient_id, job_id, event_type, title, message, actor_id))


def notify_stage_update(cursor, job_id, stage_name, new_status, comment, actor_id=None):
    """Send a stage-specific, professionally addressed notification to the next workflow owner."""
    ensure_notifications_table(cursor)
    cursor.execute("""
        SELECT job_id, job_name, engagement_type, year_end,
               preparer_id, internal_reviewer_id, manager_reviewer_id, partner_reviewer_id
        FROM jobs WHERE job_id=%s
    """, (job_id,))
    job = cursor.fetchone()
    if not job:
        return
    job_id_value, job_name, engagement, year_end, preparer_id, reviewer_id, manager_id, partner_id = job
    stages = [
        ("Preparation", preparer_id),
        ("Internal Review", reviewer_id),
        ("Manager Review", manager_id),
        ("Partner Review", partner_id),
    ]
    normalized = str(stage_name or "").strip().lower().replace("_", " ")
    idx = next((i for i, (name, _) in enumerate(stages) if name.lower() == normalized), None)
    if idx is None:
        idx = next((i for i, (name, _) in enumerate(stages) if normalized in name.lower() or name.lower() in normalized), 0)

    status_text = str(new_status or "").strip()
    if status_text.lower() in ("completed", "approved", "signed-off", "signed off"):
        target = stages[idx + 1][1] if idx + 1 < len(stages) else None
        target_stage = stages[idx + 1][0] if idx + 1 < len(stages) else "Final review"
        recipient_ids = {int(target)} if target is not None else set()
        title = f"{stages[idx][0]} completed"
        if idx == 0:
            action_line = "The Preparation stage has been completed and is ready for Internal Review."
        elif idx == 1:
            action_line = "The Internal Review stage has been completed and is ready for Manager Review."
        elif idx == 2:
            action_line = "The Manager Review stage has been completed and is ready for Partner Review."
        else:
            action_line = "The Partner Review stage has been completed. Please proceed with the subsequent steps."
    else:
        # A returned/rejected stage is routed back to the preceding owner where applicable.
        target = stages[idx - 1][1] if idx > 0 else stages[idx][1]
        target_stage = stages[idx - 1][0] if idx > 0 else stages[idx][0]
        recipient_ids = {int(target)} if target is not None else set()
        title = f"{stages[idx][0]} {status_text.lower() or 'updated'}"
        action_line = f"The {stages[idx][0]} stage has been marked {status_text or 'updated'}. Please review the update."

    # Administrator and Partner users receive oversight notifications as well.
    cursor.execute("""
        SELECT DISTINCT u.user_id FROM users u
        LEFT JOIN user_roles ur ON ur.user_id=u.user_id
        WHERE u.active=TRUE AND (u.role IN ('ADMIN','PARTNER') OR ur.role IN ('ADMIN','PARTNER'))
    """)
    recipient_ids.update(int(r[0]) for r in cursor.fetchall() if r[0] is not None)
    if actor_id is not None:
        recipient_ids.discard(int(actor_id))

    year_end_text = year_end.strftime("%m/%d/%Y") if hasattr(year_end, "strftime") else (str(year_end) if year_end else "Not specified")
    engagement_text = engagement or "Not specified"
    for recipient_id in recipient_ids:
        cursor.execute("SELECT full_name FROM users WHERE user_id=%s", (recipient_id,))
        person = cursor.fetchone()
        recipient_name = person[0] if person and person[0] else "Colleague"
        details = (
            f"Job ID: {job_id_value}\n"
            f"Job Name: {job_name or 'Not specified'}\n"
            f"Engagement Type: {engagement_text}\n"
            f"Year End: {year_end_text}"
        )
        message = f"Hi {recipient_name},\n\n{action_line}\n\n{details}"
        if comment:
            message += f"\nComment: {comment}"
        cursor.execute("""
            INSERT INTO wm_notifications(recipient_user_id, job_id, event_type, title, message, created_by)
            VALUES (%s,%s,%s,%s,%s,%s)
        """, (recipient_id, job_id_value, "WORKFLOW_STAGE_UPDATE", title, message, actor_id))


def is_logged_in():

    return "user_id" in session


# Role defaults are used as the initial selections. Individual user settings
# can explicitly allow OR deny any menu, including a role-default menu.
MENU_OPTIONS = {
    "all_jobs": "All Jobs",
    "create_job": "Create Job",
    "bulk_job_upload": "Bulk Job Upload",
    "user_management": "User Management",
    "client_management": "Client Management",
    "job_catalog": "Client / Job Master",
    "job_workflow": "Job Workflow & Time Entry",
    "workstream_reports": "Workflow",
    "timesheet_report": "Timesheet Report",
    "my_daily_time": "My Daily Time",
    "comparison_report": "Comparison Report",
    "document_requests": "Document Requests",
    "email_draft": "Email Draft",
}


def role_default_menu_keys(roles):
    roles = {str(role).upper() for role in (roles or [])}
    defaults = {
        "all_jobs": "ADMIN" in roles,
        "create_job": "ADMIN" in roles,
        "bulk_job_upload": "ADMIN" in roles,
        "user_management": "ADMIN" in roles,
        "client_management": "ADMIN" in roles,
        "job_catalog": "ADMIN" in roles,
        "job_workflow": True,
        "workstream_reports": bool({"MANAGER", "PARTNER"} & roles),
        "timesheet_report": "PARTNER" in roles,
        "my_daily_time": True,
        "comparison_report": "PARTNER" in roles or "ADMIN" in roles,
        "document_requests": True,
        "email_draft": "PARTNER" in roles,
    }
    if "ADMIN" in roles:
        return set(MENU_OPTIONS)
    return {key for key, allowed in defaults.items() if allowed}


def user_menu_permission_map(user_id):
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("""CREATE TABLE IF NOT EXISTS user_menu_permissions (
            user_id INTEGER NOT NULL REFERENCES users(user_id) ON DELETE CASCADE,
            menu_key VARCHAR(80) NOT NULL,
            granted_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            is_allowed BOOLEAN NOT NULL DEFAULT TRUE,
            PRIMARY KEY (user_id, menu_key))""")
        cursor.execute("ALTER TABLE user_menu_permissions ADD COLUMN IF NOT EXISTS is_allowed BOOLEAN NOT NULL DEFAULT TRUE")
        cursor.execute("SELECT menu_key, is_allowed FROM user_menu_permissions WHERE user_id=%s", (user_id,))
        return {row[0]: bool(row[1]) for row in cursor.fetchall()}
    finally:
        cursor.close()
        conn.close()


def menu_allowed(menu_key):
    if not is_logged_in():
        return False
    roles = [str(r).upper() for r in session.get("roles", [])]
    if "ADMIN" in roles:
        return True
    overrides = user_menu_permission_map(session["user_id"])
    if menu_key in overrides:
        return overrides[menu_key]
    return menu_key in role_default_menu_keys(roles)


@app.context_processor
def inject_menu_permission_helper():
    return {"menu_allowed": menu_allowed, "menu_options": MENU_OPTIONS}


def get_user_roles(user_id):

    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT role
        FROM user_roles
        WHERE user_id = %s
        ORDER BY role
    """, (user_id,))

    roles = [
        row[0]
        for row in cursor.fetchall()
    ]

    cursor.close()
    conn.close()

    return roles


def get_current_user_roles():

    if "user_id" not in session:

        return []

    return get_user_roles(
        session["user_id"]
    )


def is_admin():

    if not is_logged_in():

        return False

    roles = get_current_user_roles()

    if "ADMIN" in roles:

        return True

    # Compatibility with old users.role column

    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT role
        FROM users
        WHERE user_id = %s
        AND active = TRUE
    """, (session["user_id"],))

    user = cursor.fetchone()

    cursor.close()
    conn.close()

    if user and user[0] == "ADMIN":

        return True

    return False


def get_users_by_role(role):

    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT DISTINCT
            u.user_id,
            u.full_name,
            u.username

        FROM users u

        INNER JOIN user_roles ur
            ON u.user_id = ur.user_id

        WHERE ur.role = %s
        AND u.active = TRUE

        ORDER BY u.full_name
    """, (role,))

    users = cursor.fetchall()

    cursor.close()
    conn.close()

    return users


# ============================================================
# LOGIN
# ============================================================

@app.route("/", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        username = request.form.get(
            "username",
            ""
        ).strip()

        password = request.form.get(
            "password",
            ""
        )

        if not username or not password:

            return render_template(
                "login.html",
                error="Please enter username and password."
            )

        try:

            conn = get_connection()
            cursor = conn.cursor()

            cursor.execute("""
                SELECT
                    user_id,
                    username,
                    password_hash,
                    full_name,
                    active
                FROM users
                WHERE username = %s
                AND active = TRUE
            """, (username,))

            user = cursor.fetchone()

            cursor.close()
            conn.close()

            if user is None:

                return render_template(
                    "login.html",
                    error="Invalid username or password."
                )

            user_id = user[0]
            db_username = user[1]
            password_hash = user[2]
            full_name = user[3]

            password_correct = bcrypt.checkpw(
                password.encode("utf-8"),
                password_hash.encode("utf-8")
            )

            if not password_correct:

                return render_template(
                    "login.html",
                    error="Invalid username or password."
                )

            roles = get_user_roles(user_id)

            # Compatibility with old role column

            if not roles:

                conn = get_connection()
                cursor = conn.cursor()

                cursor.execute("""
                    SELECT role
                    FROM users
                    WHERE user_id = %s
                """, (user_id,))

                old_role = cursor.fetchone()

                cursor.close()
                conn.close()

                if old_role and old_role[0]:

                    roles = [old_role[0]]
	   
            session.permanent = True

            session["user_id"] = user_id
            session["username"] = db_username
            session["full_name"] = full_name
            session["roles"] = roles

            return redirect(
                url_for("dashboard")
            )

        except Exception as e:

            return render_template(
                "login.html",
                error=f"Database error: {str(e)}"
            )

    return render_template("login.html")


# ============================================================
# DASHBOARD
# ============================================================

@app.route("/dashboard")
def dashboard():

    if not is_logged_in():

        return redirect(
            url_for("login")
        )


    roles = get_current_user_roles()

    if not roles:

        roles = session.get(
            "roles",
            []
        )


    conn = get_connection()
    cursor = conn.cursor()


    # ========================================================
    # ADMIN DASHBOARD
    # ========================================================
    # ADMIN sees overall company/workflow totals.
    # ========================================================

    if "ADMIN" in roles or "PARTNER" in roles:

        # ----------------------------------------------------
        # TOTAL JOBS
        # ----------------------------------------------------

        cursor.execute("""
            SELECT COUNT(*)
            FROM jobs
        """)

        total_jobs = cursor.fetchone()[0]


        # ----------------------------------------------------
        # PENDING JOBS
        # ----------------------------------------------------

        cursor.execute("""
            SELECT COUNT(*)
            FROM jobs
            WHERE overall_status = 'Pending'
        """)

        pending_jobs = cursor.fetchone()[0]


        # ----------------------------------------------------
        # IN PROGRESS JOBS
        # ----------------------------------------------------

        cursor.execute("""
            SELECT COUNT(*)
            FROM jobs
            WHERE overall_status = 'In Progress'
        """)

        in_progress_jobs = cursor.fetchone()[0]


        # ----------------------------------------------------
        # COMPLETED JOBS
        # ----------------------------------------------------

        cursor.execute("""
            SELECT COUNT(*)
            FROM jobs
            WHERE overall_status = 'Completed'
        """)

        completed_jobs = cursor.fetchone()[0]


    # ========================================================
    # NON-ADMIN DASHBOARD
    # ========================================================
    # Preparer / Internal Reviewer / Manager / Partner
    # sees only jobs assigned to the logged-in user.
    #
    # Status is taken from workflow.status, same as My Jobs.
    # ========================================================

    else:

        # ----------------------------------------------------
        # TOTAL JOBS ASSIGNED TO CURRENT USER
        # ----------------------------------------------------

        cursor.execute("""
            SELECT COUNT(DISTINCT j.job_id)

            FROM jobs j

            INNER JOIN workflow w
                ON j.job_id = w.job_id

            WHERE w.assigned_to = %s
        """, (
            session["user_id"],
        ))

        total_jobs = cursor.fetchone()[0]


        # ----------------------------------------------------
        # MY PENDING JOBS
        # ----------------------------------------------------

        cursor.execute("""
            SELECT COUNT(DISTINCT j.job_id)

            FROM jobs j

            INNER JOIN workflow w
                ON j.job_id = w.job_id

            WHERE w.assigned_to = %s

              AND w.status = 'Pending'
        """, (
            session["user_id"],
        ))

        pending_jobs = cursor.fetchone()[0]


        # ----------------------------------------------------
        # MY IN PROGRESS JOBS
        # ----------------------------------------------------

        cursor.execute("""
            SELECT COUNT(DISTINCT j.job_id)

            FROM jobs j

            INNER JOIN workflow w
                ON j.job_id = w.job_id

            WHERE w.assigned_to = %s

              AND w.status = 'In Progress'
        """, (
            session["user_id"],
        ))

        in_progress_jobs = cursor.fetchone()[0]


        # ----------------------------------------------------
        # MY COMPLETED JOBS
        # ----------------------------------------------------

        cursor.execute("""
            SELECT COUNT(DISTINCT j.job_id)

            FROM jobs j

            INNER JOIN workflow w
                ON j.job_id = w.job_id

            WHERE w.assigned_to = %s

              AND w.status = 'Completed'
        """, (
            session["user_id"],
        )) 

        completed_jobs = cursor.fetchone()[0]


    # ========================================================
    # WORKFLOW STAGE STATUS SUMMARY
    # Admin sees all jobs; other roles see only their assignments.
    # ========================================================
    stage_summary = {
        "Preparation": {"Pending": 0, "In Progress": 0, "Completed": 0, "Other": 0},
        "Internal Review": {"Pending": 0, "In Progress": 0, "Completed": 0, "Other": 0},
        "Manager Review": {"Pending": 0, "In Progress": 0, "Completed": 0, "Other": 0},
        "Partner Review": {"Pending": 0, "In Progress": 0, "Completed": 0, "Other": 0},
    }
    stage_filter = "" if ("ADMIN" in roles or "PARTNER" in roles) else " AND w.assigned_to = %s"
    stage_params = () if ("ADMIN" in roles or "PARTNER" in roles) else (session["user_id"],)
    cursor.execute("""
        SELECT
            CASE
              WHEN LOWER(TRIM(w.stage)) IN ('preparer','preparation') THEN 'Preparation'
              WHEN LOWER(TRIM(w.stage)) IN ('internal review','internal reviewer') THEN 'Internal Review'
              WHEN LOWER(TRIM(w.stage)) IN ('manager review','manager') THEN 'Manager Review'
              WHEN LOWER(TRIM(w.stage)) IN ('partner review','partner') THEN 'Partner Review'
            END AS stage_name,
            CASE
              WHEN LOWER(TRIM(COALESCE(w.status,''))) IN ('pending','not started','not yet started') THEN 'Pending'
              WHEN LOWER(TRIM(COALESCE(w.status,''))) IN ('in progress','in-progress') THEN 'In Progress'
              WHEN LOWER(TRIM(COALESCE(w.status,''))) = 'completed' THEN 'Completed'
              ELSE 'Other'
            END AS stage_status,
            COUNT(DISTINCT w.job_id)
        FROM workflow w
        WHERE LOWER(TRIM(w.stage)) IN (
          'preparer','preparation','internal review','internal reviewer',
          'manager review','manager','partner review','partner'
        )
    """ + stage_filter + """
        GROUP BY 1,2
    """, stage_params)
    for stage_name, stage_status, stage_count in cursor.fetchall():
        if stage_name in stage_summary and stage_status in stage_summary[stage_name]:
            stage_summary[stage_name][stage_status] = int(stage_count or 0)

    # Engagement-type counts use the same visibility scope as the dashboard:
    # Admin and Partner see the full portfolio; other roles see assigned jobs.
    engagement_filter = "" if ("ADMIN" in roles or "PARTNER" in roles) else "WHERE EXISTS (SELECT 1 FROM workflow w WHERE w.job_id=j.job_id AND w.assigned_to=%s)"
    engagement_params = () if ("ADMIN" in roles or "PARTNER" in roles) else (session["user_id"],)
    cursor.execute("""
        SELECT COALESCE(NULLIF(TRIM(j.engagement_type),''),'Other') AS engagement_type,
               COUNT(DISTINCT j.job_id) AS job_count
        FROM jobs j
    """ + engagement_filter + """
        GROUP BY 1
    """, engagement_params)
    engagement_counts = {str(row[0]).strip(): int(row[1] or 0) for row in cursor.fetchall()}
    # Keep the core engagement tiles visible even when their count is zero;
    # append any additional engagement types configured in the application.
    core_engagements = ["Audit", "CRD", "Compilation", "Review", "Tax", "Other"]
    engagement_summary = []
    consumed = set()
    for label in core_engagements:
        match = next((key for key in engagement_counts if key.lower() == label.lower()), None)
        engagement_summary.append({"name": label, "count": engagement_counts.get(match, 0) if match else 0})
        if match is not None:
            consumed.add(match)
    for label in sorted((key for key in engagement_counts if key not in consumed), key=str.lower):
        engagement_summary.append({"name": label, "count": engagement_counts[label]})

    # ========================================================
    # TOTAL USERS
    # ========================================================

    cursor.execute("""
        SELECT COUNT(*)
        FROM users
    """)

    total_users = cursor.fetchone()[0]


    # ========================================================
    # ACTIVE USERS
    # ========================================================

    cursor.execute("""
        SELECT COUNT(*)
        FROM users
        WHERE active = TRUE
    """)

    active_users = cursor.fetchone()[0]


    # ========================================================
    # RECENT JOBS
    # ========================================================

    cursor.execute("""
        SELECT
            j.job_id,
            j.job_name,
            j.current_stage,
            j.overall_status,

            CASE

                WHEN j.current_stage = 'Preparer'
                    THEN p.full_name

                WHEN j.current_stage = 'Internal Review'
                    THEN ir.full_name

                WHEN j.current_stage = 'Manager Review'
                    THEN mr.full_name

                WHEN j.current_stage = 'Partner Review'
                    THEN pr.full_name

                WHEN j.current_stage = 'Completed'
                    THEN 'Completed'

                ELSE 'Admin'

            END AS assigned_to

        FROM jobs j

        LEFT JOIN users p
            ON j.preparer_id = p.user_id

        LEFT JOIN users ir
            ON j.internal_reviewer_id = ir.user_id

        LEFT JOIN users mr
            ON j.manager_reviewer_id = mr.user_id

        LEFT JOIN users pr
            ON j.partner_reviewer_id = pr.user_id

        ORDER BY j.created_at DESC

        LIMIT 20
    """)

    recent_jobs = cursor.fetchall()

    ensure_notifications_table(cursor)
    cursor.execute("""
        SELECT notification_id, job_id, event_type, title, message, created_at
        FROM wm_notifications
        WHERE recipient_user_id = %s AND read_at IS NULL
        ORDER BY created_at DESC LIMIT 20
    """, (session["user_id"],))
    notifications = cursor.fetchall()

    # Keep a permanent per-user notification history, including items already read.
    cursor.execute("""
        SELECT notification_id, job_id, event_type, title, message, created_at, read_at
        FROM wm_notifications
        WHERE recipient_user_id = %s
        ORDER BY created_at DESC, notification_id DESC
        LIMIT 200
    """, (session["user_id"],))
    notification_history = cursor.fetchall()

    cursor.close()
    conn.close()


    # ========================================================
    # DASHBOARD
    # ========================================================

    return render_template(

        "dashboard.html",

        full_name=session["full_name"],

        roles=roles,

        total_jobs=total_jobs,

        pending_jobs=pending_jobs,

        in_progress_jobs=in_progress_jobs,

        stage_summary=stage_summary,
        engagement_summary=engagement_summary,

        completed_jobs=completed_jobs,

        total_users=total_users,

        active_users=active_users,

        recent_jobs=recent_jobs,
        notifications=notifications,
        notification_history=notification_history
    )
# ============================================================


# ============================================================
# DASHBOARD TILE DRILL-DOWN
# ============================================================
@app.route("/dashboard/details")
def dashboard_details():
    """Show the job records represented by a dashboard summary tile."""
    if not is_logged_in():
        return redirect(url_for("login"))

    roles = [str(r).upper() for r in get_current_user_roles()]
    if not roles:
        roles = [str(r).upper() for r in session.get("roles", [])]

    kind = (request.args.get("kind") or "overall").strip().lower()
    status = (request.args.get("status") or "").strip()
    stage = (request.args.get("stage") or "").strip()
    engagement = (request.args.get("engagement") or "").strip()

    allowed_kinds = {"overall", "stage", "engagement"}
    if kind not in allowed_kinds:
        return redirect(url_for("dashboard"))

    stage_aliases = {
        "Preparation": ("preparer", "preparation"),
        "Internal Review": ("internal review", "internal reviewer"),
        "Manager Review": ("manager review", "manager"),
        "Partner Review": ("partner review", "partner"),
    }
    if kind == "stage" and stage not in stage_aliases:
        return redirect(url_for("dashboard"))

    conn = get_connection()
    cursor = conn.cursor()
    try:
        # Use the same access scope as the dashboard: Admin/Partner see all;
        # other roles see only jobs assigned to the logged-in user.
        conditions = []
        params = []
        if not ({"ADMIN", "PARTNER"} & set(roles)):
            conditions.append("""
                EXISTS (
                    SELECT 1 FROM workflow access_w
                    WHERE access_w.job_id = j.job_id
                      AND access_w.assigned_to = %s
                )
            """)
            params.append(session["user_id"])

        title = "Dashboard Job Details"
        if kind == "overall":
            if status == "Pending":
                conditions.append("LOWER(TRIM(COALESCE(j.overall_status,''))) IN ('pending','not started','not yet started')")
                title = "Not Yet Started Jobs"
            elif status in ("In Progress", "Completed"):
                conditions.append("LOWER(TRIM(COALESCE(j.overall_status,''))) = LOWER(%s)")
                params.append(status)
                title = status + " Jobs"
            elif status == "All":
                title = "All Jobs"
            else:
                return redirect(url_for("dashboard"))
        elif kind == "engagement":
            if not engagement:
                return redirect(url_for("dashboard"))
            conditions.append("COALESCE(NULLIF(TRIM(j.engagement_type),''),'Other') = %s")
            params.append(engagement)
            title = engagement + " Jobs"
        elif kind == "stage":
            aliases = stage_aliases[stage]
            conditions.append("""
                EXISTS (
                    SELECT 1 FROM workflow sw
                    WHERE sw.job_id = j.job_id
                      AND LOWER(TRIM(COALESCE(sw.stage,''))) IN (%s, %s)
                      AND (
                        CASE
                          WHEN LOWER(TRIM(COALESCE(sw.status,''))) IN ('pending','not started','not yet started') THEN 'Pending'
                          WHEN LOWER(TRIM(COALESCE(sw.status,''))) IN ('in progress','in-progress') THEN 'In Progress'
                          WHEN LOWER(TRIM(COALESCE(sw.status,''))) = 'completed' THEN 'Completed'
                          ELSE 'Other'
                        END
                      ) = %s
                )
            """)
            params.extend([aliases[0], aliases[1], status])
            title = f"{stage} – {status}"

        where_sql = ("WHERE " + " AND ".join(conditions)) if conditions else ""

        # Return one row per job. Stage progress is shown separately for the
        # four actual work stages; the administrative setup row is excluded.
        # The assignee is only the person assigned to the job's current stage.
        detail_sql = """
            SELECT
                j.job_id,
                j.job_name,
                j.management_company,
                j.engagement_type,
                j.year_end,
                j.current_stage,
                j.overall_status,
                COALESCE((
                    SELECT w.status FROM workflow w
                    WHERE w.job_id = j.job_id
                      AND LOWER(TRIM(COALESCE(w.stage,''))) IN ('preparer','preparation')
                    ORDER BY w.updated_at DESC NULLS LAST LIMIT 1
                ), 'Not Started') AS preparation_status,
                COALESCE((
                    SELECT w.status FROM workflow w
                    WHERE w.job_id = j.job_id
                      AND LOWER(TRIM(COALESCE(w.stage,''))) IN ('internal review','internal reviewer')
                    ORDER BY w.updated_at DESC NULLS LAST LIMIT 1
                ), 'Not Started') AS internal_review_status,
                COALESCE((
                    SELECT w.status FROM workflow w
                    WHERE w.job_id = j.job_id
                      AND LOWER(TRIM(COALESCE(w.stage,''))) IN ('manager review','manager')
                    ORDER BY w.updated_at DESC NULLS LAST LIMIT 1
                ), 'Not Started') AS manager_review_status,
                COALESCE((
                    SELECT w.status FROM workflow w
                    WHERE w.job_id = j.job_id
                      AND LOWER(TRIM(COALESCE(w.stage,''))) IN ('partner review','partner')
                    ORDER BY w.updated_at DESC NULLS LAST LIMIT 1
                ), 'Not Started') AS partner_review_status
            FROM jobs j
        """ + where_sql + " ORDER BY j.job_id"
        cursor.execute(detail_sql, params)

        jobs = cursor.fetchall()
        return render_template(
            "dashboard_details.html",
            title=title,
            jobs=jobs,
            kind=kind,
            status=status,
            stage=stage,
            engagement=engagement
        )
    finally:
        cursor.close()
        conn.close()


@app.route("/notifications/read", methods=["POST"])
def mark_notifications_read():
    if not is_logged_in():
        return redirect(url_for("login"))
    conn = get_connection(); cursor = conn.cursor()
    try:
        ensure_notifications_table(cursor)
        notification_id = request.form.get("notification_id", "").strip()
        if notification_id == "all":
            cursor.execute("UPDATE wm_notifications SET read_at=CURRENT_TIMESTAMP WHERE recipient_user_id=%s AND read_at IS NULL", (session["user_id"],))
        elif notification_id.isdigit():
            cursor.execute("UPDATE wm_notifications SET read_at=CURRENT_TIMESTAMP WHERE notification_id=%s AND recipient_user_id=%s", (int(notification_id), session["user_id"]))
        conn.commit()
    finally:
        cursor.close(); conn.close()
    return redirect(url_for("dashboard"))


# ALL JOBS - ADMIN
# ============================================================


# ============================================================
# DRAFT EMAIL TRACKING (ADMIN / PARTNER)
# ============================================================

@app.route("/draft", methods=["GET", "POST"])
def draft_tracking():
    if not is_logged_in():
        return redirect(url_for("login"))

    roles = [str(r).upper() for r in get_current_user_roles()]
    if not ({"ADMIN", "PARTNER"} & set(roles)):
        flash("You do not have permission to access Draft tracking.", "error")
        return redirect(url_for("dashboard"))

    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS wm_draft_email_tracking (
                job_id VARCHAR(120) PRIMARY KEY,
                draft_sent BOOLEAN NOT NULL DEFAULT FALSE,
                sent_date DATE NULL,
                comments TEXT NULL,
                updated_by INTEGER NULL,
                updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
        """)
        conn.commit()

        if request.method == "POST":
            job_id = request.form.get("job_id", "").strip()
            draft_sent = request.form.get("draft_sent") == "on"
            sent_date_text = request.form.get("sent_date", "").strip()
            comments = request.form.get("comments", "").strip() or None

            cursor.execute("SELECT 1 FROM jobs WHERE job_id = %s", (job_id,))
            if not job_id or not cursor.fetchone():
                flash("Selected job could not be found.", "error")
                return redirect(url_for("draft_tracking"))

            sent_date = None
            if sent_date_text:
                try:
                    sent_date = datetime.strptime(sent_date_text, "%Y-%m-%d").date()
                except ValueError:
                    flash("Please enter a valid draft email sent date.", "error")
                    return redirect(url_for("draft_tracking"))

            cursor.execute("""
                INSERT INTO wm_draft_email_tracking
                    (job_id, draft_sent, sent_date, comments, updated_by, updated_at)
                VALUES (%s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                ON CONFLICT (job_id) DO UPDATE SET
                    draft_sent = EXCLUDED.draft_sent,
                    sent_date = EXCLUDED.sent_date,
                    comments = EXCLUDED.comments,
                    updated_by = EXCLUDED.updated_by,
                    updated_at = CURRENT_TIMESTAMP
            """, (job_id, draft_sent, sent_date, comments, session["user_id"]))
            conn.commit()
            flash("Draft email tracking updated successfully.", "success")
            return redirect(url_for("draft_tracking"))

        cursor.execute("""
            SELECT
                j.job_id,
                j.job_name,
                j.year_end,
                j.engagement_type,
                COALESCE(d.draft_sent, FALSE),
                d.sent_date,
                d.comments,
                u.full_name,
                d.updated_at,
                COALESCE(cc.contact_person, '-'),
                COALESCE(cc.contact_email, '-')
            FROM jobs j
            LEFT JOIN LATERAL (
                SELECT
                    STRING_AGG(DISTINCT NULLIF(TRIM(CONCAT_WS(' ', NULLIF(TRIM(c.client_name), ''), NULLIF(TRIM(c.contact_person), ''))), ''), ', ') AS contact_person,
                    STRING_AGG(DISTINCT NULLIF(TRIM(c.email), ''), ', ') AS contact_email
                FROM client_jobs cj
                JOIN clients c ON c.client_id = cj.client_id
                WHERE cj.job_id::text = j.job_id::text
                  AND COALESCE(cj.active, TRUE) = TRUE
                  AND COALESCE(c.active, TRUE) = TRUE
            ) cc ON TRUE
            LEFT JOIN wm_draft_email_tracking d ON d.job_id = j.job_id
            LEFT JOIN users u ON u.user_id = d.updated_by
            ORDER BY j.job_id
        """)
        jobs = cursor.fetchall()
        sent_jobs = [job for job in jobs if job[4]]
        pending_jobs = [job for job in jobs if not job[4]]
        return render_template(
            "draft_tracking.html",
            jobs=jobs,
            sent_jobs=sent_jobs,
            pending_jobs=pending_jobs
        )
    finally:
        cursor.close()
        conn.close()


@app.route("/jobs")
def all_jobs():

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )

    search = request.args.get(
        "search",
        ""
    ).strip()

    stage = request.args.get(
        "stage",
        ""
    ).strip()

    status = request.args.get(
        "status",
        ""
    ).strip()


    ensure_job_date_columns()

    conn = get_connection()
    cursor = conn.cursor()

    # Ensure the workflow tables/columns exist before displaying their values.
    from job_time_management import ensure_tables
    ensure_tables(cursor)
    conn.commit()

    query = """
        SELECT
            j.job_id,
            j.job_name,
            j.year_end,
            j.date_of_el,
            j.current_stage,
            j.overall_status,
            p.full_name,
            ir.full_name,
            mr.full_name,
            pr.full_name,
            j.created_at,
            j.updated_at,
            COALESCE(b.total_budget_hours, 0),
            COALESCE(f.agreed_fees, 0),
            (SELECT MAX(h.created_at)::date FROM workflow_history h WHERE h.job_id=j.job_id AND h.stage='Preparer' AND h.new_status='Completed'),
            (SELECT MAX(h.created_at)::date FROM workflow_history h WHERE h.job_id=j.job_id AND h.stage='Internal Review' AND h.new_status='Completed'),
            (SELECT MAX(h.created_at)::date FROM workflow_history h WHERE h.job_id=j.job_id AND h.stage='Manager Review' AND h.new_status='Completed'),
            (SELECT MAX(h.created_at)::date FROM workflow_history h WHERE h.job_id=j.job_id AND h.stage='Partner Review' AND h.new_status='Completed'),
            j.priority, j.management_company, j.order_reference, j.engagement_type,
            COALESCE(j.base_job_id, j.job_id),
            COALESCE(b.preparer_hours, 0),
            COALESCE(b.reviewer_hours, 0),
            COALESCE(b.manager_hours, 0),
            COALESCE(b.partner_hours, 0),
            COALESCE(cc.contact_person, '-'),
            COALESCE(cc.contact_email, '-')

        FROM jobs j
        LEFT JOIN LATERAL (
            SELECT
                STRING_AGG(DISTINCT NULLIF(TRIM(CONCAT_WS(' ', NULLIF(TRIM(c.client_name), ''), NULLIF(TRIM(c.contact_person), ''))), ''), ', ') AS contact_person,
                STRING_AGG(DISTINCT NULLIF(TRIM(c.email), ''), ', ') AS contact_email
            FROM client_jobs cj
            JOIN clients c ON c.client_id = cj.client_id
            WHERE cj.job_id::text = j.job_id::text
              AND COALESCE(cj.active, TRUE) = TRUE
              AND COALESCE(c.active, TRUE) = TRUE
        ) cc ON TRUE

        LEFT JOIN users p
            ON j.preparer_id = p.user_id

        LEFT JOIN users ir
            ON j.internal_reviewer_id = ir.user_id

        LEFT JOIN users mr
            ON j.manager_reviewer_id = mr.user_id

        LEFT JOIN users pr
            ON j.partner_reviewer_id = pr.user_id

        LEFT JOIN wm_job_budgets b ON b.job_id = j.job_id
        LEFT JOIN wm_job_fees f ON f.job_id = j.job_id

        WHERE 1 = 1
    """

    parameters = []


    # --------------------------------------------------------
    # Search
    # --------------------------------------------------------

    if search:

        query += """
            AND (
                LOWER(j.job_id) LIKE LOWER(%s)
                OR LOWER(COALESCE(j.base_job_id, j.job_id)) LIKE LOWER(%s)
                OR LOWER(j.job_name) LIKE LOWER(%s)
                OR LOWER(COALESCE(j.management_company,'')) LIKE LOWER(%s)
                OR LOWER(COALESCE(j.order_reference,'')) LIKE LOWER(%s)
                OR LOWER(COALESCE(j.engagement_type,'')) LIKE LOWER(%s)
                OR COALESCE(j.year_end::text,'') ILIKE %s
            )
        """

        search_value = f"%{search}%"
        parameters.extend([search_value] * 7)


    # --------------------------------------------------------
    # Stage filter
    # --------------------------------------------------------

    if stage:

        query += """
            AND j.current_stage = %s
        """

        parameters.append(stage)


    # --------------------------------------------------------
    # Status filter
    # --------------------------------------------------------

    if status:

        query += """
            AND j.overall_status = %s
        """

        parameters.append(status)


    query += """
        ORDER BY j.updated_at DESC
    """


    cursor.execute(
        query,
        parameters
    )


    jobs = cursor.fetchall()


    cursor.close()
    conn.close()


    return render_template(
        "all_jobs.html",
        jobs=jobs,
        search=search,
        stage=stage,
        status=status
    )

# ============================================================
# EDIT / MODIFY JOB - ADMIN ONLY
# ============================================================

@app.route("/jobs/edit/<job_id>", methods=["GET", "POST"])
def edit_job(job_id):

    if not is_logged_in() or not is_admin():
        return redirect(url_for("dashboard"))

    ensure_job_date_columns()

    conn = get_connection()
    cursor = conn.cursor()
    ensure_jobtime_tables(cursor)
    conn.commit()

    try:
        if job_is_closed(cursor, job_id):
            return redirect(url_for("job_details", job_id=job_id,
                                    error="This job is closed. A Partner or System Administrator must formally reopen it before job details can be changed."))
        cursor.execute("""
            SELECT
                j.job_id,
                j.job_name,
                j.description,
                j.year_end,
                j.date_of_el,
                j.preparer_id,
                j.internal_reviewer_id,
                j.manager_reviewer_id,
                j.partner_reviewer_id,
                j.current_stage,
                j.overall_status,
                j.job_intake_date,
                j.engagement_type,
                j.priority,
                j.management_company,
                j.order_reference
            FROM jobs j
            WHERE j.job_id = %s
        """, (job_id,))

        job = cursor.fetchone()
        cursor.execute("SELECT COALESCE(agreed_fees,0) FROM wm_job_fees WHERE job_id=%s", (job_id,))
        fee_row = cursor.fetchone()
        current_fees = fee_row[0] if fee_row else 0
        cursor.execute("""
            SELECT preparer_hours, reviewer_hours, manager_hours, partner_hours,
                   total_budget_hours
            FROM wm_job_budgets WHERE job_id=%s
        """, (job_id,))
        budget_row = cursor.fetchone() or (0, 0, 0, 0, 0)

        if not job:
            return redirect(url_for("all_jobs", error="Job not found."))

        preparers = get_users_by_role("PREPARER")
        internal_reviewers = get_users_by_role("INTERNAL_REVIEWER")
        managers = get_users_by_role("MANAGER")
        partners = get_users_by_role("PARTNER")

        if request.method == "GET":
            return render_template(
                "edit_job.html",
                job=job,
                preparers=preparers,
                internal_reviewers=internal_reviewers,
                managers=managers,
                partners=partners,
                fees=current_fees,
                budgets=budget_row
            )

        job_name = request.form.get("job_name", "").strip()
        description = request.form.get("description", "").strip()
        year_end_value = request.form.get("year_end", "").strip()
        date_of_el_value = request.form.get("date_of_el", "").strip()
        intake_date_value = request.form.get("job_intake_date", "").strip()
        engagement_type = request.form.get("engagement_type", "").strip()
        priority = request.form.get("priority", "").strip() or None
        management_company = request.form.get("management_company", "").strip() or None
        order_reference = request.form.get("order_reference", "").strip() or None
        if priority is not None and priority not in {str(n) for n in range(1, 10)}:
            return redirect(url_for("edit_job", job_id=job_id, error="Priority must be a number from 1 to 9."))
        preparer_id = request.form.get("preparer_id")
        internal_reviewer_id = request.form.get("internal_reviewer_id")
        manager_reviewer_id = request.form.get("manager_reviewer_id")
        partner_reviewer_id = request.form.get("partner_reviewer_id")
        try:
            fees_value = Decimal(request.form.get("fees", "0") or "0")
            if fees_value < 0: raise ValueError()
        except (InvalidOperation, ValueError):
            return redirect(url_for("edit_job", job_id=job_id, error="Fees must be a valid non-negative amount."))

        try:
            # Stage budgets are always calculated from the total: 60% / 20% / 10% / 10%.
            total_budget_input = (request.form.get("total_budget_hours") or "").strip()
            total_budget = Decimal(total_budget_input).quantize(Decimal("0.01")) if total_budget_input else Decimal("0.00")
            if total_budget < 0:
                raise ValueError()
            cents = Decimal("0.01")
            if total_budget == 0:
                budget_values = [Decimal("0.00")] * 4
            else:
                preparer_value = (total_budget * Decimal("0.60")).quantize(cents)
                internal_value = (total_budget * Decimal("0.20")).quantize(cents)
                manager_value = (total_budget * Decimal("0.10")).quantize(cents)
                partner_value = total_budget - preparer_value - internal_value - manager_value
                budget_values = [preparer_value, internal_value, manager_value, partner_value]
        except (InvalidOperation, ValueError):
            return redirect(url_for("edit_job", job_id=job_id, error="Total Job Budget Hours must be a valid non-negative number."))

        if not job_name:
            return redirect(url_for("edit_job", job_id=job_id, error="Job Name is required."))

        try:
            year_end = parse_year_end(year_end_value)
            date_of_el = parse_job_date(date_of_el_value, "Date of EL")
            intake_date = parse_job_date(intake_date_value, "Job Intake Date") if intake_date_value else None
        except ValueError as e:
            return redirect(url_for("edit_job", job_id=job_id, error=str(e)))

        allowed_engagements = {"Audit", "Tax", "Compilation", "CRD", "Review"}
        if engagement_type not in allowed_engagements:
            return redirect(url_for(
                "edit_job", job_id=job_id,
                error="Select a valid Engagement Type: Audit, Tax, Compilation, CRD or Review."
            ))

        # Do not allow editing this record into another existing visible-ID /
        # engagement / year-end combination.
        cursor.execute("""
            SELECT pg_advisory_xact_lock(
                hashtext(LOWER(BTRIM(COALESCE(base_job_id, job_id))))
            )
            FROM jobs
            WHERE job_id = %s
        """, (job_id,))
        cursor.execute("""
            SELECT 1
            FROM jobs current_job
            WHERE current_job.job_id = %s
              AND EXISTS (
                  SELECT 1
                  FROM jobs other_job
                  WHERE LOWER(BTRIM(COALESCE(other_job.base_job_id, other_job.job_id))) =
                        LOWER(BTRIM(COALESCE(current_job.base_job_id, current_job.job_id)))
                    AND LOWER(BTRIM(COALESCE(other_job.engagement_type, ''))) = LOWER(BTRIM(%s))
                    AND LOWER(BTRIM(COALESCE(other_job.year_end, ''))) = LOWER(BTRIM(%s))
                    AND other_job.job_id <> current_job.job_id
              )
        """, (job_id, engagement_type, year_end))
        if cursor.fetchone():
            return redirect(url_for(
                "edit_job", job_id=job_id,
                error="Another job already exists with this Job ID, Engagement Type and Year End."
            ))

        if not all([preparer_id, internal_reviewer_id, manager_reviewer_id, partner_reviewer_id]):
            return redirect(url_for("edit_job", job_id=job_id, error="All workflow assignments are required."))

        now = datetime.now()

        cursor.execute("""
            UPDATE jobs
            SET
                job_name = %s,
                description = %s,
                year_end = %s,
                date_of_el = %s,
                job_intake_date = %s,
                engagement_type = %s,
                priority = %s,
                management_company = %s,
                order_reference = %s,
                preparer_id = %s,
                internal_reviewer_id = %s,
                manager_reviewer_id = %s,
                partner_reviewer_id = %s,
                updated_at = %s
            WHERE job_id = %s
        """, (
            job_name,
            description,
            year_end,
            date_of_el,
            intake_date,
            engagement_type,
            priority,
            management_company,
            order_reference,
            int(preparer_id),
            int(internal_reviewer_id),
            int(manager_reviewer_id),
            int(partner_reviewer_id),
            now,
            job_id
        ))

        cursor.execute("""
            INSERT INTO wm_job_fees(job_id,quoted_fees,agreed_fees,invoiced_fees,updated_by,updated_at)
            VALUES (%s,0,%s,0,%s,CURRENT_TIMESTAMP)
            ON CONFLICT(job_id) DO UPDATE SET quoted_fees=0, agreed_fees=EXCLUDED.agreed_fees,
                invoiced_fees=0, updated_by=EXCLUDED.updated_by, updated_at=CURRENT_TIMESTAMP
        """, (job_id, fees_value, session["user_id"]))

        cursor.execute("""
            INSERT INTO wm_job_budgets(
                job_id, preparer_hours, reviewer_hours, manager_hours, partner_hours,
                total_budget_hours, updated_by, updated_at
            )
            VALUES (%s,%s,%s,%s,%s,%s,%s,CURRENT_TIMESTAMP)
            ON CONFLICT(job_id) DO UPDATE SET
                preparer_hours=EXCLUDED.preparer_hours,
                reviewer_hours=EXCLUDED.reviewer_hours,
                manager_hours=EXCLUDED.manager_hours,
                partner_hours=EXCLUDED.partner_hours,
                total_budget_hours=EXCLUDED.total_budget_hours,
                updated_by=EXCLUDED.updated_by,
                updated_at=CURRENT_TIMESTAMP
        """, (job_id, *budget_values, total_budget, session["user_id"]))

        # Keep the workflow table synchronized with the reviewer assignments.
        assignments = {
            "Preparer": int(preparer_id),
            "Internal Review": int(internal_reviewer_id),
            "Manager Review": int(manager_reviewer_id),
            "Partner Review": int(partner_reviewer_id)
        }

        for stage_name, assigned_user_id in assignments.items():
            cursor.execute("""
                UPDATE workflow
                SET assigned_to = %s, updated_at = %s
                WHERE job_id = %s AND stage = %s
            """, (assigned_user_id, now, job_id, stage_name))

        cursor.execute("""
            INSERT INTO workflow_history (
                job_id, stage, action, old_status, new_status, comment, updated_by
            )
            VALUES (%s, %s, %s, %s, %s, %s, %s)
        """, (
            job_id,
            "Admin",
            "Job Modified",
            job[10],
            job[10],
            "Job details and/or workflow assignments modified by Administrator.",
            session["user_id"]
        ))
        # Build a field-by-field change summary so recipients can see exactly what changed.
        def _display_change(value):
            if value is None or str(value).strip() == "":
                return "Not set"
            if hasattr(value, "strftime"):
                return value.strftime("%m/%d/%Y")
            return str(value)

        changes = []
        tracked_job_fields = [
            ("Job Name", job[1], job_name),
            ("Description", job[2], description),
            ("Year End", job[3], year_end),
            ("Date of EL", job[4], date_of_el),
            ("Job Intake Date", job[11], intake_date),
            ("Engagement Type", job[12], engagement_type),
            ("Priority", job[13], priority),
            ("Management Company", job[14], management_company),
            ("Order", job[15], order_reference),
        ]
        for field_label, old_value, new_value in tracked_job_fields:
            if _display_change(old_value) != _display_change(new_value):
                changes.append(f"- {field_label}: {_display_change(old_value)} -> {_display_change(new_value)}")

        old_fee_value = fee_row[0] if fee_row else 0
        if _display_change(old_fee_value) != _display_change(fees_value):
            changes.append(f"- Fees: {_display_change(old_fee_value)} -> {_display_change(fees_value)}")

        old_budget_values = budget_row or (0, 0, 0, 0, None)
        budget_labels = [
            "Preparation Budget Hours", "Internal Review Budget Hours",
            "Manager Review Budget Hours", "Partner Review Budget Hours",
            "Total Job Budget Hours"
        ]
        new_budget_values = (*budget_values, total_budget)
        for field_label, old_value, new_value in zip(budget_labels, old_budget_values, new_budget_values):
            if _display_change(old_value) != _display_change(new_value):
                changes.append(f"- {field_label}: {_display_change(old_value)} -> {_display_change(new_value)}")

        old_assignment_values = job[5:9]
        new_assignment_values = (int(preparer_id), int(internal_reviewer_id), int(manager_reviewer_id), int(partner_reviewer_id))
        assignment_labels = ["Preparer", "Internal Reviewer", "Manager Reviewer", "Partner Reviewer"]
        for field_label, old_id, new_id in zip(assignment_labels, old_assignment_values, new_assignment_values):
            if str(old_id or "") != str(new_id or ""):
                cursor.execute("SELECT full_name FROM users WHERE user_id=%s", (old_id,))
                old_user = cursor.fetchone()
                cursor.execute("SELECT full_name FROM users WHERE user_id=%s", (new_id,))
                new_user = cursor.fetchone()
                changes.append(
                    f"- {field_label}: {(old_user[0] if old_user else 'Not assigned')} -> "
                    f"{(new_user[0] if new_user else 'Not assigned')}"
                )

        if not changes:
            changes.append("- No tracked field values changed.")

        change_message = (
            f"Job {job_id} was updated by {session.get('full_name') or session.get('username') or 'an administrator'}.\n\n"
            "Changes made:\n" + "\n".join(changes)
        )
        # Notify both current and previous assignees; include the editor so the event is visible
        # in their own notification history as well.
        previous_assignees = [x for x in old_assignment_values if x is not None]
        notify_job_participants(
            cursor, job_id, "JOB_UPDATED", "Job details updated",
            change_message, session["user_id"],
            include_actor=True, extra_recipient_ids=previous_assignees
        )

        conn.commit()
        return redirect(url_for("all_jobs", success="Job updated successfully."))

    except Exception as e:
        conn.rollback()
        return redirect(url_for("edit_job", job_id=job_id, error=f"Unable to update job: {str(e)}"))

    finally:
        cursor.close()
        conn.close()

# ============================================================
# REASSIGN JOB - ADMIN ONLY
# ============================================================
@app.route("/jobs/<job_id>/reassign", methods=["GET", "POST"])
def reassign_job(job_id):

    if not is_logged_in() or not is_admin():
        return redirect(url_for("dashboard"))

    conn = get_connection()
    cursor = conn.cursor()

    try:

        # ----------------------------------------------------
        # JOB
        # ----------------------------------------------------
        cursor.execute("""
            SELECT
                job_id,
                base_job_id,
                job_name,
                description,
                year_end,
                date_of_el,
                preparer_id,
                internal_reviewer_id,
                manager_reviewer_id,
                partner_reviewer_id,
                current_stage,
                overall_status
            FROM jobs
            WHERE job_id = %s
        """, (job_id,))

        job = cursor.fetchone()

        if not job:
            return redirect(
                url_for(
                    "all_jobs",
                    error="Job not found."
                )
            )
        ensure_jobtime_tables(cursor)
        if job_is_closed(cursor, job_id):
            return redirect(url_for("job_details", job_id=job_id,
                                    error="This job is closed. Reopen it through the authorised closure process before reassignment."))

        # ----------------------------------------------------
        # ASSIGNEES
        # ----------------------------------------------------
        preparers = get_users_by_role("PREPARER")
        internal_reviewers = get_users_by_role(
            "INTERNAL_REVIEWER"
        )
        managers = get_users_by_role("MANAGER")
        partners = get_users_by_role("PARTNER")

        # ----------------------------------------------------
        # STAGE ROLE MAPPING
        # ----------------------------------------------------
        stage_roles = {
            "Preparer": (
                "PREPARER",
                preparers
            ),

            "Internal Review": (
                "INTERNAL_REVIEWER",
                internal_reviewers
            ),

            "Manager Review": (
                "MANAGER",
                managers
            ),

            "Partner Review": (
                "PARTNER",
                partners
            )
        }

        # ----------------------------------------------------
        # GET SELECTED STAGE
        # ----------------------------------------------------
        selected_stage = request.args.get(
            "stage",
            job[9]
        )

        if selected_stage not in stage_roles:

            selected_stage = "Preparer"

        # ----------------------------------------------------
        # POST
        # ----------------------------------------------------
        if request.method == "POST":

            selected_stage = request.form.get(
                "stage",
                ""
            ).strip()

            new_assignee_id = request.form.get(
                "new_assignee_id",
                ""
            ).strip()

            reason = request.form.get(
                "reason",
                ""
            ).strip()

            # -----------------------------------------------
            # VALID STAGE
            # -----------------------------------------------
            if selected_stage not in stage_roles:

                return render_template(
                    "reassign_job.html",
                    job=job,
                    preparers=preparers,
                    internal_reviewers=internal_reviewers,
                    managers=managers,
                    partners=partners,
                    selected_stage=selected_stage,
                    error="Invalid workflow stage."
                )

            required_role, candidates = stage_roles[
                selected_stage
            ]

            # -----------------------------------------------
            # REQUIRED ASSIGNEE
            # -----------------------------------------------
            if not new_assignee_id:

                return render_template(
                    "reassign_job.html",
                    job=job,
                    preparers=preparers,
                    internal_reviewers=internal_reviewers,
                    managers=managers,
                    partners=partners,
                    selected_stage=selected_stage,
                    error="Please select a new assignee."
                )

            try:

                new_assignee_id = int(
                    new_assignee_id
                )

            except ValueError:

                return render_template(
                    "reassign_job.html",
                    job=job,
                    preparers=preparers,
                    internal_reviewers=internal_reviewers,
                    managers=managers,
                    partners=partners,
                    selected_stage=selected_stage,
                    error="Invalid employee selected."
                )

            # -----------------------------------------------
            # REQUIRED REASON
            # -----------------------------------------------
            if not reason:

                return render_template(
                    "reassign_job.html",
                    job=job,
                    preparers=preparers,
                    internal_reviewers=internal_reviewers,
                    managers=managers,
                    partners=partners,
                    selected_stage=selected_stage,
                    error="Reason for reassignment is required."
                )

            # -----------------------------------------------
            # VALIDATE ASSIGNEE
            # -----------------------------------------------
            cursor.execute("""
                SELECT
                    u.user_id,
                    u.full_name
                FROM users u
                INNER JOIN user_roles ur
                    ON u.user_id = ur.user_id
                WHERE u.user_id = %s
                  AND u.active = TRUE
                  AND ur.role = %s
            """, (
                new_assignee_id,
                required_role
            ))

            new_user = cursor.fetchone()

            if not new_user:

                return render_template(
                    "reassign_job.html",
                    job=job,
                    preparers=preparers,
                    internal_reviewers=internal_reviewers,
                    managers=managers,
                    partners=partners,
                    selected_stage=selected_stage,
                    error=(
                        "Selected employee is not active "
                        "or does not have the required role."
                    )
                )

            # -----------------------------------------------
            # CURRENT WORKFLOW
            # -----------------------------------------------
            cursor.execute("""
                SELECT
                    workflow_id,
                    assigned_to,
                    status
                FROM workflow
                WHERE job_id = %s
                  AND stage = %s
                FOR UPDATE
            """, (
                job_id,
                selected_stage
            ))

            current_workflow = cursor.fetchone()

            if not current_workflow:

                return render_template(
                    "reassign_job.html",
                    job=job,
                    preparers=preparers,
                    internal_reviewers=internal_reviewers,
                    managers=managers,
                    partners=partners,
                    selected_stage=selected_stage,
                    error=(
                        "Workflow stage does not exist "
                        "for this job."
                    )
                )

            workflow_id = current_workflow[0]
            old_assignee_id = current_workflow[1]
            old_status = current_workflow[2]

            # -----------------------------------------------
            # OLD ASSIGNEE NAME
            # -----------------------------------------------
            cursor.execute("""
                SELECT full_name
                FROM users
                WHERE user_id = %s
            """, (old_assignee_id,))

            old_user = cursor.fetchone()

            old_assignee_name = (
                old_user[0]
                if old_user
                else "NIL"
            )

            new_assignee_name = new_user[1]

            # -----------------------------------------------
            # SAME PERSON
            # -----------------------------------------------
            if old_assignee_id == new_assignee_id:

                return render_template(
                    "reassign_job.html",
                    job=job,
                    preparers=preparers,
                    internal_reviewers=internal_reviewers,
                    managers=managers,
                    partners=partners,
                    selected_stage=selected_stage,
                    error=(
                        "The selected employee is already "
                        "assigned to this stage."
                    )
                )

            now = datetime.now()

            # -----------------------------------------------
            # UPDATE WORKFLOW
            #
            # ONLY ASSIGNEE CHANGES.
            #
            # STATUS REMAINS EXACTLY THE SAME.
            # -----------------------------------------------
            cursor.execute("""
                UPDATE workflow
                SET
                    assigned_to = %s,
                    updated_at = %s
                WHERE workflow_id = %s
            """, (
                new_assignee_id,
                now,
                workflow_id
            ))

            # -----------------------------------------------
            # UPDATE JOB MASTER ASSIGNMENT
            # -----------------------------------------------
            assignment_columns = {
                "Preparer": "preparer_id",
                "Internal Review": "internal_reviewer_id",
                "Manager Review": "manager_reviewer_id",
                "Partner Review": "partner_reviewer_id"
            }

            column_name = assignment_columns[
                selected_stage
            ]

            cursor.execute(
                f"""
                    UPDATE jobs
                    SET
                        {column_name} = %s,
                        updated_at = %s
                    WHERE job_id = %s
                """,
                (
                    new_assignee_id,
                    now,
                    job_id
                )
            )

            # -----------------------------------------------
            # HISTORY
            # -----------------------------------------------
            history_comment = (
                "Reassigned from "
                + old_assignee_name
                + " to "
                + new_assignee_name
                + ". Reason: "
                + reason
            )

            cursor.execute("""
                INSERT INTO workflow_history (
                    job_id,
                    stage,
                    action,
                    old_status,
                    new_status,
                    comment,
                    updated_by
                )
                VALUES (
                    %s,
                    %s,
                    %s,
                    %s,
                    %s,
                    %s,
                    %s
                )
            """, (
                job_id,
                selected_stage,
                "Reassigned",
                old_status,
                old_status,
                history_comment,
                session["user_id"]
            ))
            notify_job_participants(
                cursor, job_id, "JOB_REASSIGNED", "Workflow assignment changed",
                f"{selected_stage} for job {job_id} was reassigned from {old_assignee_name} to {new_assignee_name}. Reason: {reason}",
                session["user_id"]
            )

            conn.commit()

            return redirect(
                url_for(
                    "job_details",
                    job_id=job_id,
                    success=(
                        selected_stage
                        + " reassigned successfully."
                    )
                )
            )

        # ----------------------------------------------------
        # GET
        # ----------------------------------------------------
        return render_template(
            "reassign_job.html",
            job=job,
            preparers=preparers,
            internal_reviewers=internal_reviewers,
            managers=managers,
            partners=partners,
            selected_stage=selected_stage
        )

    except Exception as e:

        conn.rollback()

        return redirect(
            url_for(
                "job_details",
                job_id=job_id,
                error=(
                    "Unable to reassign job: "
                    + str(e)
                )
            )
        )

    finally:

        cursor.close()
        conn.close()

# ============================================================
# DELETE JOB - ADMIN ONLY
# ============================================================

@app.route("/jobs/delete/<job_id>", methods=["POST"])
def delete_job(job_id):

    if not is_logged_in() or not is_admin():
        return redirect(url_for("dashboard"))

    conn = get_connection()
    cursor = conn.cursor()
    ensure_jobtime_tables(cursor)
    conn.commit()

    try:
        if job_is_closed(cursor, job_id):
            conn.rollback()
            return redirect(url_for("all_jobs", error="A closed job cannot be deleted. Reopen it through the authorised process first."))
        cursor.execute("""
            SELECT job_id
            FROM jobs
            WHERE job_id = %s
            FOR UPDATE
        """, (job_id,))

        if not cursor.fetchone():
            conn.rollback()
            return redirect(url_for("all_jobs", error="Job not found."))

        # Remove all job-linked operational records in the same transaction.
        # This keeps the database consistent and avoids orphaned time/sign-off data.
        for table in (
            "wm_job_closure_history",
            "wm_job_edit_requests",
            "wm_time_entry_audit",
            "wm_job_signoff_audit",
            "wm_signoff_history",
            "wm_job_signoffs",
            "wm_time_entries",
            "wm_job_budgets",
            "wm_job_fees",
            "workflow_history",
            "workflow",
            "client_jobs",
        ):
            cursor.execute(f"DELETE FROM {table} WHERE job_id = %s", (job_id,))
        cursor.execute("DELETE FROM jobs WHERE job_id = %s", (job_id,))

        conn.commit()
        return redirect(url_for("all_jobs", success=f"Job {job_id} deleted successfully."))

    except Exception as e:
        conn.rollback()
        return redirect(url_for("all_jobs", error=f"Unable to delete job: {str(e)}"))

    finally:
        cursor.close()
        conn.close()


# ============================================================
# MY JOBS
# ============================================================

@app.route("/my-jobs")
def my_jobs():

    if not is_logged_in():
        return redirect(
            url_for("login")
        )

    # --------------------------------------------------------
    # Search
    # --------------------------------------------------------
    search = request.args.get(
        "search",
        ""
    ).strip()

    ensure_job_date_columns()

    conn = get_connection()
    cursor = conn.cursor()

    # Ensure additive workflow tables exist before reading budgets, fees and sign-offs.
    from job_time_management import ensure_tables
    ensure_tables(cursor)
    conn.commit()

    query = """
        SELECT
            j.job_id,
            j.job_name,
            j.year_end,
            j.date_of_el,
            j.current_stage,
            j.overall_status,
            w.status,
            w.comment,
            j.updated_at,
            COALESCE(b.total_budget_hours, 0),
            COALESCE(f.agreed_fees, 0),
            p.full_name,
            ir.full_name,
            mr.full_name,
            pr.full_name,
            (SELECT MAX(h.created_at)::date FROM workflow_history h WHERE h.job_id=j.job_id AND h.stage='Preparer' AND h.new_status='Completed'),
            (SELECT MAX(h.created_at)::date FROM workflow_history h WHERE h.job_id=j.job_id AND h.stage='Internal Review' AND h.new_status='Completed'),
            (SELECT MAX(h.created_at)::date FROM workflow_history h WHERE h.job_id=j.job_id AND h.stage='Manager Review' AND h.new_status='Completed'),
            (SELECT MAX(h.created_at)::date FROM workflow_history h WHERE h.job_id=j.job_id AND h.stage='Partner Review' AND h.new_status='Completed'),
            j.priority, j.management_company, j.order_reference, j.engagement_type,
            COALESCE(j.base_job_id, j.job_id),
            COALESCE(cc.contact_person, '-'),
            COALESCE(cc.contact_email, '-')

        FROM jobs j
        LEFT JOIN LATERAL (
            SELECT
                STRING_AGG(DISTINCT NULLIF(TRIM(CONCAT_WS(' ', NULLIF(TRIM(c.client_name), ''), NULLIF(TRIM(c.contact_person), ''))), ''), ', ') AS contact_person,
                STRING_AGG(DISTINCT NULLIF(TRIM(c.email), ''), ', ') AS contact_email
            FROM client_jobs cj
            JOIN clients c ON c.client_id = cj.client_id
            WHERE cj.job_id::text = j.job_id::text
              AND COALESCE(cj.active, TRUE) = TRUE
              AND COALESCE(c.active, TRUE) = TRUE
        ) cc ON TRUE

        INNER JOIN workflow w
            ON j.job_id = w.job_id
        LEFT JOIN users p ON j.preparer_id = p.user_id
        LEFT JOIN users ir ON j.internal_reviewer_id = ir.user_id
        LEFT JOIN users mr ON j.manager_reviewer_id = mr.user_id
        LEFT JOIN users pr ON j.partner_reviewer_id = pr.user_id
        LEFT JOIN wm_job_budgets b ON b.job_id = j.job_id
        LEFT JOIN wm_job_fees f ON f.job_id = j.job_id

        WHERE w.assigned_to = %s
    """

    parameters = [
        session["user_id"]
    ]

    # --------------------------------------------------------
    # Search Job ID / Job Name
    # --------------------------------------------------------
    if search:
        query += """
            AND (
                LOWER(j.job_id) LIKE LOWER(%s)
                OR LOWER(COALESCE(j.base_job_id, j.job_id)) LIKE LOWER(%s)
                OR LOWER(j.job_name) LIKE LOWER(%s)
                OR LOWER(COALESCE(j.management_company,'')) LIKE LOWER(%s)
                OR LOWER(COALESCE(j.order_reference,'')) LIKE LOWER(%s)
                OR LOWER(COALESCE(j.engagement_type,'')) LIKE LOWER(%s)
                OR COALESCE(j.year_end::text,'') ILIKE %s
            )
        """

        search_value = f"%{search}%"
        parameters.extend([search_value] * 7)

    # --------------------------------------------------------
    # Order
    # --------------------------------------------------------
    query += """
        ORDER BY j.updated_at DESC
    """

    cursor.execute(
        query,
        parameters
    )

    jobs = cursor.fetchall()

    cursor.close()
    conn.close()

    return render_template(
        "my_jobs.html",
        jobs=jobs,
        search=search
    )


# ============================================================
# JOB DETAILS
# ============================================================

@app.route("/jobs/<job_id>")
def job_details(job_id):

    if not is_logged_in():

        return redirect(
            url_for("login")
        )


    conn = get_connection()
    cursor = conn.cursor()
    ensure_jobtime_tables(cursor)
    conn.commit()

    # --------------------------------------------------------
    # JOB
    # --------------------------------------------------------

    cursor.execute("""
        SELECT
            j.job_id,
            j.job_name,
            j.description,
            j.current_stage,
            j.overall_status,
            j.created_at,
            j.updated_at,
            j.year_end,
            j.date_of_el,

            p.full_name,
            ir.full_name,
            mr.full_name,
            pr.full_name,
            j.priority,
            j.management_company,
            j.order_reference,
            j.engagement_type,
            j.job_intake_date,
            COALESCE(f.agreed_fees,0),
            b.total_budget_hours,
            COALESCE((SELECT SUM(te.hours) FROM wm_time_entries te
                      WHERE te.job_id=j.job_id
                        AND NOT EXISTS (SELECT 1 FROM users tu
                                        WHERE tu.user_id=te.user_id
                                          AND UPPER(COALESCE(tu.role,'')) IN ('ADMIN','SYSTEM ADMINISTRATOR'))),0),
            COALESCE(j.base_job_id, j.job_id),
            COALESCE(j.is_closed,FALSE)
        FROM jobs j
        LEFT JOIN wm_job_fees f ON f.job_id=j.job_id
        LEFT JOIN wm_job_budgets b ON b.job_id=j.job_id

        LEFT JOIN users p
            ON j.preparer_id = p.user_id

        LEFT JOIN users ir
            ON j.internal_reviewer_id = ir.user_id

        LEFT JOIN users mr
            ON j.manager_reviewer_id = mr.user_id

        LEFT JOIN users pr
            ON j.partner_reviewer_id = pr.user_id

        WHERE j.job_id = %s
    """, (job_id,))


    job = cursor.fetchone()


    if not job:

        cursor.close()
        conn.close()

        return redirect(
            url_for("dashboard")
        )


    # --------------------------------------------------------
    # WORKFLOW
    # --------------------------------------------------------

    cursor.execute("""
        SELECT
            w.workflow_id,
            w.stage,
            w.status,
            w.comment,
            w.started_at,
            w.completed_at,
            u.full_name

        FROM workflow w

        LEFT JOIN users u
            ON w.assigned_to = u.user_id

        WHERE w.job_id = %s

        ORDER BY
            CASE w.stage
                WHEN 'Admin' THEN 1
                WHEN 'Preparer' THEN 2
                WHEN 'Internal Review' THEN 3
                WHEN 'Manager Review' THEN 4
                WHEN 'Partner Review' THEN 5
                ELSE 6
            END
    """, (job_id,))


    workflow = cursor.fetchall()


    # --------------------------------------------------------
    # HISTORY
    # --------------------------------------------------------

    cursor.execute("""
        SELECT
            h.stage,
            h.action,
            h.old_status,
            h.new_status,
            h.comment,
            h.created_at,
            u.full_name

        FROM workflow_history h

        LEFT JOIN users u
            ON h.updated_by = u.user_id

        WHERE h.job_id = %s

        ORDER BY h.created_at DESC
        LIMIT 1
    """, (job_id,))


    history = cursor.fetchall()


    # --------------------------------------------------------
    # CURRENT WORKFLOW ASSIGNMENT
    # --------------------------------------------------------

    cursor.execute("""
        SELECT
            workflow_id,
            assigned_to,
            status,
            comment

        FROM workflow

        WHERE job_id = %s
        AND stage = %s
    """, (
        job_id,
        job[3]
    ))


    current_workflow = cursor.fetchone()


    cursor.execute("""
        CREATE TABLE IF NOT EXISTS wm_stage_expected_dates (
            job_id VARCHAR(120) NOT NULL,
            stage VARCHAR(40) NOT NULL CHECK (stage IN ('Preparation','Internal Review','Manager Review','Partner Review')),
            expected_completion_date DATE NOT NULL,
            updated_by INTEGER,
            updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            reason TEXT,
            PRIMARY KEY (job_id, stage)
        )
    """)
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS wm_stage_expected_date_history (
            history_id BIGSERIAL PRIMARY KEY,
            job_id VARCHAR(120) NOT NULL,
            stage VARCHAR(40) NOT NULL CHECK (stage IN ('Preparation','Internal Review','Manager Review','Partner Review')),
            old_expected_date DATE,
            new_expected_date DATE NOT NULL,
            reason TEXT NOT NULL,
            updated_by INTEGER,
            updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    cursor.execute("""
        SELECT stage, expected_completion_date, updated_by, updated_at, reason
        FROM wm_stage_expected_dates WHERE job_id=%s
    """, (job_id,))
    expected_dates = {r[0]: r[1:] for r in cursor.fetchall()}
    cursor.execute("""
        SELECT h.stage, h.old_expected_date, h.new_expected_date, h.reason,
               h.updated_at, u.full_name
        FROM wm_stage_expected_date_history h
        LEFT JOIN users u ON u.user_id=h.updated_by
        WHERE h.job_id=%s
        ORDER BY h.updated_at DESC, h.history_id DESC
    """, (job_id,))
    expected_date_history = cursor.fetchall()
    cursor.execute("""
        SELECT preparer_id, internal_reviewer_id, manager_reviewer_id, partner_reviewer_id
        FROM jobs WHERE job_id=%s
    """, (job_id,))
    assignment_ids_row = cursor.fetchone() or (None, None, None, None)
    stage_assignment_ids = {
        "Preparation": assignment_ids_row[0],
        "Internal Review": assignment_ids_row[1],
        "Manager Review": assignment_ids_row[2],
        "Partner Review": assignment_ids_row[3],
    }

    # Expected-date history is private to the assigned employee for
    # Preparation and Internal Review. Admin, Manager and Partner can
    # review the complete job history.
    viewer_roles = {str(role).strip().upper() for role in (session.get("roles") or [])}
    can_view_all_expected_date_history = bool(
        viewer_roles.intersection({"ADMIN", "MANAGER", "PARTNER"})
    )
    if not can_view_all_expected_date_history:
        viewer_id = str(session.get("user_id"))
        expected_date_history = [
            row for row in expected_date_history
            if str(stage_assignment_ids.get(row[0])) == viewer_id
        ]

    cursor.close()
    conn.close()


    can_update = False

    current_status = None

    current_comment = None


    if current_workflow:

        current_status = current_workflow[2]

        current_comment = current_workflow[3]

        if current_workflow[1] == session["user_id"]:

            can_update = True

    return render_template(
        "job_details.html",
        job=job,
        workflow=workflow,
        history=history,
        can_update=can_update,
        current_status=current_status,
        current_comment=current_comment,
        expected_dates=expected_dates,
        expected_date_history=expected_date_history,
        stage_assignment_ids=stage_assignment_ids,
        is_closed=bool(job[22])
    )





@app.route("/jobs/<job_id>/expected-completion", methods=["POST"])
def update_expected_completion(job_id):
    if not is_logged_in():
        return redirect(url_for("login"))

    conn_check = get_connection()
    cur_check = conn_check.cursor()
    ensure_jobtime_tables(cur_check)
    frozen = job_is_closed(cur_check, job_id)
    cur_check.close()
    conn_check.close()
    if frozen:
        return redirect(url_for("job_details", job_id=job_id,
                                error="This job is closed. Reopen it through the authorised closure process before changing workflow dates."))

    stage = request.form.get("stage", "").strip()
    date_value = request.form.get("expected_completion_date", "").strip()
    reason = request.form.get("reason", "").strip()
    stage_columns = {
        "Preparation": "preparer_id",
        "Internal Review": "internal_reviewer_id",
        "Manager Review": "manager_reviewer_id",
        "Partner Review": "partner_reviewer_id",
    }
    if stage not in stage_columns:
        flash("Please select a valid workflow stage.", "error")
        return redirect(url_for("job_details", job_id=job_id))

    try:
        expected_date = datetime.strptime(date_value, "%Y-%m-%d").date()
    except ValueError:
        flash("Please enter a valid expected completion date.", "error")
        return redirect(url_for("job_details", job_id=job_id))

    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS wm_stage_expected_dates (
                job_id VARCHAR(120) NOT NULL,
                stage VARCHAR(40) NOT NULL,
                expected_completion_date DATE NOT NULL,
                updated_by INTEGER,
                updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                reason TEXT,
                PRIMARY KEY (job_id, stage)
            )
        """)
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS wm_stage_expected_date_history (
                history_id BIGSERIAL PRIMARY KEY,
                job_id VARCHAR(120) NOT NULL,
                stage VARCHAR(40) NOT NULL,
                old_expected_date DATE,
                new_expected_date DATE NOT NULL,
                reason TEXT NOT NULL,
                updated_by INTEGER,
                updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
        """)
        cursor.execute(f"""
            SELECT {stage_columns[stage]}
            FROM jobs WHERE job_id=%s
        """, (job_id,))
        assignment = cursor.fetchone()
        if not assignment:
            conn.rollback()
            flash("Job not found.", "error")
            return redirect(url_for("dashboard"))
        is_assigned = str(assignment[0]) == str(session["user_id"])
        if not is_assigned and "ADMIN" not in get_current_user_roles():
            conn.rollback()
            flash("Only the employee assigned to this stage or an Admin can update its expected date.", "error")
            return redirect(url_for("job_details", job_id=job_id))

        cursor.execute("""
            SELECT expected_completion_date
            FROM wm_stage_expected_dates
            WHERE job_id=%s AND stage=%s
            FOR UPDATE
        """, (job_id, stage))
        old_row = cursor.fetchone()
        old_date = old_row[0] if old_row else None
        if old_date != expected_date and not reason:
            conn.rollback()
            flash("A reason is required when entering or changing an expected completion date.", "error")
            return redirect(url_for("job_details", job_id=job_id))
        if old_date != expected_date:
            cursor.execute("""
                INSERT INTO wm_stage_expected_dates
                    (job_id, stage, expected_completion_date, updated_by, updated_at, reason)
                VALUES (%s,%s,%s,%s,CURRENT_TIMESTAMP,%s)
                ON CONFLICT (job_id, stage) DO UPDATE SET
                    expected_completion_date=EXCLUDED.expected_completion_date,
                    updated_by=EXCLUDED.updated_by,
                    updated_at=CURRENT_TIMESTAMP,
                    reason=EXCLUDED.reason
            """, (job_id, stage, expected_date, session["user_id"], reason))
            cursor.execute("""
                INSERT INTO wm_stage_expected_date_history
                    (job_id, stage, old_expected_date, new_expected_date, reason, updated_by)
                VALUES (%s,%s,%s,%s,%s,%s)
            """, (job_id, stage, old_date, expected_date, reason, session["user_id"]))
        conn.commit()
        if old_date != expected_date:
            flash("Expected completion date saved and change history recorded.", "success")
        else:
            flash("The expected completion date is unchanged.", "info")
    except Exception:
        conn.rollback()
        raise
    finally:
        cursor.close()
        conn.close()
    return redirect(url_for("job_details", job_id=job_id))


# ============================================================
# UPDATE WORKFLOW STATUS
# ============================================================

@app.route(
    "/jobs/<job_id>/workflow/update",
    methods=["POST"]
)
def update_workflow(job_id):

    if not is_logged_in():

        return redirect(
            url_for("login")
        )


    new_status = request.form.get(
        "status",
        ""
    ).strip()


    comment = request.form.get(
        "comment",
        ""
    ).strip()


    allowed_statuses = [
        "Pending",
        "In Progress",
        "Completed"
    ]


    if new_status not in allowed_statuses:

        return redirect(
            url_for(
                "job_details",
                job_id=job_id
            )
        )


    # --------------------------------------------------------
    # Pending requires comment
    # --------------------------------------------------------

    if new_status == "Pending" and not comment:

        return redirect(
            url_for(
                "job_details",
                job_id=job_id,
                error=(
                    "Pending reason/comment is mandatory."
                )
            )
        )


    if not comment:

        comment = "NIL"


    conn = get_connection()
    cursor = conn.cursor()
    ensure_jobtime_tables(cursor)
    conn.commit()

    try:

        # ----------------------------------------------------
        # Get job
        # ----------------------------------------------------

        cursor.execute("""
            SELECT
                current_stage,
                overall_status,
                COALESCE(is_closed,FALSE)

            FROM jobs

            WHERE job_id = %s

            FOR UPDATE
        """, (job_id,))


        job = cursor.fetchone()


        if not job:

            conn.rollback()

            cursor.close()
            conn.close()

            return redirect(
                url_for("dashboard")
            )


        current_stage = job[0]
        if bool(job[2]):
            conn.rollback()
            cursor.close()
            conn.close()
            return redirect(url_for("job_details", job_id=job_id,
                                    error="This job is closed. A Partner or System Administrator must formally reopen it before workflow changes are allowed."))

        # A job cannot reach the final Completed workflow status until all four
        # mandatory workstream sign-offs have been recorded as Completed.
        if new_status == "Completed" and current_stage == "Partner Review":
            required_signoffs = ("PREPARER", "INTERNAL_REVIEWER", "MANAGER", "PARTNER")
            cursor.execute("SELECT stage,status FROM wm_job_signoffs WHERE job_id=%s", (job_id,))
            signoff_status_map = {str(r[0]).upper(): str(r[1]).strip().lower() for r in cursor.fetchall()}
            missing_signoffs = [x for x in required_signoffs if signoff_status_map.get(x) != "completed"]
            if missing_signoffs:
                labels = {
                    "PREPARER": "Preparation",
                    "INTERNAL_REVIEWER": "Internal Review",
                    "MANAGER": "Manager Review",
                    "PARTNER": "Partner Review"
                }
                missing_text = ", ".join(labels[x] for x in missing_signoffs)
                conn.rollback()
                cursor.close()
                conn.close()
                return redirect(url_for("job_details", job_id=job_id,
                                        error="Job cannot be marked Completed. Mandatory workstream sign-offs are outstanding: " + missing_text))


        # ----------------------------------------------------
        # Cannot update completed job
        # ----------------------------------------------------

        if current_stage == "Completed":

            conn.rollback()

            cursor.close()
            conn.close()

            return redirect(
                url_for(
                    "job_details",
                    job_id=job_id,
                    error="This job is already completed."
                )
            )


        # ----------------------------------------------------
        # Get current workflow
        # ----------------------------------------------------

        cursor.execute("""
            SELECT
                workflow_id,
                assigned_to,
                status

            FROM workflow

            WHERE job_id = %s
            AND stage = %s

            FOR UPDATE
        """, (
            job_id,
            current_stage
        ))


        current_workflow = cursor.fetchone()


        if not current_workflow:

            conn.rollback()

            cursor.close()
            conn.close()

            return redirect(
                url_for(
                    "job_details",
                    job_id=job_id,
                    error="Current workflow stage not found."
                )
            )


        workflow_id = current_workflow[0]
        assigned_to = current_workflow[1]
        old_status = current_workflow[2]


        # ----------------------------------------------------
        # Authorization
        # ----------------------------------------------------

        if assigned_to != session["user_id"]:

            conn.rollback()

            cursor.close()
            conn.close()

            return redirect(
                url_for(
                    "job_details",
                    job_id=job_id,
                    error=(
                        "You are not authorized "
                        "to update this stage."
                    )
                )
            )


        now = datetime.now()


        # ====================================================
        # PENDING
        # ====================================================

        if new_status == "Pending":

            cursor.execute("""
                UPDATE workflow

                SET
                    status = %s,
                    comment = %s,
                    updated_at = %s

                WHERE workflow_id = %s
            """, (
                "Pending",
                comment,
                now,
                workflow_id
            ))


            cursor.execute("""
                UPDATE jobs

                SET
                    overall_status = 'Pending',
                    updated_at = %s

                WHERE job_id = %s
            """, (
                now,
                job_id
            ))


        # ====================================================
        # IN PROGRESS
        # ====================================================

        elif new_status == "In Progress":

            cursor.execute("""
                UPDATE workflow

                SET
                    status = %s,
                    comment = %s,
                    updated_at = %s

                WHERE workflow_id = %s
            """, (
                "In Progress",
                comment,
                now,
                workflow_id
            ))


            cursor.execute("""
                UPDATE jobs

                SET
                    overall_status = 'In Progress',
                    updated_at = %s

                WHERE job_id = %s
            """, (
                now,
                job_id
            ))


        # ====================================================
        # COMPLETED
        # ====================================================

        elif new_status == "Completed":

            cursor.execute("""
                UPDATE workflow

                SET
                    status = %s,
                    comment = %s,
                    completed_at = %s,
                    updated_at = %s

                WHERE workflow_id = %s
            """, (
                "Completed",
                comment,
                now,
                now,
                workflow_id
            ))


            # ------------------------------------------------
            # Determine next stage
            # ------------------------------------------------

            stage_index = STAGES.index(
                current_stage
            )


            if stage_index == len(STAGES) - 1:

                # ============================================
                # PARTNER COMPLETED
                # ============================================

                cursor.execute("""
                    UPDATE jobs

                    SET
                        current_stage = 'Completed',
                        overall_status = 'Completed',
                        updated_at = %s

                    WHERE job_id = %s
                """, (
                    now,
                    job_id
                ))


            else:

                next_stage = STAGES[
                    stage_index + 1
                ]


                # Admin should never be a next stage
                if next_stage == "Admin":

                    raise Exception(
                        "Invalid workflow sequence."
                    )


                # --------------------------------------------
                # Activate next stage
                # --------------------------------------------

                cursor.execute("""
                    UPDATE workflow

                    SET
                        status = 'In Progress',
                        started_at = %s,
                        updated_at = %s

                    WHERE job_id = %s
                    AND stage = %s
                """, (
                    now,
                    now,
                    job_id,
                    next_stage
                ))


                cursor.execute("""
                    UPDATE jobs

                    SET
                        current_stage = %s,
                        overall_status = 'In Progress',
                        updated_at = %s

                    WHERE job_id = %s
                """, (
                    next_stage,
                    now,
                    job_id
                ))


        # ----------------------------------------------------
        # HISTORY
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO workflow_history (
                job_id,
                stage,
                action,
                old_status,
                new_status,
                comment,
                updated_by
            )
            VALUES (
                %s, %s, %s,
                %s, %s, %s, %s
            )
        """, (
            job_id,
            current_stage,
            "Status Update",
            old_status,
            new_status,
            comment,
            session["user_id"]
        ))


        notify_stage_update(
            cursor, job_id, current_stage, new_status, comment, session["user_id"]
        )
        conn.commit()


        cursor.close()
        conn.close()


        return redirect(
            url_for(
                "job_details",
                job_id=job_id,
                success="Workflow updated successfully."
            )
        )


    except Exception as e:

        conn.rollback()

        cursor.close()
        conn.close()

        return redirect(
            url_for(
                "job_details",
                job_id=job_id,
                error=f"Unable to update workflow: {str(e)}"
            )
        )


# ============================================================
# SEND JOB BACK TO EARLIER STAGE
# ============================================================

@app.route(
    "/jobs/<job_id>/workflow/send-back",
    methods=["POST"]
)
def send_back_job(job_id):

    if not is_logged_in():

        return redirect(
            url_for("login")
        )


    target_stage = request.form.get(
        "target_stage",
        ""
    ).strip()


    reason = request.form.get(
        "reason",
        ""
    ).strip()


    # --------------------------------------------------------
    # Mandatory reason
    # --------------------------------------------------------

    if not reason:

        return redirect(
            url_for(
                "job_details",
                job_id=job_id,
                error="Send Back reason is mandatory."
            )
        )


    # --------------------------------------------------------
    # Allowed backward movements
    # --------------------------------------------------------

    allowed_back_stages = {

        "Internal Review": [
            "Preparer"
        ],

        "Manager Review": [
            "Preparer",
            "Internal Review"
        ],

        "Partner Review": [
            "Preparer",
            "Internal Review",
            "Manager Review"
        ]

    }


    conn = get_connection()
    cursor = conn.cursor()
    ensure_jobtime_tables(cursor)
    conn.commit()

    try:

        # ----------------------------------------------------
        # Get current job
        # ----------------------------------------------------

        cursor.execute("""
            SELECT
                current_stage,
                overall_status,
                COALESCE(is_closed,FALSE)

            FROM jobs

            WHERE job_id = %s

            FOR UPDATE
        """, (job_id,))


        job = cursor.fetchone()


        if not job:

            conn.rollback()

            cursor.close()
            conn.close()

            return redirect(
                url_for("dashboard")
            )


        current_stage = job[0]
        if bool(job[2]):
            conn.rollback()
            cursor.close()
            conn.close()
            return redirect(url_for("job_details", job_id=job_id,
                                    error="This job is closed. A Partner or System Administrator must formally reopen it before workflow changes are allowed."))


        # ----------------------------------------------------
        # Check whether Send Back is allowed
        # ----------------------------------------------------

        allowed_targets = allowed_back_stages.get(
            current_stage,
            []
        )


        if target_stage not in allowed_targets:

            conn.rollback()

            cursor.close()
            conn.close()

            return redirect(
                url_for(
                    "job_details",
                    job_id=job_id,
                    error=(
                        "This stage cannot be sent "
                        "back to the selected stage."
                    )
                )
            )


        # ----------------------------------------------------
        # Get current workflow
        # ----------------------------------------------------

        cursor.execute("""
            SELECT
                workflow_id,
                assigned_to,
                status

            FROM workflow

            WHERE job_id = %s
            AND stage = %s

            FOR UPDATE
        """, (
            job_id,
            current_stage
        ))


        current_workflow = cursor.fetchone()


        if not current_workflow:

            conn.rollback()

            cursor.close()
            conn.close()

            return redirect(
                url_for(
                    "job_details",
                    job_id=job_id,
                    error="Current workflow stage not found."
                )
            )


        current_workflow_id = current_workflow[0]

        current_assigned_to = current_workflow[1]

        old_status = current_workflow[2]


        # ----------------------------------------------------
        # Only current stage assignee can send back
        # ----------------------------------------------------

        if current_assigned_to != session["user_id"]:

            conn.rollback()

            cursor.close()
            conn.close()

            return redirect(
                url_for(
                    "job_details",
                    job_id=job_id,
                    error=(
                        "You are not authorized "
                        "to send back this job."
                    )
                )
            )


        now = datetime.now()


        # ----------------------------------------------------
        # Mark current stage as Sent Back
        # ----------------------------------------------------

        cursor.execute("""
            UPDATE workflow

            SET
                status = 'Sent Back',
                comment = %s,
                updated_at = %s

            WHERE workflow_id = %s
        """, (
            reason,
            now,
            current_workflow_id
        ))


        # ----------------------------------------------------
        # Activate target stage
        # ----------------------------------------------------

        cursor.execute("""
            SELECT
                workflow_id,
                assigned_to,
                status

            FROM workflow

            WHERE job_id = %s
            AND stage = %s

            FOR UPDATE
        """, (
            job_id,
            target_stage
        ))


        target_workflow = cursor.fetchone()


        if not target_workflow:

            raise Exception(
                "Target workflow stage not found."
            )


        target_workflow_id = target_workflow[0]


        # ----------------------------------------------------
        # Target stage becomes In Progress
        # ----------------------------------------------------

        cursor.execute("""
            UPDATE workflow

            SET
                status = 'In Progress',
                comment = %s,
                started_at = %s,
                completed_at = NULL,
                updated_at = %s

            WHERE workflow_id = %s
        """, (
            "Sent back for correction: " + reason,
            now,
            now,
            target_workflow_id
        ))


        # ----------------------------------------------------
        # Change current job stage
        # ----------------------------------------------------

        cursor.execute("""
            UPDATE jobs

            SET
                current_stage = %s,
                overall_status = 'In Progress',
                updated_at = %s

            WHERE job_id = %s
        """, (
            target_stage,
            now,
            job_id
        ))


        # ----------------------------------------------------
        # Add history - Send Back
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO workflow_history (
                job_id,
                stage,
                action,
                old_status,
                new_status,
                comment,
                updated_by
            )
            VALUES (
                %s, %s, %s,
                %s, %s, %s, %s
            )
        """, (
            job_id,
            current_stage,
            "Sent Back",
            old_status,
            "Sent Back",
            (
                "Sent back to "
                + target_stage
                + ": "
                + reason
            ),
            session["user_id"]
        ))


        # ----------------------------------------------------
        # Add history - Target stage restarted
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO workflow_history (
                job_id,
                stage,
                action,
                old_status,
                new_status,
                comment,
                updated_by
            )
            VALUES (
                %s, %s, %s,
                %s, %s, %s, %s
            )
        """, (
            job_id,
            target_stage,
            "Rework Started",
            target_workflow[2],
            "In Progress",
            (
                "Rework required due to "
                + current_stage
                + ": "
                + reason
            ),
            session["user_id"]
        ))


        conn.commit()


        cursor.close()
        conn.close()


        return redirect(
            url_for(
                "job_details",
                job_id=job_id,
                success=(
                    "Job sent back to "
                    + target_stage
                    + " successfully."
                )
            )
        )


    except Exception as e:

        conn.rollback()

        cursor.close()
        conn.close()

        return redirect(
            url_for(
                "job_details",
                job_id=job_id,
                error=(
                    f"Unable to send back job: {str(e)}"
                )
            )
        )

# ============================================================
# CREATE JOB
# ============================================================


def generate_internal_job_id(cursor, visible_job_id):
    """Keep the visible/base ID while allocating a unique internal key for child-table relationships."""
    cursor.execute("SELECT job_id FROM jobs WHERE job_id = %s", (visible_job_id,))
    if not cursor.fetchone():
        return visible_job_id
    suffix = 2
    while True:
        candidate = f"{visible_job_id}-{suffix}"
        cursor.execute("SELECT 1 FROM jobs WHERE job_id = %s", (candidate,))
        if not cursor.fetchone():
            return candidate
        suffix += 1



def normalize_catalog_year_end(value):
    if isinstance(value, (datetime, date)):
        return value.strftime("%m/%d/%Y")
    text_value = str(value or "").strip()
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%m-%d-%Y"):
        try:
            return datetime.strptime(text_value[:10], fmt).strftime("%m/%d/%Y")
        except ValueError:
            pass
    return re.sub(r"\\s*[-–/]\\s*", " - ", text_value)


# ============================================================
# CLIENT / JOB MASTER CATALOG
# Stores reusable identity fields only; operational job creation
# continues to use the existing jobs table.
# ============================================================
def ensure_job_catalog_table(cursor):
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS wm_job_catalog (
            catalog_id BIGSERIAL PRIMARY KEY,
            job_id VARCHAR(100) NOT NULL,
            job_name TEXT NOT NULL,
            engagement_type VARCHAR(100) NOT NULL,
            year_end VARCHAR(50) NOT NULL,
            created_by INTEGER,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    cursor.execute("""
        CREATE UNIQUE INDEX IF NOT EXISTS uq_wm_job_catalog_identity
        ON wm_job_catalog (LOWER(TRIM(job_id)), LOWER(TRIM(job_name)),
                           LOWER(TRIM(engagement_type)), LOWER(TRIM(year_end)))
    """)

def can_manage_job_catalog():
    return is_logged_in() and ("ADMIN" in {str(r).upper() for r in session.get("roles", [])}
                               or menu_allowed("job_catalog"))

@app.route("/client-job-master", methods=["GET", "POST"])
def client_job_master():
    if not can_manage_job_catalog():
        return redirect(url_for("dashboard"))
    conn = get_connection()
    cur = conn.cursor()
    message = error = None
    try:
        ensure_job_catalog_table(cur)
        if request.method == "POST":
            job_id = request.form.get("job_id", "").strip()
            job_name = request.form.get("job_name", "").strip()
            engagement = request.form.get("engagement_type", "").strip()
            year_end = normalize_catalog_year_end(request.form.get("year_end", ""))
            if not all([job_id, job_name, engagement, year_end]):
                error = "All four fields are required."
            else:
                cur.execute("""
                    SELECT 1 FROM wm_job_catalog
                    WHERE LOWER(TRIM(job_id))=LOWER(TRIM(%s))
                      AND LOWER(TRIM(job_name))=LOWER(TRIM(%s))
                      AND LOWER(TRIM(engagement_type))=LOWER(TRIM(%s))
                      AND LOWER(TRIM(year_end))=LOWER(TRIM(%s))
                    LIMIT 1
                """, (job_id, job_name, engagement, year_end))
                duplicate_master = cur.fetchone()
                cur.execute("""
                    SELECT 1 FROM jobs
                    WHERE LOWER(TRIM(COALESCE(base_job_id, job_id)))=LOWER(TRIM(%s))
                      AND LOWER(TRIM(job_name))=LOWER(TRIM(%s))
                      AND LOWER(TRIM(engagement_type))=LOWER(TRIM(%s))
                      AND LOWER(TRIM(CASE WHEN year_end::text ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}$' THEN TO_CHAR(TO_DATE(year_end::text,'YYYY-MM-DD'),'MM/DD/YYYY') ELSE year_end::text END))=LOWER(TRIM(%s))
                    LIMIT 1
                """, (job_id, job_name, engagement, year_end))
                duplicate_jobs = cur.fetchone()
                if duplicate_master or duplicate_jobs:
                    error = "This exact combination of Job ID, Job Name, Engagement Type and Year End already exists."
                else:
                    cur.execute("""
                        INSERT INTO wm_job_catalog(job_id,job_name,engagement_type,year_end,created_by)
                        VALUES (%s,%s,%s,%s,%s)
                    """, (job_id, job_name, engagement, year_end, session.get("user_id")))
                    conn.commit()
                    message = "Client / Job details saved successfully."
        cur.execute("""
            SELECT catalog_id,job_id,job_name,engagement_type,year_end,created_at
            FROM wm_job_catalog
            ORDER BY created_at DESC,catalog_id DESC
        """)
        catalog_rows = cur.fetchall()
    except Exception as exc:
        conn.rollback()
        error = error or f"Unable to save or load Client / Job Master: {exc}"
        catalog_rows = []
    finally:
        cur.close(); conn.close()
    return render_template("client_job_master.html", rows=catalog_rows, message=message, error=error)

@app.route("/client-job-master/template")
def client_job_master_template():
    if not can_manage_job_catalog():
        return redirect(url_for("dashboard"))
    wb = Workbook()
    ws = wb.active
    ws.title = "Client Job Master"
    ws.append(["Job ID", "Job Name", "Engagement Type", "Year End"])
    ws.append(["AUD-001", "Example Association, Inc.", "Audit", "12/31/2025"])
    output = BytesIO()
    wb.save(output); output.seek(0)
    return send_file(output, as_attachment=True, download_name="Client_Job_Master_Template.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/client-job-master/bulk-upload", methods=["POST"])
def client_job_master_bulk_upload():
    if not can_manage_job_catalog():
        return redirect(url_for("dashboard"))
    upload = request.files.get("excel_file")
    if not upload or not upload.filename.lower().endswith(".xlsx"):
        return redirect(url_for("client_job_master", error="Please select an .xlsx file."))
    try:
        wb = load_workbook(upload, data_only=True)
        ws = wb.active
        headers = [str(c.value or "").strip().lower() for c in ws[1]]
        required = ["job id", "job name", "engagement type", "year end"]
        if not all(h in headers for h in required):
            return redirect(url_for("client_job_master", error="Excel headers must be: Job ID, Job Name, Engagement Type, Year End."))
        idx = {h: headers.index(h) for h in required}
        conn = get_connection(); cur = conn.cursor(); ensure_job_catalog_table(cur)
        inserted = skipped = 0
        seen = set()
        for values in ws.iter_rows(min_row=2, values_only=True):
            vals = [str(values[idx[h]] or "").strip() for h in required]
            if len(vals) == 4:
                vals[3] = normalize_catalog_year_end(values[idx["year end"]])
            if not all(vals):
                skipped += 1; continue
            key = tuple(v.casefold() for v in vals)
            if key in seen:
                skipped += 1; continue
            seen.add(key)
            cur.execute("""
                SELECT 1 FROM wm_job_catalog
                WHERE LOWER(TRIM(job_id))=LOWER(TRIM(%s))
                  AND LOWER(TRIM(job_name))=LOWER(TRIM(%s))
                  AND LOWER(TRIM(engagement_type))=LOWER(TRIM(%s))
                  AND LOWER(TRIM(year_end))=LOWER(TRIM(%s))
                UNION ALL
                SELECT 1 FROM jobs
                WHERE LOWER(TRIM(COALESCE(base_job_id,job_id)))=LOWER(TRIM(%s))
                  AND LOWER(TRIM(job_name))=LOWER(TRIM(%s))
                  AND LOWER(TRIM(engagement_type))=LOWER(TRIM(%s))
                  AND LOWER(TRIM(CASE WHEN year_end::text ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}$' THEN TO_CHAR(TO_DATE(year_end::text,'YYYY-MM-DD'),'MM/DD/YYYY') ELSE year_end::text END))=LOWER(TRIM(%s))
                LIMIT 1
            """, (*vals,*vals))
            if cur.fetchone():
                skipped += 1; continue
            cur.execute("INSERT INTO wm_job_catalog(job_id,job_name,engagement_type,year_end,created_by) VALUES (%s,%s,%s,%s,%s)",
                        (*vals,session.get("user_id")))
            inserted += 1
        conn.commit(); cur.close(); conn.close()
        return redirect(url_for("client_job_master", success=f"Imported {inserted} row(s); skipped {skipped} duplicate or incomplete row(s)."))
    except Exception as exc:
        try: conn.rollback(); cur.close(); conn.close()
        except Exception: pass
        return redirect(url_for("client_job_master", error=f"Bulk upload failed: {exc}"))

@app.route("/client-job-master/suggestions")
def client_job_master_suggestions():
    if not is_logged_in():
        return {"suggestions": []}, 401
    term = request.args.get("q","").strip()
    if not term:
        return {"suggestions": []}
    conn=get_connection(); cur=conn.cursor()
    try:
        ensure_job_catalog_table(cur)
        cur.execute("""
            SELECT job_id,job_name,engagement_type,year_end
            FROM wm_job_catalog
            WHERE job_id ILIKE %s OR job_name ILIKE %s
            ORDER BY job_id,job_name LIMIT 15
        """,(f"%{term}%",f"%{term}%"))
        rows=cur.fetchall()
        return {"suggestions":[{"job_id":r[0],"job_name":r[1],"engagement_type":r[2],"year_end":r[3]} for r in rows]}
    finally:
        cur.close(); conn.close()



@app.route("/workflow/chart-details")
def workflow_chart_detail():
    if not is_logged_in():
        return redirect(url_for("login"))
    roles = {str(r).upper() for r in session.get("roles", [])}
    if not ({"ADMIN","MANAGER","PARTNER"} & roles):
        return redirect(url_for("dashboard"))
    chart = request.args.get("chart","").strip()
    stage = request.args.get("stage","").strip()
    status = request.args.get("status","").strip()
    engagement = request.args.get("engagement","").strip()
    month = request.args.get("month","").strip()
    stage_status = request.args.get("stage_status","").strip()
    allowed = {"stage_status","stage_fees","role_hours","job_status","completion_month","engagement"}
    if chart not in allowed:
        return redirect(url_for("jobtime.reports"))
    title_map = {"stage_status":"Workflow Stage Status Details","stage_fees":"Workflow Stage Fee Details",
                 "role_hours":"Time Utilisation Details","job_status":"Job Status Details",
                 "completion_month":"Monthly Stage Completion Details","engagement":"Engagement Mix Details"}
    conn=get_connection(); cur=conn.cursor()
    try:
        ensure_jobtime_tables(cur)
        where=[]; params=[]
        if stage and chart in ("stage_status", "stage_fees"):
            stage_code = {"Preparation":"PREPARER", "Internal Review":"INTERNAL_REVIEWER",
                          "Manager Review":"MANAGER", "Partner Review":"PARTNER"}.get(stage, stage.upper().replace(" ", "_"))
            workflow_stage = {"Preparation":"Preparer", "Internal Review":"Internal Review",
                              "Manager Review":"Manager Review", "Partner Review":"Partner Review"}.get(stage, stage)
            where.append("""(EXISTS (SELECT 1 FROM workflow sw
                                      WHERE sw.job_id=j.job_id AND LOWER(TRIM(sw.stage))=LOWER(TRIM(%s)))
                           OR EXISTS (SELECT 1 FROM wm_job_signoffs sg
                                      WHERE sg.job_id=j.job_id AND UPPER(TRIM(sg.stage))=UPPER(TRIM(%s)))
                           OR LOWER(COALESCE(j.current_stage,''))=LOWER(%s))""")
            params.extend([workflow_stage, stage_code, stage])
        if status:
            status_value = "Pending" if status.strip().lower() == "yet to start" else status
            where.append("LOWER(COALESCE(j.overall_status,''))=LOWER(%s)"); params.append(status_value)
        if engagement:
            where.append("LOWER(COALESCE(j.engagement_type,''))=LOWER(%s)"); params.append(engagement)
        month_start = None
        month_end = None
        if month and chart == "completion_month":
            # The monthly chart is built from workflow.completed_at (not
            # wm_job_signoffs.signed_off_at) and labels months as YYYY-MM.
            # Match the same source and month format so clicking a bar returns
            # the jobs that contributed to that bar.
            from datetime import date
            try:
                month_start = datetime.strptime(month, "%Y-%m").date()
            except ValueError:
                month_start = None
            if month_start is not None:
                if month_start.month == 12:
                    month_end = date(month_start.year + 1, 1, 1)
                else:
                    month_end = date(month_start.year, month_start.month + 1, 1)
                where.append("""EXISTS (
                    SELECT 1
                    FROM workflow sw
                    WHERE sw.job_id = j.job_id
                      AND LOWER(TRIM(sw.stage)) IN
                          ('preparer', 'internal review', 'manager review', 'partner review')
                      AND sw.completed_at::date >= %s
                      AND sw.completed_at::date < %s
                )""")
                params.extend([month_start, month_end])
            else:
                # Invalid month labels should never return unrelated records.
                where.append("1=0")
        if chart == "completion_month":
            # One detail row per completed workflow-stage record. The monthly
            # chart counts stage completions, not distinct jobs; this query makes
            # the drill-down row count reconcile to the selected bar.
            if month_start is None:
                rows = []
            else:
                completion_sql = """
                    SELECT j.job_id, j.job_name, w.stage, w.completed_at::date,
                           j.engagement_type, j.year_end, j.current_stage,
                           j.overall_status, COALESCE(j.management_company,''),
                           COALESCE(f.agreed_fees,0), COALESCE(t.total_hours,0)
                    FROM jobs j
                    JOIN workflow w
                      ON w.job_id=j.job_id
                     AND LOWER(TRIM(w.stage)) IN
                         ('preparer','internal review','manager review','partner review')
                     AND w.completed_at::date >= %s
                     AND w.completed_at::date < %s
                    LEFT JOIN wm_job_fees f ON f.job_id=j.job_id
                    LEFT JOIN (
                        SELECT job_id,SUM(hours) AS total_hours
                        FROM wm_time_entries
                        GROUP BY job_id
                    ) t ON t.job_id=j.job_id
                """
                completion_params = [month_start, month_end]
                if where:
                    completion_sql += " WHERE " + " AND ".join(where)
                    completion_params.extend(params)
                completion_sql += " ORDER BY w.completed_at,j.job_id,w.stage"
                cur.execute(completion_sql, completion_params)
                rows = cur.fetchall()
        elif chart == "role_hours":

            role_activity = {"Preparation":"%Prepar%", "Internal Review":"%Internal%", "Manager Review":"%Manager%", "Partner Review":"%Partner%"}.get(stage, "%" + stage + "%")
            sql = """
                SELECT j.job_id,j.job_name,j.engagement_type,j.year_end,j.current_stage,j.overall_status,
                       COALESCE(j.management_company,''),COALESCE(f.agreed_fees,0),
                       COALESCE(SUM(t.hours),0), COALESCE(u.full_name,u.username,''),
                       COALESCE(t.activity,'')
                FROM wm_time_entries t JOIN jobs j ON j.job_id=t.job_id
                LEFT JOIN wm_job_fees f ON f.job_id=j.job_id
                LEFT JOIN users u ON u.user_id=t.user_id
                WHERE t.activity ILIKE %s
                GROUP BY j.job_id,j.job_name,j.engagement_type,j.year_end,j.current_stage,j.overall_status,
                         j.management_company,f.agreed_fees,u.full_name,u.username,t.activity
                ORDER BY j.job_name,j.job_id
            """
            cur.execute(sql,(role_activity,)); rows=cur.fetchall()
        else:
            sql="""
                SELECT j.job_id,j.job_name,j.engagement_type,j.year_end,j.current_stage,j.overall_status,
                       COALESCE(j.management_company,''),COALESCE(f.agreed_fees,0),
                       COALESCE(t.total_hours,0),
                       (SELECT w.status FROM workflow w WHERE w.job_id=j.job_id AND LOWER(TRIM(w.stage)) IN ('preparer','preparation') ORDER BY w.updated_at DESC NULLS LAST LIMIT 1),
                       (SELECT w.status FROM workflow w WHERE w.job_id=j.job_id AND LOWER(TRIM(w.stage)) IN ('internal review','internal reviewer') ORDER BY w.updated_at DESC NULLS LAST LIMIT 1),
                       (SELECT w.status FROM workflow w WHERE w.job_id=j.job_id AND LOWER(TRIM(w.stage)) IN ('manager review','manager') ORDER BY w.updated_at DESC NULLS LAST LIMIT 1),
                       (SELECT w.status FROM workflow w WHERE w.job_id=j.job_id AND LOWER(TRIM(w.stage)) IN ('partner review','partner') ORDER BY w.updated_at DESC NULLS LAST LIMIT 1),
                       (SELECT s.status FROM wm_job_signoffs s WHERE s.job_id=j.job_id AND UPPER(TRIM(s.stage)) IN ('PREPARER','PREPARATION') ORDER BY s.signed_off_at DESC LIMIT 1),
                       (SELECT s.status FROM wm_job_signoffs s WHERE s.job_id=j.job_id AND UPPER(TRIM(s.stage)) IN ('INTERNAL_REVIEWER','INTERNAL REVIEW','INTERNAL REVIEWER') ORDER BY s.signed_off_at DESC LIMIT 1),
                       (SELECT s.status FROM wm_job_signoffs s WHERE s.job_id=j.job_id AND UPPER(TRIM(s.stage)) IN ('MANAGER','MANAGER_REVIEW') ORDER BY s.signed_off_at DESC LIMIT 1),
                       (SELECT s.status FROM wm_job_signoffs s WHERE s.job_id=j.job_id AND UPPER(TRIM(s.stage)) IN ('PARTNER','PARTNER_REVIEW') ORDER BY s.signed_off_at DESC LIMIT 1)
                FROM jobs j
                LEFT JOIN wm_job_fees f ON f.job_id=j.job_id
                LEFT JOIN (SELECT job_id,SUM(hours) total_hours FROM wm_time_entries GROUP BY job_id) t
                  ON t.job_id=j.job_id
            """
            if where: sql += " WHERE " + " AND ".join(where)
            sql += " ORDER BY j.job_name,j.job_id"
            cur.execute(sql,params); rows=cur.fetchall()
            if chart == "stage_status":
                stage_idx = {"Preparation":0,"Internal Review":1,"Manager Review":2,"Partner Review":3}.get(stage)
                if stage_idx is not None:
                    # Each stage's live status comes from its own workflow row.
                    # A completed sign-off is the authoritative completion record.
                    stage_status_cols = [
                        ("Preparer", "PREPARER"),
                        ("Internal Review", "INTERNAL_REVIEWER"),
                        ("Manager Review", "MANAGER"),
                        ("Partner Review", "PARTNER"),
                    ]
                    def norm_stage(value):
                        import re
                        key = re.sub(r"[^a-z0-9]", "", str(value or "").lower())
                        return {"preparer":0,"preparation":0,"internalreviewer":1,
                                "internalreview":1,"manager":2,"managerreview":2,
                                "partner":3,"partnerreview":3}.get(key)
                    def normalise_status(raw, signoff, row):
                        sign = str(signoff or "").strip().lower()
                        value = str(raw or "").strip().lower()
                        if sign in ("complete", "completed", "signed off", "signed-off"):
                            return "Completed"
                        if value in ("complete", "completed", "signed off", "signed-off"):
                            return "Completed"
                        if value in ("in progress", "in-progress", "started", "working", "returned", "rejected"):
                            return "In Progress"
                        if value in ("pending", "yet to start", "not started", ""):
                            overall = str(row[5] or "").strip().lower()
                            current_idx = norm_stage(row[4])
                            if overall == "completed":
                                return "Completed"
                            if current_idx is not None:
                                if stage_idx < current_idx:
                                    return "Completed"
                                if stage_idx == current_idx and overall in ("in progress", "in-progress"):
                                    return "In Progress"
                            return "Yet to Start"
                        return "Yet to Start"

                    stage_raw_index = 9 + stage_idx
                    stage_signoff_index = 13 + stage_idx
                    filtered_rows = []
                    wanted = "Yet to Start" if stage_status.lower() in ("yet to start", "pending") else stage_status
                    for row in rows:
                        actual = normalise_status(row[stage_raw_index], row[stage_signoff_index], row)
                        if not stage_status or actual.lower() == wanted.lower():
                            filtered_rows.append(tuple(list(row[:9]) + [actual]))
                    rows = filtered_rows

    finally:
        cur.close(); conn.close()
    return render_template("workflow_chart_details.html", title=title_map[chart],
                           chart=chart, stage=stage, status=status, engagement=engagement,
                           month=month, stage_status=stage_status, rows=rows)


@app.route("/jobs/create")
def create_job():

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    ensure_job_date_columns()


    preparers = get_users_by_role(
        "PREPARER"
    )

    internal_reviewers = get_users_by_role(
        "INTERNAL_REVIEWER"
    )

    managers = get_users_by_role(
        "MANAGER"
    )

    partners = get_users_by_role(
        "PARTNER"
    )

    # Active client accounts for client portal assignment
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("""
            SELECT client_id, client_name, username
            FROM clients
            WHERE active = TRUE
            ORDER BY client_name
        """)
        clients = cursor.fetchall()
    except Exception:
        # If the client tables are not available, keep the existing
        # job creation screen usable.
        clients = []
    finally:
        cursor.close()
        conn.close()


    return render_template(

        "create_job.html",

        preparers=preparers,

        internal_reviewers=internal_reviewers,

        managers=managers,

        partners=partners,

        clients=clients
    )


# ============================================================
# SAVE SINGLE JOB
# ============================================================

@app.route(
    "/jobs/create",
    methods=["POST"]
)
def save_job():

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    ensure_job_date_columns()


    job_id = request.form.get(
        "job_id",
        ""
    ).strip()


    job_name = request.form.get(
        "job_name",
        ""
    ).strip()


    description = request.form.get(
        "description",
        ""
    ).strip()


    year_end_value = request.form.get(
        "year_end",
        ""
    ).strip()


    date_of_el_value = request.form.get(
        "date_of_el",
        ""
    ).strip()
    job_intake_date_value = request.form.get("job_intake_date", "").strip()
    engagement_type = request.form.get("engagement_type", "").strip()
    priority = request.form.get("priority", "").strip() or None
    management_company = request.form.get("management_company", "").strip() or None
    order_reference = request.form.get("order_reference", "").strip() or None
    if priority is not None and priority not in {str(n) for n in range(1, 10)}:
        return redirect(url_for("create_job", error="Priority must be a number from 1 to 9."))
    try:
        budget_text = (request.form.get("budget_hours") or "").strip()
        cents = Decimal("0.01")
        if not budget_text:
            # Budget is optional. Store zero until a budget is approved/assigned.
            budget_hours = Decimal("0.00")
            preparer_budget = reviewer_budget = manager_budget = partner_budget = Decimal("0.00")
        else:
            budget_hours = Decimal(budget_text)
            if budget_hours <= 0:
                raise ValueError()
            budget_hours = budget_hours.quantize(cents)
            preparer_budget = (budget_hours * Decimal("0.60")).quantize(cents)
            reviewer_budget = (budget_hours * Decimal("0.20")).quantize(cents)
            manager_budget = (budget_hours * Decimal("0.10")).quantize(cents)
            # Partner receives 10%; absorb any cent-rounding remainder so totals reconcile exactly.
            partner_budget = budget_hours - preparer_budget - reviewer_budget - manager_budget
            if min(preparer_budget, reviewer_budget, manager_budget, partner_budget) < 0:
                raise ValueError()
    except (InvalidOperation, ValueError):
        return redirect(url_for("create_job", error="Enter a valid positive number for Budgeted Hours, or leave it blank."))
    allowed_engagements = {"Audit", "Tax", "Compilation", "CRD", "Review"}
    if engagement_type not in allowed_engagements:
        return redirect(url_for(
            "create_job",
            error="Select a valid Engagement Type: Audit, Tax, Compilation, CRD or Review."
        ))


    preparer_id = request.form.get(
        "preparer_id"
    )


    internal_reviewer_id = request.form.get(
        "internal_reviewer_id"
    )


    manager_reviewer_id = request.form.get(
        "manager_reviewer_id"
    )


    partner_reviewer_id = request.form.get(
        "partner_reviewer_id"
    )

    # Optional client portal assignment
    client_id = request.form.get(
        "client_id"
    )


    if not job_id:

        return redirect(
            url_for(
                "create_job",
                error="Job ID is required."
            )
        )


    if not job_name:

        return redirect(
            url_for(
                "create_job",
                error="Job Name is required."
            )
        )


    try:
        year_end = parse_year_end(year_end_value)
        date_of_el = parse_job_date(date_of_el_value, "Date of EL")
        job_intake_date = parse_job_date(job_intake_date_value, "Job Intake Date") if job_intake_date_value else None
    except ValueError as e:
        return redirect(
            url_for(
                "create_job",
                error=str(e)
            )
        )


    if not all([
        preparer_id,
        internal_reviewer_id,
        manager_reviewer_id,
        partner_reviewer_id
    ]):

        return redirect(
            url_for(
                "create_job",
                error="All workflow assignments are required."
            )
        )


    try:
        fees_value = Decimal(request.form.get("fees", "0") or "0")
        if fees_value < 0: raise ValueError()
    except (InvalidOperation, ValueError):
        return redirect(url_for("create_job", error="Fees must be a valid non-negative amount."))

    conn = get_connection()
    cursor = conn.cursor()


    try:
        ensure_jobtime_tables(cursor)
        # A visible Job ID may be reused for another engagement/year end.
        # Reject only an exact visible-ID + engagement + year-end duplicate.
        # Serialize creates for the same visible Job ID so two simultaneous
        # submissions cannot allocate duplicate engagement/year-end records.
        cursor.execute("SELECT pg_advisory_xact_lock(hashtext(%s))", (job_id.strip().lower(),))
        cursor.execute("""
            SELECT 1
            FROM jobs
            WHERE LOWER(BTRIM(COALESCE(base_job_id, job_id))) = LOWER(BTRIM(%s))
              AND LOWER(BTRIM(COALESCE(job_name, ''))) = LOWER(BTRIM(%s))
              AND LOWER(BTRIM(COALESCE(engagement_type, ''))) = LOWER(BTRIM(%s))
              AND LOWER(BTRIM(COALESCE(year_end, ''))) = LOWER(BTRIM(%s))
            LIMIT 1
        """, (job_id, job_name, engagement_type, year_end))

        if cursor.fetchone():
            cursor.close()
            conn.close()
            return redirect(url_for(
                "create_job",
                error="This exact Job ID, Job Name, Engagement Type and Year End combination already exists."
            ))

        internal_job_id = generate_internal_job_id(cursor, job_id)

        now = datetime.now()


        # ----------------------------------------------------
        # JOB
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO jobs (
                job_id,
                base_job_id,
                job_name,
                description,
                year_end,
                date_of_el,
                job_intake_date,
                engagement_type,
                priority,
                management_company,
                order_reference,
                preparer_id,
                internal_reviewer_id,
                manager_reviewer_id,
                partner_reviewer_id,
                current_stage,
                overall_status,
                created_by,
                created_at,
                updated_at
            )
            VALUES (
                %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s,
                %s, %s, %s, %s,
                %s, %s, %s, %s, %s
            )
        """, (
            internal_job_id,
            job_id,
            job_name,
            description,
            year_end,
            date_of_el,
            job_intake_date,
            engagement_type,
            priority,
            management_company,
            order_reference,
            int(preparer_id),
            int(internal_reviewer_id),
            int(manager_reviewer_id),
            int(partner_reviewer_id),
            "Preparer",
            "In Progress",
            session["user_id"],
            now,
            now
        ))


        cursor.execute("""
            INSERT INTO wm_job_fees(job_id,quoted_fees,agreed_fees,invoiced_fees,updated_by,updated_at)
            VALUES (%s,0,%s,0,%s,CURRENT_TIMESTAMP)
            ON CONFLICT(job_id) DO UPDATE SET agreed_fees=EXCLUDED.agreed_fees,
                updated_by=EXCLUDED.updated_by, updated_at=CURRENT_TIMESTAMP
        """, (internal_job_id, fees_value, session["user_id"]))
        cursor.execute("""
            INSERT INTO wm_job_budgets(
                job_id, total_budget_hours, preparer_hours, reviewer_hours,
                manager_hours, partner_hours, updated_by, updated_at
            )
            VALUES (%s,%s,%s,%s,%s,%s,%s,CURRENT_TIMESTAMP)
            ON CONFLICT(job_id) DO UPDATE SET
                total_budget_hours=EXCLUDED.total_budget_hours,
                preparer_hours=EXCLUDED.preparer_hours,
                reviewer_hours=EXCLUDED.reviewer_hours,
                manager_hours=EXCLUDED.manager_hours,
                partner_hours=EXCLUDED.partner_hours,
                updated_by=EXCLUDED.updated_by,
                updated_at=CURRENT_TIMESTAMP
        """, (internal_job_id, budget_hours, preparer_budget, reviewer_budget,
              manager_budget, partner_budget, session["user_id"]))

        # ----------------------------------------------------
        # ADMIN
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO workflow (
                job_id,
                stage,
                assigned_to,
                status,
                comment,
                started_at,
                completed_at,
                updated_at
            )
            VALUES (
                %s, %s, %s, %s,
                %s, %s, %s, %s
            )
        """, (
            internal_job_id,
            "Admin",
            session["user_id"],
            "Completed",
            "NIL",
            now,
            now,
            now
        ))


        # ----------------------------------------------------
        # PREPARER
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO workflow (
                job_id,
                stage,
                assigned_to,
                status,
                comment,
                started_at,
                updated_at
            )
            VALUES (
                %s, %s, %s, %s,
                %s, %s, %s
            )
        """, (
            internal_job_id,
            "Preparer",
            int(preparer_id),
            "In Progress",
            "NIL",
            now,
            now
        ))


        # ----------------------------------------------------
        # INTERNAL REVIEW
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO workflow (
                job_id,
                stage,
                assigned_to,
                status,
                comment,
                updated_at
            )
            VALUES (
                %s, %s, %s, %s,
                %s, %s
            )
        """, (
            internal_job_id,
            "Internal Review",
            int(internal_reviewer_id),
            "Pending",
            "NIL",
            now
        ))


        # ----------------------------------------------------
        # MANAGER REVIEW
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO workflow (
                job_id,
                stage,
                assigned_to,
                status,
                comment,
                updated_at
            )
            VALUES (
                %s, %s, %s, %s,
                %s, %s
            )
        """, (
            internal_job_id,
            "Manager Review",
            int(manager_reviewer_id),
            "Pending",
            "NIL",
            now
        ))


        # ----------------------------------------------------
        # PARTNER REVIEW
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO workflow (
                job_id,
                stage,
                assigned_to,
                status,
                comment,
                updated_at
            )
            VALUES (
                %s, %s, %s, %s,
                %s, %s
            )
        """, (
            internal_job_id,
            "Partner Review",
            int(partner_reviewer_id),
            "Pending",
            "NIL",
            now
        ))


        # ----------------------------------------------------
        # HISTORY
        # ----------------------------------------------------

        cursor.execute("""
            INSERT INTO workflow_history (
                job_id,
                stage,
                action,
                old_status,
                new_status,
                comment,
                updated_by
            )
            VALUES (
                %s, %s, %s,
                %s, %s, %s, %s
            )
        """, (
            internal_job_id,
            "Admin",
            "Job Created",
            None,
            "Completed",
            "NIL",
            session["user_id"]
        ))


        # ----------------------------------------------------
        # CLIENT PORTAL ASSIGNMENT
        # ----------------------------------------------------
        # A job can have one active client assignment.
        # If the Admin selected a client during job creation,
        # create the client_jobs mapping at the same time.
        if client_id:

            cursor.execute("""
                SELECT client_id
                FROM clients
                WHERE client_id = %s
                  AND active = TRUE
            """, (client_id,))

            selected_client = cursor.fetchone()

            if not selected_client:
                raise Exception("Selected client does not exist or is inactive.")

            cursor.execute("""
                INSERT INTO client_jobs (
                    client_id,
                    job_id,
                    active
                )
                VALUES (%s, %s, TRUE)
                ON CONFLICT (client_id, job_id)
                DO UPDATE SET active = TRUE
            """, (
                client_id,
                internal_job_id
            ))


        notify_job_participants(
            cursor, internal_job_id, "JOB_ASSIGNED", "New job assigned",
            f"Job {job_id} - {job_name} has been created and assigned to the workflow team.",
            session["user_id"]
        )
        conn.commit()


        cursor.close()
        conn.close()


        return redirect(
            url_for(
                "job_details",
                job_id=internal_job_id,
                success="Job created successfully."
            )
        )


    except Exception as e:

        conn.rollback()

        cursor.close()
        conn.close()

        return redirect(
            url_for(
                "create_job",
                error=f"Unable to create job: {str(e)}"
            )
        )


# ============================================================
# DOWNLOAD EXCEL TEMPLATE
# ============================================================

@app.route("/jobs/template")
def download_job_template():

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    workbook = Workbook()

    sheet = workbook.active

    sheet.title = "Jobs"


    headers = [
        "Job ID",
        "Job Name",
        "Priority",
        "Management Company",
        "Order",
        "Year End",
        "Date of EL",
        "Job Intake Date",
        "Engagement Type",
        "Budgeted Hours",
        "Fees ($)",
        "Description",
        "Preparer",
        "Internal Reviewer",
        "Manager Reviewer",
        "Partner Reviewer"
    ]



    sheet.append(headers)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}501"
    header_fill = PatternFill(fill_type="solid", fgColor="173B67")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet.row_dimensions[1].height = 30
    for col, width in enumerate([16, 38, 16, 30, 20, 16, 16, 16, 20, 18, 14, 14, 28, 24, 24, 24], start=1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    priority_validation = DataValidation(type="list", formula1='"1,2,3,4,5,6,7,8,9"', allow_blank=True)
    sheet.add_data_validation(priority_validation)
    priority_validation.add("C2:C501")
    engagement_validation = DataValidation(type="list", formula1='"Audit,Compilation,CRD,Review"', allow_blank=False)
    sheet.add_data_validation(engagement_validation)
    engagement_validation.add("I2:I501")
    budget_validation = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    fees_validation = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    sheet.add_data_validation(budget_validation)
    sheet.add_data_validation(fees_validation)
    budget_validation.add("J2:J501")
    fees_validation.add("K2:K501")
    for row in range(2, 502):
        for col in (6, 7, 8):
            sheet.cell(row, col).number_format = "mm/dd/yyyy"
        sheet.cell(row, 10).number_format = "0.00"
        sheet.cell(row, 11).number_format = '$#,##0.00'

    instructions = workbook.create_sheet(
        "Instructions"
    )


    instructions.append([
        "Job Import Instructions"
    ])

    instructions.append([
        "Job ID must be unique."
    ])

    instructions.append([
        "Job Name is mandatory."
    ])

    instructions.append(["Priority is optional: enter a number from 1 to 9."])
    instructions.append(["Management Company is optional; enter the management company name."])
    instructions.append(["Order is optional; enter the order or reference number."])
    instructions.append([
        "Year End is mandatory. Enter a valid Excel date."
    ])
    instructions.append([
        "Date of EL is mandatory. Enter a valid Excel date."
    ])
    instructions.append([
        "Job Intake Date is optional. Enter a valid Excel date if available."
    ])
    instructions.append([
        "Engagement Type is mandatory: Audit, Tax, Compilation, CRD, or Review."
    ])
    instructions.append([
        "Budgeted Hours is the total job budget in hours. Enter a number greater than or equal to zero."
    ])
    instructions.append([
        "Fees ($) is the agreed job fee in US dollars. Enter a number greater than or equal to zero."
    ])
    instructions.append([
        "Description is optional."
    ])

    instructions.append([
        "Preparer must have PREPARER role."
    ])

    instructions.append([
        "Internal Reviewer must have INTERNAL_REVIEWER role."
    ])

    instructions.append([
        "Manager Reviewer must have MANAGER role."
    ])

    instructions.append([
        "Partner Reviewer must have PARTNER role."
    ])

    instructions.append([
        "The same person may be assigned to multiple stages."
    ])
    instructions.column_dimensions["A"].width = 105
    instructions["A1"].font = Font(bold=True, size=14, color="173B67")
    for row in instructions.iter_rows(min_row=2):
        row[0].alignment = Alignment(wrap_text=True, vertical="top")
    for cell in sheet[1]:
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


    output = BytesIO()

    workbook.save(output)

    output.seek(0)


    return send_file(
        output,
        as_attachment=True,
        download_name="Job_Import_Template.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# ============================================================
# BULK JOB UPLOAD
# ============================================================

@app.route(
    "/jobs/upload",
    methods=["GET", "POST"]
)
def upload_jobs():

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    ensure_job_date_columns()


    if request.method == "GET":

        return render_template(
            "upload_jobs.html"
        )


    file = request.files.get(
        "excel_file"
    )


    if not file or file.filename == "":

        return render_template(
            "upload_jobs.html",
            error="Please select an Excel file."
        )


    if not file.filename.lower().endswith(
        ".xlsx"
    ):

        return render_template(
            "upload_jobs.html",
            error="Please upload an .xlsx Excel file."
        )


    try:

        workbook = load_workbook(
            file,
            data_only=True
        )

        sheet = workbook.active


        required_headers = [
            "Job ID",
            "Job Name",
            "Priority",
            "Management Company",
            "Order",
            "Year End",
            "Date of EL",
            "Job Intake Date",
            "Engagement Type",
            "Budgeted Hours",
            "Fees ($)",
            "Description",
            "Preparer",
            "Internal Reviewer",
            "Manager Reviewer",
            "Partner Reviewer"
        ]


        header_row = [
            cell.value
            for cell in sheet[1]
        ]


        header_row = [
            str(value).strip()
            if value is not None
            else ""
            for value in header_row
        ]


        if header_row != required_headers:

            return render_template(
                "upload_jobs.html",
                error=(
                    "Excel columns do not match "
                    "the required template."
                )
            )


        conn = get_connection()
        cursor = conn.cursor()


        cursor.execute("""
            SELECT
                u.user_id,
                u.full_name,
                u.username,
                ur.role

            FROM users u

            INNER JOIN user_roles ur
                ON u.user_id = ur.user_id

            WHERE u.active = TRUE
        """)


        user_rows = cursor.fetchall()


        users_by_name = {}


        for row in user_rows:

            user_id = row[0]
            full_name = row[1]
            username = row[2]
            role = row[3]


            for name in [
                full_name,
                username
            ]:

                key = name.strip().lower()


                if key not in users_by_name:

                    users_by_name[key] = []


                users_by_name[key].append(
                    (user_id, role)
                )


        cursor.execute("""
            SELECT COALESCE(base_job_id, job_id), job_name, engagement_type, year_end
            FROM jobs
        """)

        existing_combinations = {
            (
                str(row[0] or "").strip().lower(),
                str(row[1] or "").strip().lower(),
                str(row[2] or "").strip().lower(),
                str(row[3] or "").strip().lower()
            )
            for row in cursor.fetchall()
        }


        cursor.close()
        conn.close()


        validation_results = []

        valid_rows = []


        for row_number, row in enumerate(
            sheet.iter_rows(
                min_row=2,
                values_only=True
            ),
            start=2
        ):


            if all(
                value is None
                or str(value).strip() == ""
                for value in row
            ):

                continue


            values = list(row)


            while len(values) < len(required_headers):
                values.append(None)


            job_id = (
                str(values[0]).strip()
                if values[0] is not None
                else ""
            )


            job_name = (
                str(values[1]).strip()
                if values[1] is not None
                else ""
            )


            priority = str(values[2] or "").strip()
            management_company = str(values[3] or "").strip()
            order_reference = str(values[4] or "").strip()
            year_end_value = values[5]
            date_of_el_value = values[6]
            intake_date_value = values[7]
            engagement_type = str(values[8] or "").strip()
            budget_value = values[9]
            fees_value = values[10]
            description = str(values[11] or "").strip()
            preparer_name = str(values[12] or "").strip()
            internal_name = str(values[13] or "").strip()
            manager_name = str(values[14] or "").strip()
            partner_name = str(values[15] or "").strip()

            errors = []


            if not job_id:
                errors.append("Job ID is required")


            if not job_name:
                errors.append(
                    "Job Name is required"
                )

            year_end = None
            date_of_el = None

            year_end = None
            try:
                year_end = parse_year_end(year_end_value)
            except ValueError as e:
                errors.append(str(e))

            if year_end is not None and job_id:
                combination = (
                    job_id.lower(),
                    job_name.lower(),
                    engagement_type.lower(),
                    str(year_end).strip().lower()
                )
                if combination in existing_combinations:
                    errors.append(
                        "This exact Job ID, Job Name, Engagement Type and Year End combination already exists"
                    )
                else:
                    existing_combinations.add(combination)

            try:
                date_of_el = parse_job_date(
                    date_of_el_value,
                    "Date of EL"
                )
            except ValueError as e:
                errors.append(str(e))

            intake_date = None
            if intake_date_value not in (None, ""):
                try:
                    intake_date = parse_job_date(intake_date_value, "Job Intake Date")
                except ValueError as e:
                    errors.append(str(e))

            allowed_priorities = {"", "1", "2", "3", "4", "5", "6", "7", "8", "9"}
            if priority not in allowed_priorities:
                errors.append("Priority must be a number from 1 to 9")

            allowed_engagements = {"Audit", "Tax", "Compilation", "CRD", "Review"}
            if engagement_type not in allowed_engagements:
                errors.append("Engagement Type must be Audit, Tax, Compilation, CRD, or Review")

            try:
                budget_hours = Decimal(str(budget_value if budget_value not in (None, "") else 0))
                if budget_hours < 0:
                    raise ValueError()
            except (InvalidOperation, ValueError):
                budget_hours = Decimal("0")
                errors.append("Budgeted Hours must be a valid non-negative number")

            try:
                fees_amount = Decimal(str(fees_value if fees_value not in (None, "") else 0))
                if fees_amount < 0:
                    raise ValueError()
            except (InvalidOperation, ValueError):
                fees_amount = Decimal("0")
                errors.append("Fees ($) must be a valid non-negative amount")

            # Preparer

            preparer_user = None

            matches = users_by_name.get(
                preparer_name.lower(),
                []
            )

            valid_matches = [
                item
                for item in matches
                if item[1] == "PREPARER"
            ]


            if not valid_matches:

                errors.append(
                    f'Preparer "{preparer_name}" '
                    f'not found or lacks PREPARER role'
                )

            else:

                preparer_user = valid_matches[0][0]


            # Internal Reviewer

            internal_user = None

            matches = users_by_name.get(
                internal_name.lower(),
                []
            )

            valid_matches = [
                item
                for item in matches
                if item[1] == "INTERNAL_REVIEWER"
            ]


            if not valid_matches:

                errors.append(
                    f'Internal Reviewer "{internal_name}" '
                    f'not found or lacks INTERNAL_REVIEWER role'
                )

            else:

                internal_user = valid_matches[0][0]


            # Manager

            manager_user = None

            matches = users_by_name.get(
                manager_name.lower(),
                []
            )

            valid_matches = [
                item
                for item in matches
                if item[1] == "MANAGER"
            ]


            if not valid_matches:

                errors.append(
                    f'Manager Reviewer "{manager_name}" '
                    f'not found or lacks MANAGER role'
                )

            else:

                manager_user = valid_matches[0][0]


            # Partner

            partner_user = None

            matches = users_by_name.get(
                partner_name.lower(),
                []
            )

            valid_matches = [
                item
                for item in matches
                if item[1] == "PARTNER"
            ]


            if not valid_matches:

                errors.append(
                    f'Partner Reviewer "{partner_name}" '
                    f'not found or lacks PARTNER role'
                )

            else:

                partner_user = valid_matches[0][0]


            if errors:

                validation_results.append({
                    "row": row_number,
                    "job_id": job_id,
                    "job_name": job_name,
                    "status": "ERROR",
                    "message": "; ".join(errors)
                })


            else:

                validation_results.append({
                    "row": row_number,
                    "job_id": job_id,
                    "job_name": job_name,
                    "status": "VALID",
                    "message": "Ready to import"
                })


                valid_rows.append({
                    "job_id": job_id,
                    "job_name": job_name,
                    "year_end": year_end,
                    "date_of_el": date_of_el.isoformat(),
                    "job_intake_date": intake_date.isoformat() if intake_date else None,
                    "engagement_type": engagement_type,
                    "priority": priority or None,
                    "management_company": management_company or None,
                    "order_reference": order_reference or None,
                    "budget_hours": str(budget_hours),
                    "fees": str(fees_amount),
                    "description": description,
                    "preparer_id": preparer_user,
                    "internal_reviewer_id": internal_user,
                    "manager_reviewer_id": manager_user,
                    "partner_reviewer_id": partner_user
                })


        session["validated_jobs"] = valid_rows


        return render_template(
            "upload_jobs.html",

            validation_results=validation_results,

            valid_count=len(valid_rows),

            total_count=len(validation_results)
        )


    except Exception as e:

        return render_template(
            "upload_jobs.html",
            error=f"Unable to read Excel file: {str(e)}"
        )


# ============================================================
# IMPORT VALIDATED JOBS
# ============================================================

@app.route(
    "/jobs/import",
    methods=["POST"]
)
def import_jobs():

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    ensure_job_date_columns()


    valid_rows = session.get(
        "validated_jobs",
        []
    )


    if not valid_rows:

        return redirect(
            url_for(
                "upload_jobs",
                error="No valid jobs available for import."
            )
        )


    conn = get_connection()
    cursor = conn.cursor()


    try:

        ensure_jobtime_tables(cursor)
        now = datetime.now()


        for job in valid_rows:

            visible_job_id = job["job_id"]
            internal_job_id = generate_internal_job_id(cursor, visible_job_id)

            cursor.execute("""
                INSERT INTO jobs (
                    job_id,
                    base_job_id,
                    job_name,
                    description,
                    year_end,
                    date_of_el,
                    job_intake_date,
                    engagement_type,
                    priority,
                    management_company,
                    order_reference,
                    preparer_id,
                    internal_reviewer_id,
                    manager_reviewer_id,
                    partner_reviewer_id,
                    current_stage,
                    overall_status,
                    created_by,
                    created_at,
                    updated_at
                )
                VALUES (
                    %s, %s, %s, %s, %s, %s, %s, %s, %s, %s,
                    %s, %s, %s, %s, %s,
                    %s, %s, %s, %s, %s
                )
            """, (
                internal_job_id,
                visible_job_id,
                job["job_name"],
                job["description"],
                parse_year_end(job["year_end"]),
                parse_job_date(job["date_of_el"], "Date of EL"),
                parse_job_date(job["job_intake_date"], "Job Intake Date") if job.get("job_intake_date") else None,
                job["engagement_type"],
                job.get("priority"),
                job.get("management_company"),
                job.get("order_reference"),
                job["preparer_id"],
                job["internal_reviewer_id"],
                job["manager_reviewer_id"],
                job["partner_reviewer_id"],
                "Preparer",
                "In Progress",
                session["user_id"],
                now,
                now
            ))

            cursor.execute("""
                INSERT INTO wm_job_fees(job_id, quoted_fees, agreed_fees, invoiced_fees, updated_by, updated_at)
                VALUES (%s, 0, %s, 0, %s, CURRENT_TIMESTAMP)
                ON CONFLICT(job_id) DO UPDATE SET agreed_fees=EXCLUDED.agreed_fees,
                    updated_by=EXCLUDED.updated_by, updated_at=CURRENT_TIMESTAMP
            """, (internal_job_id, job["fees"], session["user_id"]))
            cursor.execute("""
                INSERT INTO wm_job_budgets(job_id, total_budget_hours, updated_by, updated_at)
                VALUES (%s, %s, %s, CURRENT_TIMESTAMP)
                ON CONFLICT(job_id) DO UPDATE SET total_budget_hours=EXCLUDED.total_budget_hours,
                    updated_by=EXCLUDED.updated_by, updated_at=CURRENT_TIMESTAMP
            """, (internal_job_id, job["budget_hours"], session["user_id"]))

            # Admin

            cursor.execute("""
                INSERT INTO workflow (
                    job_id,
                    stage,
                    assigned_to,
                    status,
                    comment,
                    started_at,
                    completed_at,
                    updated_at
                )
                VALUES (
                    %s, %s, %s, %s,
                    %s, %s, %s, %s
                )
            """, (
                internal_job_id,
                "Admin",
                session["user_id"],
                "Completed",
                "NIL",
                now,
                now,
                now
            ))


            # Preparer

            cursor.execute("""
                INSERT INTO workflow (
                    job_id,
                    stage,
                    assigned_to,
                    status,
                    comment,
                    started_at,
                    updated_at
                )
                VALUES (
                    %s, %s, %s, %s,
                    %s, %s, %s
                )
            """, (
                internal_job_id,
                "Preparer",
                job["preparer_id"],
                "In Progress",
                "NIL",
                now,
                now
            ))


            # Internal Review

            cursor.execute("""
                INSERT INTO workflow (
                    job_id,
                    stage,
                    assigned_to,
                    status,
                    comment,
                    updated_at
                )
                VALUES (
                    %s, %s, %s, %s,
                    %s, %s
                )
            """, (
                internal_job_id,
                "Internal Review",
                job["internal_reviewer_id"],
                "Pending",
                "NIL",
                now
            ))


            # Manager Review

            cursor.execute("""
                INSERT INTO workflow (
                    job_id,
                    stage,
                    assigned_to,
                    status,
                    comment,
                    updated_at
                )
                VALUES (
                    %s, %s, %s, %s,
                    %s, %s
                )
            """, (
                internal_job_id,
                "Manager Review",
                job["manager_reviewer_id"],
                "Pending",
                "NIL",
                now
            ))


            # Partner Review

            cursor.execute("""
                INSERT INTO workflow (
                    job_id,
                    stage,
                    assigned_to,
                    status,
                    comment,
                    updated_at
                )
                VALUES (
                    %s, %s, %s, %s,
                    %s, %s
                )
            """, (
                internal_job_id,
                "Partner Review",
                job["partner_reviewer_id"],
                "Pending",
                "NIL",
                now
            ))


            # History

            cursor.execute("""
                INSERT INTO workflow_history (
                    job_id,
                    stage,
                    action,
                    old_status,
                    new_status,
                    comment,
                    updated_by
                )
                VALUES (
                    %s, %s, %s,
                    %s, %s, %s, %s
                )
            """, (
                internal_job_id,
                "Admin",
                "Job Created",
                None,
                "Completed",
                "NIL",
                session["user_id"]
            ))


        conn.commit()


        session.pop(
            "validated_jobs",
            None
        )


        cursor.close()
        conn.close()


        return redirect(
            url_for(
                "dashboard",
                success=(
                    f"{len(valid_rows)} job(s) "
                    f"imported successfully."
                )
            )
        )


    except Exception as e:

        conn.rollback()

        cursor.close()
        conn.close()


        return redirect(
            url_for(
                "upload_jobs",
                error=f"Import failed: {str(e)}"
            )
        )


# ============================================================
# USER MANAGEMENT
# ============================================================

@app.route("/users")
def users():

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    conn = get_connection()
    cursor = conn.cursor()


    cursor.execute("""
        CREATE TABLE IF NOT EXISTS company_working_time_setting (
            setting_key VARCHAR(30) PRIMARY KEY,
            setting_value VARCHAR(30) NOT NULL,
            updated_by INTEGER REFERENCES users(user_id),
            updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    cursor.execute("SELECT setting_value FROM company_working_time_setting WHERE setting_key='working_season'")
    timing_row = cursor.fetchone()
    working_season = timing_row[0] if timing_row and timing_row[0] in ('SEASONAL', 'NON_SEASONAL') else 'SEASONAL'
    conn.commit()

    user_status_filter = (request.args.get("status") or "").strip().lower()
    user_sql = """
        SELECT
            u.user_id,
            u.full_name,
            u.username,
            u.active,
            u.created_at,
            COALESCE(
                STRING_AGG(ur.role, ', ' ORDER BY ur.role),
                ''
            ) AS roles
        FROM users u
        LEFT JOIN user_roles ur ON u.user_id = ur.user_id
    """
    if user_status_filter == "active":
        user_sql += " WHERE u.active = TRUE "
    user_sql += """
        GROUP BY u.user_id, u.full_name, u.username, u.active, u.created_at
        ORDER BY u.full_name
    """
    cursor.execute(user_sql)
    users_list = cursor.fetchall()

    cursor.execute("""
        SELECT COUNT(*), COUNT(*) FILTER (WHERE active = TRUE)
        FROM users
    """)
    user_counts = cursor.fetchone() or (0, 0)


    cursor.close()
    conn.close()


    return render_template(
        "users.html",
        users=users_list,
        working_season=working_season,
        total_users=user_counts[0] or 0,
        active_users=user_counts[1] or 0
    )


@app.route("/users/working-hours", methods=["POST"])
def save_company_working_hours():
    if not is_logged_in() or not is_admin():
        return redirect(url_for("dashboard"))
    selected = (request.form.get("working_season") or "").strip().upper()
    if selected not in ("SEASONAL", "NON_SEASONAL"):
        return redirect(url_for("users", error="Please select Seasonal or Non-Seasonal timings."))
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS company_working_time_setting (
                setting_key VARCHAR(30) PRIMARY KEY,
                setting_value VARCHAR(30) NOT NULL,
                updated_by INTEGER REFERENCES users(user_id),
                updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
        """)
        cursor.execute("""
            INSERT INTO company_working_time_setting (setting_key, setting_value, updated_by, updated_at)
            VALUES ('working_season', %s, %s, CURRENT_TIMESTAMP)
            ON CONFLICT (setting_key) DO UPDATE SET
                setting_value=EXCLUDED.setting_value, updated_by=EXCLUDED.updated_by, updated_at=CURRENT_TIMESTAMP
        """, (selected, session.get("user_id")))
        conn.commit()
        message = "Company working timing saved as Seasonal (9 working hours; 9:30 AM to 7:00 PM)." if selected == "SEASONAL" else "Company working timing saved as Non-Seasonal (8 working hours; 9:30 AM to 6:00 PM)."
        return redirect(url_for("users", success=message))
    except Exception as exc:
        conn.rollback()
        return redirect(url_for("users", error=f"Unable to save working timing: {exc}"))
    finally:
        cursor.close()
        conn.close()


@app.route("/users/menu-permissions/<int:user_id>", methods=["GET", "POST"])
def user_menu_permissions(user_id):
    if not is_logged_in() or not is_admin():
        return redirect(url_for("dashboard"))
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT user_id, full_name, username FROM users WHERE user_id=%s", (user_id,))
        target_user = cursor.fetchone()
        if not target_user:
            return redirect(url_for("users", error="User not found."))
        cursor.execute("""CREATE TABLE IF NOT EXISTS user_menu_permissions (
            user_id INTEGER NOT NULL REFERENCES users(user_id) ON DELETE CASCADE,
            menu_key VARCHAR(80) NOT NULL,
            granted_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            is_allowed BOOLEAN NOT NULL DEFAULT TRUE,
            PRIMARY KEY (user_id, menu_key))""")
        cursor.execute("ALTER TABLE user_menu_permissions ADD COLUMN IF NOT EXISTS is_allowed BOOLEAN NOT NULL DEFAULT TRUE")
        target_roles = get_user_roles(user_id)
        role_menu_keys = role_default_menu_keys(target_roles)
        if request.method == "POST":
            selected = set(request.form.getlist("menu_keys"))
            invalid = selected - set(MENU_OPTIONS)
            if invalid:
                return redirect(url_for("user_menu_permissions", user_id=user_id, error="Invalid menu selection."))
            # Save an explicit allow/deny for every menu. This lets Admin revoke
            # role-default access for an individual without changing their role.
            for key in MENU_OPTIONS:
                cursor.execute("""INSERT INTO user_menu_permissions(user_id, menu_key, is_allowed)
                    VALUES (%s, %s, %s)
                    ON CONFLICT (user_id, menu_key) DO UPDATE
                    SET is_allowed=EXCLUDED.is_allowed, granted_at=CURRENT_TIMESTAMP""",
                    (user_id, key, key in selected))
            conn.commit()
            return redirect(url_for("user_menu_permissions", user_id=user_id, success="User menu permissions saved."))
        cursor.execute("SELECT menu_key, is_allowed FROM user_menu_permissions WHERE user_id=%s", (user_id,))
        overrides = {row[0]: bool(row[1]) for row in cursor.fetchall()}
        selected_keys = {key for key in MENU_OPTIONS if overrides.get(key, key in role_menu_keys)}
        return render_template("user_menu_permissions.html", target_user=target_user,
                               menu_options=MENU_OPTIONS, selected_keys=selected_keys,
                               role_menu_keys=role_menu_keys, target_roles=target_roles)
    finally:
        cursor.close()
        conn.close()



# ============================================================
# BULK USER ACTIONS (ADMIN ONLY)
# ============================================================
@app.route("/users/bulk-action", methods=["POST"])
def bulk_user_action():
    if not is_logged_in() or not is_admin():
        return redirect(url_for("dashboard"))

    action = (request.form.get("bulk_action") or "").strip().lower()
    raw_ids = request.form.getlist("selected_user_ids")
    try:
        user_ids = sorted({int(value) for value in raw_ids})
    except (TypeError, ValueError):
        return redirect(url_for("users", error="Invalid user selection."))
    if not user_ids:
        return redirect(url_for("users", error="Please select at least one user."))
    current_id = int(session.get("user_id", -1))
    if action not in ("activate", "deactivate", "delete"):
        return redirect(url_for("users", error="Unsupported bulk action."))
    if action == "deactivate" and current_id in user_ids:
        return redirect(url_for("users", error="You cannot deactivate your own account."))

    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT user_id, full_name, role, active FROM users WHERE user_id = ANY(%s) ORDER BY user_id", (user_ids,))
        targets = cursor.fetchall()
        if len(targets) != len(user_ids):
            conn.rollback()
            return redirect(url_for("users", error="One or more selected users could not be found."))

        if action == "activate":
            cursor.execute("UPDATE users SET active=TRUE WHERE user_id = ANY(%s)", (user_ids,))
            conn.commit()
            return redirect(url_for("users", success=f"Activated {len(user_ids)} selected user(s)."))

        if action == "deactivate":
            cursor.execute("UPDATE users SET active=FALSE WHERE user_id = ANY(%s)", (user_ids,))
            conn.commit()
            return redirect(url_for("users", success=f"Deactivated {len(user_ids)} selected user(s)."))

        # Deletion is deliberately conservative: retain any account referenced by
        # job, time-entry, workflow, notification or audit history.
        ref_columns = ["user_id", "created_by", "updated_by", "recipient_user_id", "preparer_id",
                       "internal_reviewer_id", "manager_reviewer_id", "partner_reviewer_id",
                       "employee_id", "assigned_user_id"]
        cursor.execute("""SELECT table_schema, table_name, column_name
                          FROM information_schema.columns
                          WHERE table_schema=current_schema()
                            AND table_name NOT IN ('users','user_roles')
                            AND column_name = ANY(%s)
                          ORDER BY table_schema, table_name, column_name""", (ref_columns,))
        reference_columns = cursor.fetchall()
        deletable = []
        skipped = []
        # Never delete the currently logged-in account.
        for target in targets:
            uid, full_name, legacy_role, active = target
            if uid == current_id:
                skipped.append(f"{full_name} (current account)")
                continue
            roles = get_user_roles(uid)
            is_admin_target = "ADMIN" in roles or legacy_role == "ADMIN"
            if is_admin_target and active:
                cursor.execute("""SELECT COUNT(DISTINCT u.user_id)
                                  FROM users u LEFT JOIN user_roles ur ON ur.user_id=u.user_id
                                  WHERE u.active=TRUE AND u.user_id<>%s
                                    AND (u.role='ADMIN' OR ur.role='ADMIN')""", (uid,))
                if (cursor.fetchone() or [0])[0] == 0:
                    skipped.append(f"{full_name} (last active administrator)")
                    continue
            used = False
            for schema_name, table_name, column_name in reference_columns:
                qs = str(schema_name).replace('"', '""')
                qt = str(table_name).replace('"', '""')
                qc = str(column_name).replace('"', '""')
                cursor.execute(f'SELECT 1 FROM "{qs}"."{qt}" WHERE "{qc}"=%s LIMIT 1', (uid,))
                if cursor.fetchone():
                    used = True
                    break
            if used:
                skipped.append(f"{full_name} (has workflow/history records)")
            else:
                deletable.append(uid)

        if deletable:
            cursor.execute("DELETE FROM user_roles WHERE user_id = ANY(%s)", (deletable,))
            cursor.execute("DELETE FROM users WHERE user_id = ANY(%s)", (deletable,))
        conn.commit()
        message = f"Deleted {len(deletable)} user(s)."
        if skipped:
            message += " Not deleted: " + "; ".join(skipped[:6])
            if len(skipped) > 6:
                message += f"; and {len(skipped)-6} more."
            message += " Accounts with history should be deactivated instead."
        return redirect(url_for("users", success=message))
    except Exception as exc:
        conn.rollback()
        return redirect(url_for("users", error=f"Bulk user action failed: {str(exc)}"))
    finally:
        cursor.close()
        conn.close()


# ============================================================
# ADD USER
# ============================================================

@app.route(
    "/users/add",
    methods=["POST"]
)
def add_user():

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    full_name = request.form.get(
        "full_name",
        ""
    ).strip()


    username = request.form.get(
        "username",
        ""
    ).strip()


    password = request.form.get(
        "password",
        ""
    )


    roles = request.form.getlist(
        "roles"
    )


    allowed_roles = [
        "ADMIN",
        "PREPARER",
        "INTERNAL_REVIEWER",
        "MANAGER",
        "PARTNER"
    ]


    if not full_name:

        return redirect(
            url_for(
                "users",
                error="Full name is required."
            )
        )


    if not username:

        return redirect(
            url_for(
                "users",
                error="Username is required."
            )
        )


    if not password:

        return redirect(
            url_for(
                "users",
                error="Password is required."
            )
        )


    if not roles:

        return redirect(
            url_for(
                "users",
                error="Please select at least one role."
            )
        )


    for role in roles:

        if role not in allowed_roles:

            return redirect(
                url_for(
                    "users",
                    error="Invalid role selected."
                )
            )


    try:

        password_hash = bcrypt.hashpw(
            password.encode("utf-8"),
            bcrypt.gensalt()
        ).decode("utf-8")


        conn = get_connection()
        cursor = conn.cursor()


        cursor.execute("""
            INSERT INTO users (
                username,
                password_hash,
                full_name,
                role
            )
            VALUES (%s, %s, %s, %s)
            RETURNING user_id
        """, (
            username,
            password_hash,
            full_name,
            roles[0]
        ))


        user_id = cursor.fetchone()[0]


        for role in roles:

            cursor.execute("""
                INSERT INTO user_roles (
                    user_id,
                    role
                )
                VALUES (%s, %s)
            """, (
                user_id,
                role
            ))


        conn.commit()


        cursor.close()
        conn.close()


        return redirect(
            url_for(
                "users",
                success="User added successfully."
            )
        )


    except Exception as e:

        if "duplicate key" in str(e).lower():

            message = (
                "Username already exists. "
                "Please use another username."
            )

        else:

            message = (
                f"Unable to add user: {str(e)}"
            )


        return redirect(
            url_for(
                "users",
                error=message
            )
        )


# ============================================================
# EDIT USER
# ============================================================

@app.route(
    "/users/edit/<int:user_id>",
    methods=["GET", "POST"]
)
def edit_user(user_id):

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    conn = get_connection()
    cursor = conn.cursor()


    cursor.execute("""
        SELECT
            user_id,
            full_name,
            username,
            active
        FROM users
        WHERE user_id = %s
    """, (user_id,))


    user = cursor.fetchone()


    if not user:

        cursor.close()
        conn.close()

        return redirect(
            url_for(
                "users",
                error="User not found."
            )
        )


    cursor.execute("""
        SELECT role
        FROM user_roles
        WHERE user_id = %s
    """, (user_id,))


    existing_roles = [
        row[0]
        for row in cursor.fetchall()
    ]


    if request.method == "POST":

        full_name = request.form.get(
            "full_name",
            ""
        ).strip()


        roles = request.form.getlist(
            "roles"
        )


        allowed_roles = [
            "ADMIN",
            "PREPARER",
            "INTERNAL_REVIEWER",
            "MANAGER",
            "PARTNER"
        ]


        if not full_name or not roles:

            cursor.close()
            conn.close()

            return redirect(
                url_for(
                    "edit_user",
                    user_id=user_id,
                    error=(
                        "Full name and at least "
                        "one role are required."
                    )
                )
            )


        for role in roles:

            if role not in allowed_roles:

                cursor.close()
                conn.close()

                return redirect(
                    url_for(
                        "edit_user",
                        user_id=user_id,
                        error="Invalid role selected."
                    )
                )


        cursor.execute("""
            UPDATE users
            SET
                full_name = %s,
                role = %s
            WHERE user_id = %s
        """, (
            full_name,
            roles[0],
            user_id
        ))


        cursor.execute("""
            DELETE FROM user_roles
            WHERE user_id = %s
        """, (user_id,))


        for role in roles:

            cursor.execute("""
                INSERT INTO user_roles (
                    user_id,
                    role
                )
                VALUES (%s, %s)
            """, (
                user_id,
                role
            ))


        conn.commit()


        cursor.close()
        conn.close()


        return redirect(
            url_for(
                "users",
                success="User updated successfully."
            )
        )


    cursor.close()
    conn.close()


    return render_template(
        "edit_user.html",
        user=user,
        existing_roles=existing_roles
    )


# ============================================================
# DEACTIVATE USER
# ============================================================

@app.route(
    "/users/deactivate/<int:user_id>",
    methods=["POST"]
)
def deactivate_user(user_id):

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    if user_id == session["user_id"]:

        return redirect(
            url_for(
                "users",
                error="You cannot deactivate your own account."
            )
        )


    conn = get_connection()
    cursor = conn.cursor()


    cursor.execute("""
        UPDATE users
        SET active = FALSE
        WHERE user_id = %s
    """, (user_id,))


    conn.commit()


    cursor.close()
    conn.close()


    return redirect(
        url_for(
            "users",
            success="User deactivated successfully."
        )
    )


# ============================================================
# DELETE USER (ADMIN ONLY)
# ============================================================

@app.route("/users/delete/<int:user_id>", methods=["POST"])
def delete_user(user_id):
    if not is_logged_in() or not is_admin():
        return redirect(url_for("dashboard"))

    if user_id == int(session.get("user_id", -1)):
        return redirect(url_for("users", error="You cannot delete your own logged-in account."))

    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT user_id, full_name, role, active FROM users WHERE user_id=%s", (user_id,))
        target = cursor.fetchone()
        if not target:
            return redirect(url_for("users", error="User not found."))

        # Do not allow removal of the last active administrator.
        target_roles = get_user_roles(user_id)
        if ("ADMIN" in target_roles or target[2] == "ADMIN") and target[3]:
            cursor.execute("""
                SELECT COUNT(DISTINCT u.user_id)
                FROM users u
                LEFT JOIN user_roles ur ON ur.user_id=u.user_id
                WHERE u.active=TRUE AND u.user_id<>%s
                  AND (u.role='ADMIN' OR ur.role='ADMIN')
            """, (user_id,))
            if (cursor.fetchone() or [0])[0] == 0:
                conn.rollback()
                return redirect(url_for("users", error="The last active Administrator cannot be deleted."))

        # Preserve audit/workflow history: only delete accounts that have never
        # been referenced by jobs, time entries, sign-offs, notifications, etc.
        reference_columns = [
            "user_id", "created_by", "updated_by", "recipient_user_id",
            "preparer_id", "internal_reviewer_id", "manager_reviewer_id",
            "partner_reviewer_id", "employee_id", "assigned_user_id",
        ]
        cursor.execute("""
            SELECT table_schema, table_name, column_name
            FROM information_schema.columns
            WHERE table_schema = current_schema()
              AND table_name NOT IN ('users', 'user_roles')
              AND column_name = ANY(%s)
            ORDER BY table_schema, table_name, column_name
        """, (reference_columns,))
        references = cursor.fetchall()
        used_in = []
        for schema_name, table_name, column_name in references:
            q_schema = str(schema_name).replace('"', '""')
            q_table = str(table_name).replace('"', '""')
            q_column = str(column_name).replace('"', '""')
            cursor.execute(
                f'SELECT COUNT(*) FROM "{q_schema}"."{q_table}" WHERE "{q_column}"=%s',
                (user_id,)
            )
            count = cursor.fetchone()[0]
            if count:
                used_in.append(f"{table_name}.{column_name}")

        if used_in:
            conn.rollback()
            return redirect(url_for(
                "users",
                error=(f"{target[1]} has existing job or workflow records ({', '.join(used_in[:4])}). "
                       "To preserve history, deactivate this account instead of deleting it.")
            ))

        cursor.execute("DELETE FROM user_roles WHERE user_id=%s", (user_id,))
        cursor.execute("DELETE FROM users WHERE user_id=%s", (user_id,))
        conn.commit()
        return redirect(url_for("users", success=f"User '{target[1]}' was deleted successfully."))
    except Exception as exc:
        conn.rollback()
        return redirect(url_for("users", error=f"Unable to delete user safely: {str(exc)}"))
    finally:
        cursor.close()
        conn.close()


# ============================================================
# ACTIVATE USER
# ============================================================

@app.route(
    "/users/activate/<int:user_id>",
    methods=["POST"]
)
def activate_user(user_id):

    if not is_logged_in() or not is_admin():

        return redirect(
            url_for("dashboard")
        )


    conn = get_connection()
    cursor = conn.cursor()


    cursor.execute("""
        UPDATE users
        SET active = TRUE
        WHERE user_id = %s
    """, (user_id,))


    conn.commit()


    cursor.close()
    conn.close()


    return redirect(
        url_for(
            "users",
            success="User activated successfully."
        )
    )


# ============================================================
# LOGOUT
# ============================================================

@app.route("/logout")
def logout():

    session.clear()

    return redirect(
        url_for("login")
    )


# ============================================================
# CLIENT ADMIN PORTAL ROUTES
# ============================================================

from client_admin import register_client_admin_routes

register_client_admin_routes(app)


# ============================================================
# RUN APPLICATION
# ============================================================

if __name__ == "__main__":

    app.run(
        host="127.0.0.1",
        port=5000,
        debug=True
    )