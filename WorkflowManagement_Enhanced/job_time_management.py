
from flask import Blueprint, render_template, request, redirect, url_for, session, flash, jsonify
import os
import re
import json
from database import get_connection
from datetime import datetime, date, timedelta
from decimal import Decimal, InvalidOperation
from io import BytesIO
from flask import send_file
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

jobtime_bp = Blueprint(
    "jobtime", __name__, url_prefix="/job-management",
    template_folder=os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")
)

STAGES = [
    ("PREPARER", "Preparer", "preparer_id"),
    ("INTERNAL_REVIEWER", "Reviewer", "internal_reviewer_id"),
    ("MANAGER", "Manager", "manager_reviewer_id"),
    ("PARTNER", "Partner", "partner_reviewer_id"),
]

def logged_in():
    return "user_id" in session

def roles_for_user(cur, user_id):
    try:
        cur.execute("SELECT role FROM user_roles WHERE user_id=%s ORDER BY role", (user_id,))
        roles = [r[0] for r in cur.fetchall()]
    except Exception:
        roles = []
    if not roles:
        cur.execute("SELECT role FROM users WHERE user_id=%s AND active=TRUE", (user_id,))
        row = cur.fetchone()
        roles = [row[0]] if row and row[0] else []
    return [str(x).upper() for x in roles]


# JOB CLOSURE / CONTROLLED REOPENING HELPERS
def can_manage_job_closure(roles):
    return any(str(role).upper() in ("ADMIN", "PARTNER", "SYSTEM ADMINISTRATOR", "SYSTEM_ADMINISTRATOR")
               for role in (roles or []))

def job_is_closed(cur, job_id):
    cur.execute("SELECT COALESCE(is_closed,FALSE) FROM jobs WHERE job_id=%s", (job_id,))
    row = cur.fetchone()
    return bool(row and row[0])

def active_job_edit_grant(cur, job_id, user_id):
    cur.execute("""
        SELECT MAX(request_id),
               STRING_AGG(DISTINCT requested_scope, ',' ORDER BY requested_scope),
               MAX(valid_until)
        FROM wm_job_edit_requests
        WHERE job_id=%s AND requested_by=%s
          AND status='Approved' AND valid_until > CURRENT_TIMESTAMP
        HAVING COUNT(*) > 0
    """, (job_id, user_id))
    return cur.fetchone()

def job_edit_is_allowed(cur, job_id, user_id, scope):
    if not job_is_closed(cur, job_id):
        return True
    grant = active_job_edit_grant(cur, job_id, user_id)
    if not grant:
        return False
    granted = {x.strip().upper() for x in str(grant[1] or "").split(",") if x.strip()}
    scope = str(scope or "").upper()
    return (scope == "TIME_ENTRIES" and bool(granted.intersection({"TIME_ENTRIES", "BOTH"}))) or (
        scope == "WORKSTREAM_SIGNOFFS" and bool(granted.intersection({"WORKSTREAM_SIGNOFFS", "BOTH"}))
    )

def audit_time_entry(cur, job_id, entry_id, actor_id, action, old_values=None,
                     new_values=None, source_request_id=None):
    cur.execute("""
        INSERT INTO wm_time_entry_audit
            (job_id,time_entry_id,actor_user_id,action,old_values,new_values,source_request_id)
        VALUES (%s,%s,%s,%s,%s::jsonb,%s::jsonb,%s)
    """, (
        job_id, entry_id, actor_id, action,
        json.dumps(old_values, default=str) if old_values is not None else None,
        json.dumps(new_values, default=str) if new_values is not None else None,
        source_request_id
    ))


def ensure_tables(cur):
    # Additive-only job tracking fields for priority, management company and order.
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS priority VARCHAR(20)")
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS management_company VARCHAR(255)")
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS order_reference VARCHAR(100)")
    cur.execute("""
        UPDATE jobs SET priority = CASE LOWER(priority)
            WHEN 'critical' THEN '1' WHEN 'high' THEN '2'
            WHEN 'medium' THEN '3' WHEN 'low' THEN '4'
            ELSE priority END
        WHERE LOWER(COALESCE(priority,'')) IN ('critical','high','medium','low')
    """)
    # Additive-only schema: does not alter or rename existing application tables.
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_job_signoffs (
            signoff_id BIGSERIAL PRIMARY KEY,
            job_id VARCHAR(120) NOT NULL,
            stage VARCHAR(30) NOT NULL,
            user_id INTEGER NOT NULL,
            status VARCHAR(20) NOT NULL DEFAULT 'Completed',
            remarks TEXT,
            signed_off_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(job_id, stage)
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_time_entries (
            time_entry_id BIGSERIAL PRIMARY KEY,
            job_id VARCHAR(120) NOT NULL,
            client_id INTEGER,
            user_id INTEGER NOT NULL,
            work_date DATE NOT NULL DEFAULT CURRENT_DATE,
            activity VARCHAR(100) NOT NULL,
            description TEXT,
            hours NUMERIC(8,2) NOT NULL CHECK (hours > 0),
            billable BOOLEAN NOT NULL DEFAULT TRUE,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    # Existing installations may still have the original 24-hour CHECK constraint.
    # Remove only CHECK constraints on wm_time_entries that impose hours <= 24.
    cur.execute("""
        DO $$
        DECLARE constraint_row RECORD;
        BEGIN
            FOR constraint_row IN
                SELECT conname
                FROM pg_constraint
                WHERE conrelid = 'wm_time_entries'::regclass
                  AND contype = 'c'
                  AND pg_get_constraintdef(oid) ILIKE '%hours%'
                  AND pg_get_constraintdef(oid) ILIKE '%24%'
            LOOP
                EXECUTE format('ALTER TABLE wm_time_entries DROP CONSTRAINT %I',
                               constraint_row.conname);
            END LOOP;
        END $$;
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_job_budgets (
            job_id VARCHAR(120) PRIMARY KEY,
            preparer_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
            reviewer_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
            manager_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
            partner_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
            updated_by INTEGER,
            updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    cur.execute("ALTER TABLE wm_job_budgets ADD COLUMN IF NOT EXISTS total_budget_hours NUMERIC(8,2) NOT NULL DEFAULT 0")
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_job_fees (
            job_id VARCHAR(120) PRIMARY KEY,
            quoted_fees NUMERIC(14,2) NOT NULL DEFAULT 0,
            agreed_fees NUMERIC(14,2) NOT NULL DEFAULT 0,
            invoiced_fees NUMERIC(14,2) NOT NULL DEFAULT 0,
            updated_by INTEGER,
            updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_wm_time_job ON wm_time_entries(job_id)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_wm_time_user_date ON wm_time_entries(user_id, work_date)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_wm_signoffs_job ON wm_job_signoffs(job_id)")
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_notifications (
            notification_id BIGSERIAL PRIMARY KEY,
            recipient_user_id INTEGER NOT NULL,
            job_id VARCHAR(120), event_type VARCHAR(40) NOT NULL,
            title VARCHAR(200) NOT NULL, message TEXT NOT NULL,
            created_by INTEGER, created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            read_at TIMESTAMP
        )
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_wm_notifications_user_unread ON wm_notifications(recipient_user_id, read_at, created_at DESC)")
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS job_intake_date DATE")
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS engagement_type VARCHAR(120)")
    cur.execute("ALTER TABLE wm_job_budgets ADD COLUMN IF NOT EXISTS total_budget_hours NUMERIC(8,2) NOT NULL DEFAULT 0")
    cur.execute("UPDATE wm_job_budgets SET total_budget_hours=preparer_hours+reviewer_hours+manager_hours+partner_hours WHERE total_budget_hours=0 AND (preparer_hours+reviewer_hours+manager_hours+partner_hours)>0")
    cur.execute("ALTER TABLE wm_time_entries ADD COLUMN IF NOT EXISTS billing_type VARCHAR(20) NOT NULL DEFAULT 'Billable'")
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_time_activities (
            activity_id BIGSERIAL PRIMARY KEY,
            activity_name VARCHAR(100) NOT NULL,
            active BOOLEAN NOT NULL DEFAULT TRUE,
            created_by INTEGER,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_wm_time_activities_name_lower ON wm_time_activities (LOWER(activity_name))")
    # Support both job-linked and non-job/internal/leave time entries.
    cur.execute("ALTER TABLE wm_time_entries ALTER COLUMN job_id DROP NOT NULL")
    cur.execute("ALTER TABLE wm_time_entries ADD COLUMN IF NOT EXISTS activity_code VARCHAR(20)")
    cur.execute("ALTER TABLE wm_time_entries ADD COLUMN IF NOT EXISTS entry_type VARCHAR(20) NOT NULL DEFAULT 'JOB'")
    cur.execute("ALTER TABLE wm_time_activities ADD COLUMN IF NOT EXISTS activity_code VARCHAR(20)")
    cur.execute("ALTER TABLE wm_time_activities ADD COLUMN IF NOT EXISTS activity_category VARCHAR(20) NOT NULL DEFAULT 'JOB'")
    cur.execute("ALTER TABLE wm_time_activities ADD COLUMN IF NOT EXISTS requires_job BOOLEAN NOT NULL DEFAULT TRUE")
    cur.execute("ALTER TABLE wm_time_activities ADD COLUMN IF NOT EXISTS default_billing_type VARCHAR(20) NOT NULL DEFAULT 'Non Billable'")
    cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_wm_time_activities_code ON wm_time_activities (activity_code) WHERE activity_code IS NOT NULL")
    # Seed and normalize standard Internal / Leave activities. This handles
    # older installations where activity names existed before activity codes.
    standard_internal_activities = [
        ('HLDY','Holiday','LEAVE',False,'Other'),
        ('HLFDY','Half Day Leave','LEAVE',False,'Other'),
        ('SCKLV','Sick/Casual Leave','LEAVE',False,'Other'),
        ('PRMSN','Permission','LEAVE',False,'Other'),
        ('ADMN','Admin','INTERNAL',False,'Non Billable'),
    ]
    activity_aliases = {
        'HLDY': ('holiday',),
        'HLFDY': ('half day leave',),
        'SCKLV': ('sick/casual leave',),
        'PRMSN': ('permission',),
        'ADMN': ('admin',),
    }
    for code, name, category, requires_job, billing in standard_internal_activities:
        aliases = activity_aliases[code]
        # Reserve standard codes for their matching standard activities.
        cur.execute("""
            UPDATE wm_time_activities
            SET activity_code=NULL
            WHERE activity_code=%s
              AND LOWER(TRIM(activity_name)) <> ALL(%s)
        """, (code, list(aliases)))
        # Insert missing canonical activity; ignore either name/code conflicts.
        cur.execute("""
            INSERT INTO wm_time_activities
                (activity_code, activity_name, activity_category, requires_job, default_billing_type, active)
            VALUES (%s,%s,%s,%s,%s,TRUE)
            ON CONFLICT DO NOTHING
        """, (code, name, category, requires_job, billing))
        # Clear any stale non-standard code on the matching legacy activity row.
        cur.execute("""
            UPDATE wm_time_activities
            SET activity_code=NULL
            WHERE LOWER(TRIM(activity_name)) = ANY(%s)
              AND activity_code IS NOT NULL AND activity_code<>%s
        """, (list(aliases), code))
        # Normalize canonical names and legacy aliases.
        cur.execute("""
            UPDATE wm_time_activities
            SET activity_code=%s, activity_category=%s, requires_job=%s,
                default_billing_type=%s, active=TRUE
            WHERE LOWER(TRIM(activity_name)) = ANY(%s)
              AND (activity_code IS NULL OR activity_code=%s)
        """, (code, category, requires_job, billing, list(aliases), code))
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_signoff_history (
            history_id BIGSERIAL PRIMARY KEY, job_id VARCHAR(120) NOT NULL,
            stage VARCHAR(30) NOT NULL, user_id INTEGER NOT NULL,
            action VARCHAR(20) NOT NULL, remarks TEXT,
            action_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)

    # Additive job-closure schema; existing jobs and time entries are retained.
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS is_closed BOOLEAN NOT NULL DEFAULT FALSE")
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS closed_at TIMESTAMP")
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS closed_by INTEGER")
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS closure_remarks TEXT")
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS reopened_at TIMESTAMP")
    cur.execute("ALTER TABLE jobs ADD COLUMN IF NOT EXISTS reopened_by INTEGER")
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_job_closure_history (
            closure_history_id BIGSERIAL PRIMARY KEY,
            job_id VARCHAR(120) NOT NULL,
            event_type VARCHAR(40) NOT NULL,
            actor_user_id INTEGER NOT NULL,
            remarks TEXT,
            event_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            related_request_id BIGINT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_job_edit_requests (
            request_id BIGSERIAL PRIMARY KEY,
            job_id VARCHAR(120) NOT NULL,
            requested_by INTEGER NOT NULL,
            requested_scope VARCHAR(30) NOT NULL
                CHECK (requested_scope IN ('TIME_ENTRIES','WORKSTREAM_SIGNOFFS','BOTH')),
            reason TEXT NOT NULL,
            status VARCHAR(20) NOT NULL DEFAULT 'Pending'
                CHECK (status IN ('Pending','Approved','Rejected','Revoked')),
            decided_by INTEGER,
            decision_note TEXT,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            decided_at TIMESTAMP,
            valid_until TIMESTAMP
        )
    """)
    cur.execute("""
        CREATE UNIQUE INDEX IF NOT EXISTS uq_wm_pending_job_edit_request
        ON wm_job_edit_requests(job_id,requested_by) WHERE status='Pending'
    """)
    cur.execute("""
        CREATE INDEX IF NOT EXISTS idx_wm_job_edit_requests_job_status
        ON wm_job_edit_requests(job_id,status,created_at DESC)
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_time_entry_audit (
            audit_id BIGSERIAL PRIMARY KEY,
            job_id VARCHAR(120) NOT NULL,
            time_entry_id BIGINT,
            actor_user_id INTEGER NOT NULL,
            action VARCHAR(20) NOT NULL,
            old_values JSONB,
            new_values JSONB,
            source_request_id BIGINT,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS wm_job_signoff_audit (
            audit_id BIGSERIAL PRIMARY KEY,
            job_id VARCHAR(120) NOT NULL,
            stage VARCHAR(30) NOT NULL,
            actor_user_id INTEGER NOT NULL,
            action VARCHAR(30) NOT NULL,
            old_values JSONB,
            new_values JSONB,
            source_request_id BIGINT,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_wm_closure_history_job ON wm_job_closure_history(job_id,event_at DESC)")


def get_custom_activities(cur):
    cur.execute("SELECT activity_name FROM wm_time_activities WHERE active=TRUE AND requires_job=TRUE ORDER BY LOWER(activity_name)")
    return [r[0] for r in cur.fetchall()]


def activities_for_stage(own_stage, roles, custom_activities=None):
    """Return the time-entry activity options permitted for the assigned stage."""
    all_core = ["Preparation", "Internal Review", "Manager Review", "Partner Review", "Client Meeting", "Other"]
    if not own_stage:
        return []
    if own_stage in ("MANAGER", "PARTNER"):
        allowed = list(all_core)
    elif own_stage == "PREPARER":
        allowed = ["Preparation", "Client Meeting", "Other"]
    elif own_stage == "INTERNAL_REVIEWER":
        allowed = ["Preparation", "Internal Review"]
    else:
        allowed = ["Preparation", "Client Meeting", "Other"]
    for name in custom_activities or []:
        if name and name not in allowed:
            allowed.append(name)
    return allowed


def assigned_stage_for_job(job, user_id):
    assigned_ids = job[4:8]
    stage_names = ["PREPARER", "INTERNAL_REVIEWER", "MANAGER", "PARTNER"]
    for stage_name, assigned_id in zip(stage_names, assigned_ids):
        if str(assigned_id) == str(user_id):
            return stage_name
    return None


def get_jobs(cur, user_id, roles):
    admin = any(role in roles for role in ("ADMIN", "PARTNER", "SYSTEM ADMINISTRATOR", "SYSTEM_ADMINISTRATOR"))
    if admin:
        cur.execute("""
            SELECT j.job_id, j.job_name, c.client_id, c.client_name,
                   j.preparer_id, j.internal_reviewer_id, j.manager_reviewer_id, j.partner_reviewer_id,
                   p.full_name, ir.full_name, mr.full_name, pr.full_name
            FROM jobs j
            LEFT JOIN LATERAL (
                SELECT
                    MIN(cj_link.client_id) AS client_id,
                    STRING_AGG(DISTINCT c_link.client_name, ', ' ORDER BY c_link.client_name) AS client_name,
                    STRING_AGG(DISTINCT c_link.email, ', ' ORDER BY c_link.email) AS email
                FROM client_jobs cj_link
                JOIN clients c_link ON c_link.client_id = cj_link.client_id
                WHERE cj_link.job_id = j.job_id
                  AND cj_link.active = TRUE
            ) c ON TRUE
            LEFT JOIN users p ON p.user_id=j.preparer_id
            LEFT JOIN users ir ON ir.user_id=j.internal_reviewer_id
            LEFT JOIN users mr ON mr.user_id=j.manager_reviewer_id
            LEFT JOIN users pr ON pr.user_id=j.partner_reviewer_id
            ORDER BY j.job_name
        """)
    else:
        cur.execute("""
            SELECT DISTINCT j.job_id, j.job_name, cj.client_id, c.client_name,
                   j.preparer_id, j.internal_reviewer_id, j.manager_reviewer_id, j.partner_reviewer_id,
                   p.full_name, ir.full_name, mr.full_name, pr.full_name
            FROM jobs j
            LEFT JOIN client_jobs cj ON cj.job_id=j.job_id AND cj.active=TRUE
            LEFT JOIN clients c ON c.client_id=cj.client_id
            LEFT JOIN users p ON p.user_id=j.preparer_id
            LEFT JOIN users ir ON ir.user_id=j.internal_reviewer_id
            LEFT JOIN users mr ON mr.user_id=j.manager_reviewer_id
            LEFT JOIN users pr ON pr.user_id=j.partner_reviewer_id
            WHERE j.preparer_id=%s OR j.internal_reviewer_id=%s
               OR j.manager_reviewer_id=%s OR j.partner_reviewer_id=%s
            ORDER BY j.job_name
        """, (user_id, user_id, user_id, user_id))
    return cur.fetchall()

@jobtime_bp.route("/", methods=["GET", "POST"])
def index():
    if not logged_in():
        return redirect(url_for("login"))
    conn = get_connection()
    cur = conn.cursor()
    try:
        ensure_tables(cur)
        conn.commit()
        roles = roles_for_user(cur, session["user_id"])
        is_admin = "ADMIN" in roles
        can_report = any(role in roles for role in ("ADMIN", "MANAGER", "PARTNER"))
        jobs = get_jobs(cur, session["user_id"], roles)
        job_ids = [j[0] for j in jobs]

        if request.method == "POST":
            action = request.form.get("action", "")
            # Internal / Leave entries are independent records and never require a client job.
            if action == "internal_time":
                code = request.form.get("activity_code", "").strip().upper()
                work_date_text = request.form.get("work_date", "").strip()
                description = request.form.get("description", "").strip()
                try:
                    hours = Decimal(request.form.get("hours", "0"))
                    work_date = datetime.strptime(work_date_text, "%Y-%m-%d").date()
                    if hours <= 0 or hours > 24:
                        raise ValueError()
                    # A full-day Holiday must be booked for the complete company target.
                    if code == "HLDY":
                        cur.execute("SELECT setting_value FROM company_working_time_setting WHERE setting_key='working_season'")
                        holiday_season = cur.fetchone()
                        holiday_target = Decimal("9.00") if holiday_season and holiday_season[0] == "SEASONAL" else Decimal("8.00")
                        hours = holiday_target
                except (InvalidOperation, ValueError, TypeError):
                    flash("Enter a valid work date and hours greater than 0 and up to 24.", "error")
                    return redirect(url_for("jobtime.index", selected=request.args.get("selected") or None,
                                             work_date=work_date_text or None) + "#internal-leave-entry-panel")
                standard = {
                    'HLDY': ('Holiday','LEAVE','Other'),
                    'HLFDY': ('Half Day Leave','LEAVE','Other'),
                    'SCKLV': ('Sick/Casual Leave','LEAVE','Other'),
                    'PRMSN': ('Permission','LEAVE','Other'),
                    'ADMN': ('Admin','INTERNAL','Non Billable'),
                }
                if code not in standard:
                    flash("Select a valid Internal / Leave activity.", "error")
                    return redirect(url_for("jobtime.index", work_date=work_date.isoformat()) + "#internal-leave-entry-panel")
                activity_name, category, default_billing = standard[code]
                cur.execute("""
                    SELECT activity_code,activity_name,activity_category,default_billing_type
                    FROM wm_time_activities
                    WHERE activity_code=%s
                    LIMIT 1
                """, (code,))
                activity_row = cur.fetchone()
                if not activity_row:
                    cur.execute("""
                        INSERT INTO wm_time_activities
                            (activity_code,activity_name,activity_category,requires_job,default_billing_type,active)
                        VALUES (%s,%s,%s,FALSE,%s,TRUE)
                        ON CONFLICT DO NOTHING
                    """, (code,activity_name,category,default_billing))
                    cur.execute("""
                        SELECT activity_code,activity_name,activity_category,default_billing_type
                        FROM wm_time_activities
                        WHERE activity_code=%s OR LOWER(TRIM(activity_name))=LOWER(%s)
                        ORDER BY CASE WHEN activity_code=%s THEN 0 ELSE 1 END
                        LIMIT 1
                    """, (code,activity_name,code))
                    activity_row = cur.fetchone()
                if not activity_row:
                    flash("The selected activity could not be initialized. Please contact the administrator.", "error")
                    return redirect(url_for("jobtime.index", work_date=work_date.isoformat()) + "#internal-leave-entry-panel")
                cur.execute("""
                    INSERT INTO wm_time_entries
                        (job_id,client_id,user_id,work_date,activity,activity_code,entry_type,
                         description,hours,billable,billing_type)
                    VALUES (NULL,NULL,%s,%s,%s,%s,'NON_JOB',%s,%s,FALSE,%s)
                """, (session["user_id"], work_date, activity_row[1], activity_row[0],
                      description, hours, activity_row[3] or "Other"))
                conn.commit()
                flash("Internal / Leave time entry saved separately from client job time.", "success")
                return redirect(url_for("jobtime.index", selected=request.form.get("selected_job") or None,
                                         work_date=work_date.isoformat()) + "#internal-leave-entry-panel")

            if action in ("edit_internal_time", "delete_internal_time"):
                try:
                    entry_id = int(request.form.get("time_entry_id", "0"))
                except (TypeError, ValueError):
                    entry_id = 0
                cur.execute("""
                    SELECT user_id, activity_code
                    FROM wm_time_entries
                    WHERE time_entry_id=%s AND job_id IS NULL
                      AND (entry_type='NON_JOB' OR entry_type IS NULL)
                """, (entry_id,))
                internal_owner = cur.fetchone()
                if not entry_id or not internal_owner:
                    flash("Internal / Leave entry was not found.", "error")
                elif "ADMIN" not in roles and str(internal_owner[0]) != str(session["user_id"]):
                    flash("You can edit or delete only your own Internal / Leave entries.", "error")
                elif action == "delete_internal_time":
                    cur.execute("""
                        DELETE FROM wm_time_entries
                        WHERE time_entry_id=%s AND job_id IS NULL
                          AND (entry_type='NON_JOB' OR entry_type IS NULL)
                    """, (entry_id,))
                    conn.commit()
                    flash("Internal / Leave entry deleted.", "success")
                else:
                    code = request.form.get("activity_code", "").strip().upper()
                    description = request.form.get("description", "").strip()
                    work_date_text = request.form.get("work_date", "").strip()
                    try:
                        hours = Decimal(request.form.get("hours", "0"))
                        work_date = datetime.strptime(work_date_text, "%Y-%m-%d").date()
                        standard = {
                            "HLDY": ("Holiday", "Other"),
                            "HLFDY": ("Half Day Leave", "Other"),
                            "SCKLV": ("Sick/Casual Leave", "Other"),
                            "PRMSN": ("Permission", "Other"),
                            "ADMN": ("Admin", "Non Billable"),
                        }
                        if code not in standard or hours <= 0 or hours > 24:
                            raise ValueError()
                        if code == "HLDY":
                            cur.execute("SELECT setting_value FROM company_working_time_setting WHERE setting_key='working_season'")
                            holiday_season = cur.fetchone()
                            holiday_target = Decimal("9.00") if holiday_season and holiday_season[0] == "SEASONAL" else Decimal("8.00")
                            hours = holiday_target
                    except (InvalidOperation, ValueError, TypeError):
                        flash("Enter a valid activity, date and hours greater than 0 and up to 24.", "error")
                        return redirect(url_for("jobtime.index", work_date=work_date_text or None) + "#internal-leave-entry-panel")
                    activity_name, billing_type = standard[code]
                    cur.execute("""
                        UPDATE wm_time_entries
                        SET work_date=%s, activity=%s, activity_code=%s,
                            description=%s, hours=%s, billing_type=%s, billable=FALSE,
                            entry_type='NON_JOB', client_id=NULL, job_id=NULL
                        WHERE time_entry_id=%s AND job_id IS NULL
                    """, (work_date, activity_name, code, description, hours, billing_type, entry_id))
                    conn.commit()
                    flash("Internal / Leave entry updated.", "success")
                    return redirect(url_for("jobtime.index", work_date=work_date.isoformat()) + "#internal-leave-entry-panel")
                return redirect(url_for("jobtime.index", work_date=request.form.get("work_date") or None) + "#internal-leave-entry-panel")

            job_id = request.form.get("job_id", "").strip()
            job = next((j for j in jobs if str(j[0]) == job_id), None)
            if not job:
                flash("Please select a job assigned to you.", "error")
                return redirect(url_for("jobtime.index"))

            # A closed job can only be changed through an approved, employee-specific request.
            if action == "request_edit":
                if not job_is_closed(cur, job_id):
                    flash("This job is open. Use the normal workflow permissions.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                if not any(str(x) == str(session["user_id"]) for x in job[4:8]):
                    flash("Only an employee assigned to this job can request a correction window.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                requested_scope = request.form.get("requested_scope", "").strip().upper()
                reason = request.form.get("reason", "").strip()
                if requested_scope not in ("TIME_ENTRIES", "WORKSTREAM_SIGNOFFS", "BOTH") or not reason:
                    flash("Select a correction scope and provide the reason.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                try:
                    cur.execute("""
                        INSERT INTO wm_job_edit_requests(job_id,requested_by,requested_scope,reason)
                        VALUES (%s,%s,%s,%s)
                    """, (job_id, session["user_id"], requested_scope, reason))
                    cur.execute("""
                        INSERT INTO wm_job_closure_history(job_id,event_type,actor_user_id,remarks)
                        VALUES (%s,'EDIT_REQUESTED',%s,%s)
                    """, (job_id, session["user_id"], f"Scope: {requested_scope}. {reason}"))
                    conn.commit()
                    flash("Correction request submitted to the Partner / System Administrator.", "success")
                except Exception as exc:
                    conn.rollback()
                    if "uq_wm_pending_job_edit_request" in str(exc) or "duplicate key" in str(exc).lower():
                        flash("You already have a pending correction request for this job.", "error")
                    else:
                        raise
                return redirect(url_for("jobtime.index", selected=job_id))

            if action in ("close_job", "reopen_job"):
                if not can_manage_job_closure(roles):
                    flash("Only a Partner or System Administrator can close or reopen a job.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                closure_reason = request.form.get("closure_reason", "").strip()
                if not closure_reason:
                    flash("A reason is required for job closure or reopening.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                if action == "close_job":
                    if job_is_closed(cur, job_id):
                        flash("This job is already closed.", "error")
                        return redirect(url_for("jobtime.index", selected=job_id))
                    required = [x[0] for x in STAGES]
                    cur.execute("SELECT stage,status FROM wm_job_signoffs WHERE job_id=%s", (job_id,))
                    status_map = {str(r[0]).upper(): str(r[1]).strip().lower() for r in cur.fetchall()}
                    missing = [stage for stage in required if status_map.get(stage) != "completed"]
                    if missing:
                        label_map = {
                            "PREPARER": "Preparation",
                            "INTERNAL_REVIEWER": "Internal Review",
                            "MANAGER": "Manager Review",
                            "PARTNER": "Partner Review"
                        }
                        flash("Job cannot be closed. Outstanding required sign-offs: " +
                              ", ".join(label_map.get(x, x) for x in missing), "error")
                        return redirect(url_for("jobtime.index", selected=job_id))
                    cur.execute("""
                        UPDATE jobs
                        SET is_closed=TRUE, closed_at=CURRENT_TIMESTAMP, closed_by=%s,
                            closure_remarks=%s, current_stage='Completed',
                            overall_status='Completed', updated_at=CURRENT_TIMESTAMP
                        WHERE job_id=%s
                    """, (session["user_id"], closure_reason, job_id))
                    cur.execute("""
                        UPDATE workflow
                        SET status='Completed',
                            completed_at=COALESCE(completed_at,CURRENT_TIMESTAMP),
                            updated_at=CURRENT_TIMESTAMP
                        WHERE job_id=%s
                          AND stage IN ('Preparer','Internal Review','Manager Review','Partner Review')
                    """, (job_id,))
                    cur.execute("""
                        UPDATE wm_job_edit_requests
                        SET status='Revoked', decided_by=%s, decided_at=CURRENT_TIMESTAMP,
                            decision_note='Revoked because the job was formally closed again.',
                            valid_until=NULL
                        WHERE job_id=%s AND status IN ('Pending','Approved')
                    """, (session["user_id"], job_id))
                    cur.execute("""
                        INSERT INTO workflow_history(job_id,stage,action,old_status,new_status,comment,updated_by)
                        VALUES (%s,'JOB','JOB CLOSED','In Progress','Completed',%s,%s)
                    """, (job_id, closure_reason, session["user_id"]))
                    cur.execute("""
                        INSERT INTO wm_job_closure_history(job_id,event_type,actor_user_id,remarks)
                        VALUES (%s,'CLOSED',%s,%s)
                    """, (job_id, session["user_id"], closure_reason))
                    conn.commit()
                    flash("Job closed. Workstream sign-offs and job time entries are now view only.", "success")
                else:
                    if not job_is_closed(cur, job_id):
                        flash("This job is already open.", "error")
                        return redirect(url_for("jobtime.index", selected=job_id))
                    reopen_stage = request.form.get("reopen_stage", "PARTNER").strip().upper()
                    stage_order = [x[0] for x in STAGES]
                    if reopen_stage not in stage_order:
                        flash("Select a valid workflow stage for reopening.", "error")
                        return redirect(url_for("jobtime.index", selected=job_id))
                    stage_index = stage_order.index(reopen_stage)
                    workflow_labels = ["Preparer", "Internal Review", "Manager Review", "Partner Review"]
                    stage_label = workflow_labels[stage_index]
                    for code, _label, _column in STAGES[stage_index:]:
                        cur.execute("""
                            SELECT status,user_id,remarks,signed_off_at
                            FROM wm_job_signoffs WHERE job_id=%s AND stage=%s
                            FOR UPDATE
                        """, (job_id, code))
                        prior = cur.fetchone()
                        if prior:
                            cur.execute("""
                                INSERT INTO wm_job_signoff_audit
                                    (job_id,stage,actor_user_id,action,old_values,new_values)
                                VALUES (%s,%s,%s,'REOPENED',%s::jsonb,%s::jsonb)
                            """, (
                                job_id, code, session["user_id"],
                                json.dumps({"status": prior[0], "user_id": prior[1],
                                            "remarks": prior[2], "signed_off_at": str(prior[3])}, default=str),
                                json.dumps({"status": "Pending",
                                            "remarks": f"Reopened: {closure_reason}"}, default=str)
                            ))
                            # Remove the current sign-off row so it no longer appears signed off.
                            # The prior sign-off remains preserved in wm_signoff_history and audit.
                            cur.execute("DELETE FROM wm_job_signoffs WHERE job_id=%s AND stage=%s", (job_id, code))
                        cur.execute("""
                            INSERT INTO wm_signoff_history(job_id,stage,user_id,action,remarks)
                            VALUES (%s,%s,%s,'REOPENED',%s)
                        """, (job_id, code, session["user_id"], closure_reason))
                    for idx, workflow_label in enumerate(workflow_labels):
                        if idx < stage_index:
                            continue
                        next_status = "In Progress" if idx == stage_index else "Pending"
                        cur.execute("""
                            UPDATE workflow
                            SET status=%s,
                                started_at=CASE WHEN %s='In Progress' THEN CURRENT_TIMESTAMP ELSE started_at END,
                                completed_at=NULL, comment=%s, updated_at=CURRENT_TIMESTAMP
                            WHERE job_id=%s AND stage=%s
                        """, (next_status, next_status, f"Reopened: {closure_reason}", job_id, workflow_label))
                    cur.execute("""
                        UPDATE jobs
                        SET is_closed=FALSE, closed_at=NULL, closed_by=NULL,
                            closure_remarks=NULL, reopened_at=CURRENT_TIMESTAMP,
                            reopened_by=%s, current_stage=%s, overall_status='In Progress',
                            updated_at=CURRENT_TIMESTAMP
                        WHERE job_id=%s
                    """, (session["user_id"], stage_label, job_id))
                    cur.execute("""
                        UPDATE wm_job_edit_requests
                        SET status='Revoked', decided_by=%s, decided_at=CURRENT_TIMESTAMP,
                            decision_note='Revoked because the job was formally reopened.', valid_until=NULL
                        WHERE job_id=%s AND status IN ('Pending','Approved')
                    """, (session["user_id"], job_id))
                    cur.execute("""
                        INSERT INTO wm_job_closure_history(job_id,event_type,actor_user_id,remarks)
                        VALUES (%s,'REOPENED',%s,%s)
                    """, (job_id, session["user_id"], f"Reopened from {stage_label}. {closure_reason}"))
                    cur.execute("""
                        INSERT INTO workflow_history(job_id,stage,action,old_status,new_status,comment,updated_by)
                        VALUES (%s,%s,'JOB REOPENED','Completed','In Progress',%s,%s)
                    """, (job_id, stage_label, closure_reason, session["user_id"]))
                    conn.commit()
                    flash(f"Job reopened from {stage_label}. Normal workflow permissions now apply.", "success")
                return redirect(url_for("jobtime.index", selected=job_id))

            if action == "decide_edit_request":
                if not job_is_closed(cur, job_id):
                    flash("This job is currently open. A closed-job correction request cannot be approved.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                if not can_manage_job_closure(roles):
                    flash("Only a Partner or System Administrator can approve correction requests.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                try:
                    request_id = int(request.form.get("request_id", "0"))
                    valid_hours = int(request.form.get("valid_hours", "24") or "24")
                except (TypeError, ValueError):
                    request_id, valid_hours = 0, 0
                decision = request.form.get("decision", "").strip().lower()
                decision_note = request.form.get("decision_note", "").strip()
                if decision not in ("approve", "reject") or not request_id or not (1 <= valid_hours <= 72):
                    flash("Choose Approve or Reject and a valid approval window of 1–72 hours.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                if decision == "reject" and not decision_note:
                    flash("A reason is required when rejecting a correction request.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                cur.execute("""
                    SELECT job_id,requested_by,requested_scope,status
                    FROM wm_job_edit_requests WHERE request_id=%s FOR UPDATE
                """, (request_id,))
                edit_request = cur.fetchone()
                if not edit_request or str(edit_request[0]) != str(job_id) or edit_request[3] != "Pending":
                    flash("The correction request is no longer pending.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                if decision == "approve":
                    cur.execute("""
                        UPDATE wm_job_edit_requests
                        SET status='Approved', decided_by=%s, decided_at=CURRENT_TIMESTAMP,
                            decision_note=%s,
                            valid_until=CURRENT_TIMESTAMP + (%s * INTERVAL '1 hour')
                        WHERE request_id=%s
                    """, (session["user_id"], decision_note or "Approved", valid_hours, request_id))
                    event_type = "EDIT_REQUEST_APPROVED"
                    event_note = f"Approved {edit_request[2]} for user #{edit_request[1]} for {valid_hours} hour(s)."
                    flash("Correction request approved. The employee now has a restricted edit window.", "success")
                else:
                    cur.execute("""
                        UPDATE wm_job_edit_requests
                        SET status='Rejected', decided_by=%s, decided_at=CURRENT_TIMESTAMP,
                            decision_note=%s, valid_until=NULL
                        WHERE request_id=%s
                    """, (session["user_id"], decision_note, request_id))
                    event_type = "EDIT_REQUEST_REJECTED"
                    event_note = f"Rejected request #{request_id}. {decision_note}"
                    flash("Correction request rejected.", "success")
                cur.execute("""
                    INSERT INTO wm_job_closure_history(job_id,event_type,actor_user_id,remarks,related_request_id)
                    VALUES (%s,%s,%s,%s,%s)
                """, (job_id, event_type, session["user_id"], event_note, request_id))
                conn.commit()
                return redirect(url_for("jobtime.index", selected=job_id))

            # Closed jobs allow only approved existing-entry amendments or sign-off amendments.
            # New time entries and deletion remain disabled even during a correction window.
            if job_is_closed(cur, job_id):
                permitted = (
                    action == "edit_time" and job_edit_is_allowed(cur, job_id, session["user_id"], "TIME_ENTRIES")
                ) or (
                    action == "signoff" and job_edit_is_allowed(cur, job_id, session["user_id"], "WORKSTREAM_SIGNOFFS")
                )
                if not permitted:
                    flash("This job is closed. A Partner or System Administrator must approve a correction request before this change can be made.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                if action == "signoff" and request.form.get("decision", "approve").lower() != "approve":
                    flash("A completed sign-off cannot be returned or rejected after closure. The approved window permits an amendment only.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))

            if action == "add_activity":
                if not any(role in roles for role in ("ADMIN", "PARTNER")):
                    flash("Only Admin or Partner can add shared time-entry activities.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                activity_name = request.form.get("activity_name", "").strip()
                if not activity_name or len(activity_name) > 100:
                    flash("Enter an activity name between 1 and 100 characters.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                cur.execute("SELECT activity_id FROM wm_time_activities WHERE LOWER(activity_name)=LOWER(%s)", (activity_name,))
                if cur.fetchone():
                    flash("That activity already exists.", "error")
                else:
                    cur.execute("INSERT INTO wm_time_activities(activity_name,created_by) VALUES (%s,%s)",
                                (activity_name, session["user_id"]))
                    conn.commit()
                    flash("New activity added. It is now available in the time-entry activity list.", "success")
                return redirect(url_for("jobtime.index", selected=job_id, work_date=request.form.get("work_date") or None))

            if action == "signoff":
                stage = request.form.get("stage", "").upper()
                stage_def = next((x for x in STAGES if x[0] == stage), None)
                if not stage_def:
                    flash("Invalid sign-off stage.", "error")
                    return redirect(url_for("jobtime.index"))
                assigned_user_id = job[4 + [x[0] for x in STAGES].index(stage)]
                if not is_admin and str(assigned_user_id) != str(session["user_id"]):
                    flash("Only the assigned employee or an administrator can sign off this stage.", "error")
                    return redirect(url_for("jobtime.index"))
                stage_order = [x[0] for x in STAGES]
                stage_index = stage_order.index(stage)
                if stage_index:
                    cur.execute("SELECT status FROM wm_job_signoffs WHERE job_id=%s AND stage=%s", (job_id, stage_order[stage_index - 1]))
                    previous = cur.fetchone()
                    if not previous or previous[0] != 'Completed':
                        flash("The previous workflow stage must be approved first.", "error")
                        return redirect(url_for("jobtime.index", selected=job_id))
                decision = request.form.get("decision", "approve").lower()
                remarks = request.form.get("remarks", "").strip()
                if decision not in ("approve", "return", "reject"):
                    flash("Invalid workflow action.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                if decision in ("return", "reject") and not remarks:
                    flash("Comments are required when returning or rejecting work.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))
                status = {"approve":"Completed", "return":"Returned", "reject":"Rejected"}[decision]
                cur.execute("""
                    SELECT status,user_id,remarks,signed_off_at
                    FROM wm_job_signoffs WHERE job_id=%s AND stage=%s
                """, (job_id, stage))
                previous_signoff = cur.fetchone()
                active_grant = active_job_edit_grant(cur, job_id, session["user_id"]) if job_is_closed(cur, job_id) else None
                cur.execute("""
                    INSERT INTO wm_job_signoffs(job_id,stage,user_id,status,remarks,signed_off_at)
                    VALUES (%s,%s,%s,%s,%s,CURRENT_TIMESTAMP)
                    ON CONFLICT(job_id,stage) DO UPDATE SET user_id=EXCLUDED.user_id,
                      status=EXCLUDED.status, remarks=EXCLUDED.remarks, signed_off_at=CURRENT_TIMESTAMP
                """, (job_id, stage, session["user_id"], status, remarks))
                cur.execute("INSERT INTO wm_signoff_history(job_id,stage,user_id,action,remarks) VALUES (%s,%s,%s,%s,%s)",
                            (job_id, stage, session["user_id"], decision.upper(), remarks))
                cur.execute("""
                    INSERT INTO wm_job_signoff_audit
                        (job_id,stage,actor_user_id,action,old_values,new_values,source_request_id)
                    VALUES (%s,%s,%s,%s,%s::jsonb,%s::jsonb,%s)
                """, (
                    job_id, stage, session["user_id"],
                    "AMEND_AFTER_CLOSURE" if active_grant else decision.upper(),
                    json.dumps({"status": previous_signoff[0], "user_id": previous_signoff[1],
                                "remarks": previous_signoff[2], "signed_off_at": str(previous_signoff[3])}, default=str)
                    if previous_signoff else None,
                    json.dumps({"status": status, "user_id": session["user_id"], "remarks": remarks}, default=str),
                    active_grant[0] if active_grant else None
                ))
                # Notify the next workflow owner with a clear greeting and complete job context.
                cur.execute("""SELECT job_id, job_name, engagement_type, year_end,
                                      preparer_id, internal_reviewer_id, manager_reviewer_id, partner_reviewer_id
                               FROM jobs WHERE job_id=%s""", (job_id,))
                job_info = cur.fetchone()
                stage_rows = [
                    ("PREPARER", "Preparation", job_info[4] if job_info else None),
                    ("INTERNAL_REVIEWER", "Internal Review", job_info[5] if job_info else None),
                    ("MANAGER", "Manager Review", job_info[6] if job_info else None),
                    ("PARTNER", "Partner Review", job_info[7] if job_info else None),
                ]
                stage_index = next((i for i, item in enumerate(stage_rows) if item[0] == stage), 0)
                if status == "Completed":
                    next_row = stage_rows[stage_index + 1] if stage_index + 1 < len(stage_rows) else None
                    target_id = next_row[2] if next_row else None
                    if stage_index == 0:
                        action_line = "The Preparation stage has been completed and is ready for Internal Review."
                    elif stage_index == 1:
                        action_line = "The Internal Review stage has been completed and is ready for Manager Review."
                    elif stage_index == 2:
                        action_line = "The Manager Review stage has been completed and is ready for Partner Review."
                    else:
                        action_line = "The Partner Review stage has been completed. Please proceed with the subsequent steps."
                    title = f"{stage_rows[stage_index][1]} completed"
                else:
                    previous_row = stage_rows[stage_index - 1] if stage_index > 0 else stage_rows[stage_index]
                    target_id = previous_row[2]
                    action_line = f"The {stage_rows[stage_index][1]} stage has been {status.lower()}. Please review the update."
                    title = f"{stage_rows[stage_index][1]} {status.lower()}"
                recipients = {int(target_id)} if target_id is not None else set()
                cur.execute("""SELECT DISTINCT u.user_id FROM users u LEFT JOIN user_roles ur ON ur.user_id=u.user_id
                               WHERE u.active=TRUE AND (u.role IN ('ADMIN','PARTNER') OR ur.role IN ('ADMIN','PARTNER'))""")
                recipients.update(int(x[0]) for x in cur.fetchall() if x[0] is not None)
                recipients.discard(int(session["user_id"]))
                year_end_value = job_info[3].strftime("%m/%d/%Y") if job_info and hasattr(job_info[3], "strftime") else (str(job_info[3]) if job_info and job_info[3] else "Not specified")
                for recipient_id in recipients:
                    cur.execute("SELECT full_name FROM users WHERE user_id=%s", (recipient_id,))
                    recipient_row = cur.fetchone()
                    recipient_name = recipient_row[0] if recipient_row and recipient_row[0] else "Colleague"
                    details = (f"Job ID: {job_info[0]}\nJob Name: {job_info[1] or 'Not specified'}\n"
                               f"Engagement Type: {job_info[2] or 'Not specified'}\nYear End: {year_end_value}")
                    message = f"Hi {recipient_name},\n\n{action_line}\n\n{details}"
                    if remarks:
                        message += f"\nRemarks: {remarks}"
                    cur.execute("""INSERT INTO wm_notifications(recipient_user_id,job_id,event_type,title,message,created_by)
                                   VALUES (%s,%s,%s,%s,%s,%s)""",
                                (recipient_id, job_id, "WORKSTREAM_SIGNOFF", title, message, session["user_id"]))
                conn.commit()
                flash({"approve":"Workflow stage approved.","return":"Work returned for correction.","reject":"Work rejected."}[decision], "success")

            elif action == "time":
                try:
                    hours = Decimal(request.form.get("hours", "0"))
                    if hours <= 0:
                        raise InvalidOperation()
                    work_date = request.form.get("work_date") or datetime.now().date().isoformat()
                    activity = request.form.get("activity", "").strip()
                    own_stage_for_post = assigned_stage_for_job(job, session["user_id"])
                    if not own_stage_for_post:
                        conn.rollback()
                        flash("Only an employee assigned to this job can record job time. Administrators must be assigned to a workflow stage before entering time.", "error")
                        return redirect(url_for("jobtime.index", selected=job_id))
                    activity_options_for_post = activities_for_stage(own_stage_for_post, roles, get_custom_activities(cur))
                    if not activity or activity not in activity_options_for_post:
                        raise ValueError()
                    cur.execute("""
                        INSERT INTO wm_time_entries
                        (job_id, client_id, user_id, work_date, activity, description, hours, billable, billing_type)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
                        RETURNING time_entry_id
                    """, (job_id, job[2], session["user_id"], work_date, activity,
                          request.form.get("description","").strip(), hours,
                          request.form.get("billing_type", "Billable") == "Billable", request.form.get("billing_type", "Billable")))
                    new_entry_id = cur.fetchone()[0]
                    audit_time_entry(cur, job_id, new_entry_id, session["user_id"], "CREATE",
                                     None, {"work_date": work_date, "activity": activity,
                                            "description": request.form.get("description","").strip(),
                                            "hours": str(hours), "billing_type": request.form.get("billing_type", "Billable")})
                    conn.commit()
                    flash("Time entry saved.", "success")
                except (InvalidOperation, ValueError):
                    conn.rollback()
                    flash("Enter a valid date, activity and hours greater than 0.", "error")

            elif action in ("edit_time", "delete_time"):
                # Employees may maintain only their own time entries; Admin may
                # maintain any entry on a job they can access.
                try:
                    entry_id = int(request.form.get("time_entry_id", "0"))
                except (TypeError, ValueError):
                    entry_id = 0
                if not entry_id:
                    flash("Invalid time entry.", "error")
                    return redirect(url_for("jobtime.index", selected=job_id))

                cur.execute("""
                    SELECT user_id, activity, work_date, description, hours, billing_type
                    FROM wm_time_entries
                    WHERE time_entry_id=%s AND job_id=%s
                    FOR UPDATE
                """, (entry_id, job_id))
                entry_owner = cur.fetchone()
                if not entry_owner:
                    flash("Time entry was not found.", "error")
                elif not assigned_stage_for_job(job, session["user_id"]):
                    flash("Only an employee assigned to this job can manage its time entries.", "error")
                elif str(entry_owner[0]) != str(session["user_id"]):
                    flash("You can edit or delete only your own time entries.", "error")
                elif action == "delete_time":
                    old_values = {"work_date": str(entry_owner[2]), "activity": entry_owner[1],
                                  "description": entry_owner[3], "hours": str(entry_owner[4]),
                                  "billing_type": entry_owner[5]}
                    cur.execute(
                        "DELETE FROM wm_time_entries WHERE time_entry_id=%s AND job_id=%s",
                        (entry_id, job_id),
                    )
                    audit_time_entry(cur, job_id, entry_id, session["user_id"], "DELETE", old_values, None)
                    conn.commit()
                    flash("Time entry deleted.", "success")
                else:
                    try:
                        hours = Decimal(request.form.get("hours", "0"))
                        work_date = request.form.get("work_date", "").strip()
                        activity = request.form.get("activity", "").strip()
                        billing_type = request.form.get("billing_type", "Billable").strip()
                        description = request.form.get("description", "").strip()
                        if hours <= 0:
                            raise ValueError()
                        datetime.strptime(work_date, "%Y-%m-%d")
                        edit_stage = assigned_stage_for_job(job, session["user_id"])
                        edit_allowed = activities_for_stage(edit_stage, roles, get_custom_activities(cur))
                        if (not activity or (activity not in edit_allowed and activity != entry_owner[1])
                                or billing_type not in ("Billable", "Non Billable", "Other")):
                            raise ValueError()
                    except (InvalidOperation, ValueError, TypeError):
                        flash("Enter a valid date, activity, hours greater than 0, and billing type.", "error")
                        return redirect(url_for("jobtime.index", selected=job_id))
                    old_values = {"work_date": str(entry_owner[2]), "activity": entry_owner[1],
                                  "description": entry_owner[3], "hours": str(entry_owner[4]),
                                  "billing_type": entry_owner[5]}
                    cur.execute("""
                        UPDATE wm_time_entries
                        SET work_date=%s, activity=%s, description=%s, hours=%s,
                            billing_type=%s, billable=%s
                        WHERE time_entry_id=%s AND job_id=%s
                    """, (work_date, activity, description, hours, billing_type,
                          billing_type == "Billable", entry_id, job_id))
                    active_grant = active_job_edit_grant(cur, job_id, session["user_id"]) if job_is_closed(cur, job_id) else None
                    audit_time_entry(cur, job_id, entry_id, session["user_id"], "UPDATE", old_values,
                                     {"work_date": work_date, "activity": activity,
                                      "description": description, "hours": str(hours),
                                      "billing_type": billing_type},
                                     active_grant[0] if active_grant else None)
                    conn.commit()
                    flash("Time entry updated.", "success")

            elif action == "budget":
                if not is_admin:
                    flash("Only administrators can set job budgets.", "error")
                else:
                    try:
                        vals = []
                        for field in ("preparer_hours","reviewer_hours","manager_hours","partner_hours"):
                            v = Decimal(request.form.get(field,"0") or "0")
                            if v < 0: raise ValueError()
                            vals.append(v)
                    except (InvalidOperation, ValueError):
                        flash("Budget hours must be valid non-negative numbers.", "error")
                        return redirect(url_for("jobtime.index", selected=job_id))
                    cur.execute("""
                        INSERT INTO wm_job_budgets(job_id,total_budget_hours,preparer_hours,reviewer_hours,manager_hours,partner_hours,updated_by,updated_at)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,CURRENT_TIMESTAMP)
                        ON CONFLICT(job_id) DO UPDATE SET
                          total_budget_hours=EXCLUDED.total_budget_hours,
                          preparer_hours=EXCLUDED.preparer_hours, reviewer_hours=EXCLUDED.reviewer_hours,
                          manager_hours=EXCLUDED.manager_hours, partner_hours=EXCLUDED.partner_hours,
                          updated_by=EXCLUDED.updated_by, updated_at=CURRENT_TIMESTAMP
                    """, (job_id, sum(vals), *vals, session["user_id"]))
                    conn.commit()
                    flash("Job budget saved.", "success")

            elif action == "fees":
                if not is_admin:
                    flash("Only administrators can update job fees.", "error")
                else:
                    try:
                        vals = [Decimal(request.form.get(k,"0") or "0") for k in ("quoted_fees","agreed_fees","invoiced_fees")]
                        if any(v < 0 for v in vals): raise ValueError()
                    except (InvalidOperation, ValueError):
                        flash("Fees must be valid non-negative amounts.", "error")
                        return redirect(url_for("jobtime.index", selected=job_id))
                    cur.execute("""
                        INSERT INTO wm_job_fees(job_id,quoted_fees,agreed_fees,invoiced_fees,updated_by,updated_at)
                        VALUES (%s,%s,%s,%s,%s,CURRENT_TIMESTAMP)
                        ON CONFLICT(job_id) DO UPDATE SET quoted_fees=EXCLUDED.quoted_fees,
                          agreed_fees=EXCLUDED.agreed_fees, invoiced_fees=EXCLUDED.invoiced_fees,
                          updated_by=EXCLUDED.updated_by, updated_at=CURRENT_TIMESTAMP
                    """, (job_id,*vals,session["user_id"]))
                    conn.commit()
                    flash("Job fees saved.", "success")
            return redirect(url_for("jobtime.index", selected=job_id, work_date=request.form.get("work_date") or None))

        selected = request.args.get("selected") or (str(jobs[0][0]) if jobs else "")
        if selected not in [str(x) for x in job_ids]:
            selected = str(jobs[0][0]) if jobs else ""
        job = next((j for j in jobs if str(j[0]) == selected), None)
        signoffs, entries, budget, fees = [], [], None, None
        is_closed = False
        closed_at = None
        closed_by_name = None
        closure_remarks = None
        can_manage_closure = can_manage_job_closure(roles)
        can_edit_closed_time = False
        can_edit_closed_signoffs = False
        active_grant = None
        edit_requests = []
        closure_history = []
        all_required_signoffs_complete = False
        missing_required_signoffs = []
        total_job_budget_hours = 0
        display_budget_hours = 0
        total_actual = 0
        show_all_time_details = "ADMIN" in roles
        own_stage = None
        actual_by_stage = {}
        if job:
            cur.execute("""
                SELECT s.stage,s.user_id,u.full_name,s.signed_off_at,s.remarks,s.status
                FROM wm_job_signoffs s LEFT JOIN users u ON u.user_id=s.user_id
                WHERE s.job_id=%s ORDER BY s.signed_off_at
            """, (selected,))
            signoffs = cur.fetchall()
            # Admin may see every employee's time entries.
            # Partner and other employees see only their own entries for this job.
            own_stage = assigned_stage_for_job(job, session["user_id"])
            show_all_time_details = "ADMIN" in roles
            if show_all_time_details:
                cur.execute("""
                    SELECT t.time_entry_id,t.user_id,t.work_date,u.full_name,t.activity,
                           t.description,t.hours,t.billing_type
                    FROM wm_time_entries t
                    LEFT JOIN users u ON u.user_id=t.user_id
                    WHERE t.job_id=%s
                    ORDER BY t.work_date DESC,t.created_at DESC LIMIT 100
                """, (selected,))
                entries = cur.fetchall()
                cur.execute("""
                    SELECT COALESCE(SUM(t.hours),0)
                    FROM wm_time_entries t
                    WHERE t.job_id=%s
                """, (selected,))
            elif own_stage:
                cur.execute("""
                    SELECT t.time_entry_id,t.user_id,t.work_date,u.full_name,t.activity,
                           t.description,t.hours,t.billing_type
                    FROM wm_time_entries t
                    LEFT JOIN users u ON u.user_id=t.user_id
                    WHERE t.job_id=%s AND t.user_id=%s
                    ORDER BY t.work_date DESC,t.created_at DESC LIMIT 100
                """, (selected, session["user_id"]))
                entries = cur.fetchall()
                cur.execute("""
                    SELECT COALESCE(SUM(t.hours),0)
                    FROM wm_time_entries t
                    WHERE t.job_id=%s AND t.user_id=%s
                """, (selected, session["user_id"]))
            else:
                entries = []
                cur.execute("SELECT 0::numeric")
            total_actual = cur.fetchone()[0]
            cur.execute("""
                SELECT b.total_budget_hours,b.preparer_hours,b.reviewer_hours,b.manager_hours,b.partner_hours
                FROM wm_job_budgets b WHERE b.job_id=%s
            """, (selected,))
            budget = cur.fetchone()
            total_job_budget_hours = (budget[0] or 0) if budget else 0
            # Employee stage budget: the stage allocation from wm_job_budgets.
            stage_budget_column = {
                "PREPARER": 1,
                "INTERNAL_REVIEWER": 2,
                "MANAGER": 3,
                "PARTNER": 4,
            }.get(own_stage)
            display_budget_hours = (
                (budget[stage_budget_column] or 0)
                if budget and not show_all_time_details and stage_budget_column is not None
                else total_job_budget_hours
            )
            cur.execute("""
                SELECT quoted_fees,agreed_fees,invoiced_fees FROM wm_job_fees WHERE job_id=%s
            """, (selected,))
            fees = cur.fetchone()
            cur.execute("SELECT stage FROM wm_job_signoffs WHERE job_id=%s AND status='Completed'", (selected,))
            done_stages = {r[0] for r in cur.fetchall()}
            cur.execute("SELECT stage,status FROM wm_job_signoffs WHERE job_id=%s", (selected,))
            stage_statuses = {r[0]: r[1] for r in cur.fetchall()}
            cur.execute("""
                SELECT COALESCE(j.is_closed,FALSE),j.closed_at,u.full_name,j.closure_remarks
                FROM jobs j LEFT JOIN users u ON u.user_id=j.closed_by
                WHERE j.job_id=%s
            """, (selected,))
            closure_row = cur.fetchone()
            if closure_row:
                is_closed, closed_at, closed_by_name, closure_remarks = closure_row
            done_stage_keys = {str(x).upper() for x in done_stages}
            all_required_signoffs_complete = all(x[0] in done_stage_keys for x in STAGES)
            stage_labels = {
                "PREPARER": "Preparation",
                "INTERNAL_REVIEWER": "Internal Review",
                "MANAGER": "Manager Review",
                "PARTNER": "Partner Review"
            }
            missing_required_signoffs = [stage_labels[x[0]] for x in STAGES if x[0] not in done_stage_keys]
            if is_closed:
                active_grant = active_job_edit_grant(cur, selected, session["user_id"])
                if active_grant:
                    grant_scope = {x.strip().upper() for x in str(active_grant[1] or "").split(",") if x.strip()}
                    can_edit_closed_time = bool(grant_scope.intersection({"TIME_ENTRIES", "BOTH"}))
                    can_edit_closed_signoffs = bool(grant_scope.intersection({"WORKSTREAM_SIGNOFFS", "BOTH"}))
            if can_manage_closure:
                cur.execute("""
                    SELECT r.request_id,r.requested_by,u.full_name,r.requested_scope,r.reason,
                           CASE WHEN r.status='Approved' AND r.valid_until<=CURRENT_TIMESTAMP THEN 'Expired' ELSE r.status END,r.created_at,r.valid_until,r.decision_note,d.full_name
                    FROM wm_job_edit_requests r
                    LEFT JOIN users u ON u.user_id=r.requested_by
                    LEFT JOIN users d ON d.user_id=r.decided_by
                    WHERE r.job_id=%s
                    ORDER BY CASE WHEN r.status='Pending' THEN 0 ELSE 1 END,r.created_at DESC
                    LIMIT 50
                """, (selected,))
            else:
                cur.execute("""
                    SELECT r.request_id,r.requested_by,u.full_name,r.requested_scope,r.reason,
                           CASE WHEN r.status='Approved' AND r.valid_until<=CURRENT_TIMESTAMP THEN 'Expired' ELSE r.status END,r.created_at,r.valid_until,r.decision_note,d.full_name
                    FROM wm_job_edit_requests r
                    LEFT JOIN users u ON u.user_id=r.requested_by
                    LEFT JOIN users d ON d.user_id=r.decided_by
                    WHERE r.job_id=%s AND r.requested_by=%s
                    ORDER BY r.created_at DESC LIMIT 20
                """, (selected, session["user_id"]))
            edit_requests = cur.fetchall()
            cur.execute("""
                SELECT h.event_type,u.full_name,h.remarks,h.event_at
                FROM wm_job_closure_history h
                LEFT JOIN users u ON u.user_id=h.actor_user_id
                WHERE h.job_id=%s
                ORDER BY h.event_at DESC,h.closure_history_id DESC
                LIMIT 30
            """, (selected,))
            closure_history = cur.fetchall()
        else:
            total_actual, own_stage, done_stages, stage_statuses = 0, None, set(), {}
        selected_work_date = request.args.get("work_date", "").strip()
        try:
            datetime.strptime(selected_work_date, "%Y-%m-%d")
        except ValueError:
            selected_work_date = date.today().isoformat()
        # Company-wide working-hour standard selected by System Admin.
        cur.execute("""CREATE TABLE IF NOT EXISTS company_working_time_setting (
            setting_key VARCHAR(30) PRIMARY KEY, setting_value VARCHAR(30) NOT NULL,
            updated_by INTEGER REFERENCES users(user_id), updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )""")
        cur.execute("SELECT setting_value FROM company_working_time_setting WHERE setting_key='working_season'")
        season_row = cur.fetchone()
        working_season = season_row[0] if season_row and season_row[0] in ('SEASONAL','NON_SEASONAL') else 'SEASONAL'
        daily_required_hours = 9 if working_season == 'SEASONAL' else 8
        cur.execute("SELECT COALESCE(SUM(hours),0) FROM wm_time_entries WHERE user_id=%s AND work_date=%s",
                    (session["user_id"], datetime.strptime(selected_work_date, "%Y-%m-%d").date()))
        daily_booked_hours = float(cur.fetchone()[0] or 0)
        daily_remaining_hours = max(0, daily_required_hours - daily_booked_hours)
        show_daily_reminder = datetime.strptime(selected_work_date, "%Y-%m-%d").date() <= date.today()
        custom_activities = get_custom_activities(cur)
        activity_options = activities_for_stage(own_stage, roles, custom_activities)
        can_manage_activities = any(role in roles for role in ("ADMIN", "PARTNER"))
        # Render the standard options independently of legacy activity-master
        # rows. Saving resolves/creates the matching master record by code.
        internal_activities = [
            ('HLDY','Holiday','LEAVE','Other'),
            ('HLFDY','Half Day Leave','LEAVE','Other'),
            ('SCKLV','Sick/Casual Leave','LEAVE','Other'),
            ('PRMSN','Permission','LEAVE','Other'),
            ('ADMN','Admin','INTERNAL','Non Billable'),
        ]
        cur.execute("""
            SELECT time_entry_id,work_date,activity_code,activity,description,hours,billing_type
            FROM wm_time_entries
            WHERE user_id=%s AND job_id IS NULL AND work_date=%s
            ORDER BY created_at,time_entry_id
        """, (session["user_id"], datetime.strptime(selected_work_date, "%Y-%m-%d").date()))
        internal_entries = cur.fetchall()
        cur.execute("""
            SELECT COALESCE(SUM(hours),0)
            FROM wm_time_entries WHERE user_id=%s AND job_id IS NULL AND work_date=%s
        """, (session["user_id"], datetime.strptime(selected_work_date, "%Y-%m-%d").date()))
        internal_total = cur.fetchone()[0] or 0
        # Only Admin receives the all-employees Internal / Leave management view.
        # Partner sees the same personal Internal / Leave entries as other employees.
        show_internal_management = "ADMIN" in roles
        internal_management_entries = []
        internal_management_total = 0
        if show_internal_management:
            cur.execute("""
                SELECT t.time_entry_id,t.work_date,t.user_id,u.full_name,
                       t.activity_code,t.activity,t.description,t.hours,t.billing_type
                FROM wm_time_entries t
                LEFT JOIN users u ON u.user_id=t.user_id
                WHERE t.job_id IS NULL
                  AND (t.entry_type='NON_JOB' OR t.entry_type IS NULL)
                  AND t.work_date=%s
                ORDER BY u.full_name,t.created_at,t.time_entry_id
            """, (datetime.strptime(selected_work_date, "%Y-%m-%d").date(),))
            internal_management_entries = cur.fetchall()
            cur.execute("""
                SELECT COALESCE(SUM(hours),0)
                FROM wm_time_entries
                WHERE job_id IS NULL
                  AND (entry_type='NON_JOB' OR entry_type IS NULL)
                  AND work_date=%s
            """, (datetime.strptime(selected_work_date, "%Y-%m-%d").date(),))
            internal_management_total = cur.fetchone()[0] or 0
        return render_template("job_management.html", jobs=jobs, job=job, roles=roles,
                               is_admin=is_admin, can_report=can_report, signoffs=signoffs, entries=entries,
                               budget=budget, fees=fees, total_actual=total_actual,
                               display_budget_hours=display_budget_hours,
                               total_job_budget_hours=total_job_budget_hours,
                               show_all_time_details=show_all_time_details,
                               own_stage=own_stage, done_stages=done_stages, stage_statuses=stage_statuses, stages=STAGES,
                               selected=selected, selected_work_date=selected_work_date,
                               working_season=working_season, daily_required_hours=daily_required_hours,
                               daily_booked_hours=daily_booked_hours, daily_remaining_hours=daily_remaining_hours,
                               show_daily_reminder=show_daily_reminder,
                               activity_options=activity_options, can_manage_activities=can_manage_activities,
                               custom_activities=custom_activities,
                               internal_activities=internal_activities,
                               show_internal_management=show_internal_management,
                               internal_management_entries=internal_management_entries,
                               internal_management_total=internal_management_total,
                               is_closed=is_closed, closed_at=closed_at,
                               closed_by_name=closed_by_name, closure_remarks=closure_remarks,
                               can_manage_closure=can_manage_closure,
                               can_edit_closed_time=can_edit_closed_time,
                               can_edit_closed_signoffs=can_edit_closed_signoffs,
                               active_grant=active_grant, edit_requests=edit_requests,
                               closure_history=closure_history,
                               all_required_signoffs_complete=all_required_signoffs_complete,
                               missing_required_signoffs=missing_required_signoffs)
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()





@jobtime_bp.route("/timesheet-suggestions", methods=["GET"])
def timesheet_suggestions():
    """Live autocomplete for job/association and team-member timesheet searches."""
    if not logged_in():
        return jsonify({"suggestions": []}), 401
    conn = get_connection()
    cur = conn.cursor()
    try:
        roles = roles_for_user(cur, session["user_id"])
        if not any(role in roles for role in ("ADMIN", "PARTNER")):
            return jsonify({"suggestions": []}), 403

        kind = request.args.get("kind", "job").strip().lower()
        query = request.args.get("q", "").strip()
        if len(query) < 1:
            return jsonify({"suggestions": []})

        pattern = "%" + query + "%"
        if kind == "team":
            cur.execute("""
                SELECT DISTINCT u.full_name
                FROM wm_time_entries t
                JOIN users u ON u.user_id=t.user_id
                WHERE u.full_name ILIKE %s
                ORDER BY u.full_name
                LIMIT 15
            """, (pattern,))
            suggestions = [row[0] for row in cur.fetchall()]
        else:
            cur.execute("""
                SELECT DISTINCT suggestion FROM (
                    SELECT j.job_id::text AS suggestion
                    FROM wm_time_entries t
                    JOIN jobs j ON j.job_id=t.job_id
                    WHERE j.job_id::text ILIKE %s
                    UNION
                    SELECT j.job_name AS suggestion
                    FROM wm_time_entries t
                    JOIN jobs j ON j.job_id=t.job_id
                    WHERE COALESCE(j.job_name,'') ILIKE %s
                    UNION
                    SELECT c.client_name AS suggestion
                    FROM wm_time_entries t
                    JOIN jobs j ON j.job_id=t.job_id
                    LEFT JOIN client_jobs cj ON cj.job_id=j.job_id AND cj.active=TRUE
                    LEFT JOIN clients c ON c.client_id=cj.client_id
                    WHERE COALESCE(c.client_name,'') ILIKE %s
                ) matches
                WHERE COALESCE(suggestion,'') <> ''
                ORDER BY suggestion
                LIMIT 20
            """, (pattern, pattern, pattern))
            suggestions = [row[0] for row in cur.fetchall()]
        return jsonify({"suggestions": suggestions})
    finally:
        cur.close()
        conn.close()



@jobtime_bp.route("/my-daily-time", methods=["GET"])
def my_daily_time():
    """Each signed-in employee sees their own entries and billing-type totals for a selected date."""
    if not logged_in():
        return redirect(url_for("login"))
    selected_date_text = request.args.get("work_date", date.today().strftime("%m/%d/%Y")).strip()
    try:
        selected_date = datetime.strptime(selected_date_text, "%m/%d/%Y").date()
    except ValueError:
        try:
            selected_date = datetime.strptime(selected_date_text, "%Y-%m-%d").date()
        except ValueError:
            selected_date = date.today()
            flash("Invalid date selected. Showing today's entries.", "error")

    conn = get_connection()
    cur = conn.cursor()
    try:
        ensure_tables(cur)
        cur.execute("""CREATE TABLE IF NOT EXISTS company_working_time_setting (
            setting_key VARCHAR(30) PRIMARY KEY, setting_value VARCHAR(30) NOT NULL,
            updated_by INTEGER REFERENCES users(user_id), updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )""")
        cur.execute("SELECT setting_value FROM company_working_time_setting WHERE setting_key='working_season'")
        season_row = cur.fetchone()
        working_season = season_row[0] if season_row and season_row[0] in ('SEASONAL','NON_SEASONAL') else 'SEASONAL'
        daily_required_hours = 9 if working_season == 'SEASONAL' else 8
        show_daily_reminder = selected_date <= date.today()
        cur.execute("""
            SELECT COUNT(*), COALESCE(SUM(hours),0)
            FROM wm_time_entries
            WHERE user_id=%s AND work_date=%s
        """, (session["user_id"], selected_date))
        totals = cur.fetchone() or (0, 0)
        cur.execute("""
            SELECT COALESCE(NULLIF(TRIM(billing_type),''),'Unspecified') AS billing_type,
                   COUNT(*) AS entry_count, COALESCE(SUM(hours),0) AS total_hours
            FROM wm_time_entries
            WHERE user_id=%s AND work_date=%s
            GROUP BY 1
            ORDER BY 1
        """, (session["user_id"], selected_date))
        billing_totals = cur.fetchall()
        cur.execute("""
            SELECT t.time_entry_id, COALESCE(t.job_id,'—'),
                   COALESCE(j.job_name,'Internal / Leave'),
                   COALESCE(j.engagement_type,'Internal'),
                   COALESCE(NULLIF(t.activity_code,'' ) || ' – ','') || t.activity,
                   COALESCE(t.description,''), t.hours,
                   COALESCE(NULLIF(TRIM(t.billing_type),''),'Unspecified'), t.created_at
            FROM wm_time_entries t
            LEFT JOIN jobs j ON j.job_id=t.job_id
            WHERE t.user_id=%s AND t.work_date=%s
            ORDER BY COALESCE(j.job_name,'Internal / Leave'), t.created_at, t.time_entry_id
        """, (session["user_id"], selected_date))
        entries = cur.fetchall()
    finally:
        cur.close()
        conn.close()

    return render_template(
        "my_daily_time.html",
        selected_date=selected_date,
        totals=totals,
        billing_totals=billing_totals,
        entries=entries,
        working_season=working_season,
        daily_required_hours=daily_required_hours,
        daily_remaining_hours=max(0, daily_required_hours - float(totals[1] or 0)),
        show_daily_reminder=show_daily_reminder,
        employee_name=session.get("full_name") or session.get("username") or "Employee",
    )


@jobtime_bp.route("/comparison-report", methods=["GET"])
def comparison_report():
    """Compare job intake, fees and budgets across equivalent selected periods."""
    if not logged_in():
        return redirect(url_for("login"))
    conn = get_connection()
    cur = conn.cursor()
    try:
        roles = roles_for_user(cur, session["user_id"])
        has_user_grant = False
        cur.execute("""CREATE TABLE IF NOT EXISTS user_menu_permissions (
            user_id INTEGER NOT NULL REFERENCES users(user_id) ON DELETE CASCADE,
            menu_key VARCHAR(80) NOT NULL,
            granted_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            PRIMARY KEY (user_id, menu_key))""")
        cur.execute("SELECT 1 FROM user_menu_permissions WHERE user_id=%s AND menu_key='comparison_report'", (session["user_id"],))
        has_user_grant = cur.fetchone() is not None
        if "ADMIN" not in roles and "PARTNER" not in roles and not has_user_grant:
            flash("You do not have permission to access Comparison Reports.", "error")
            return redirect(url_for("jobtime.index"))

        compare_type = request.args.get("period", "year").strip().lower()
        anchor_text = request.args.get("anchor", date.today().isoformat()).strip()
        year_text = request.args.get("year", str(date.today().year)).strip()
        custom_from = request.args.get("date_from", "").strip()
        custom_to = request.args.get("date_to", "").strip()
        try:
            if compare_type == "year":
                selected_year = int(year_text)
                if selected_year < 1900 or selected_year > 2200:
                    raise ValueError()
                current_start, current_end = date(selected_year,1,1), date(selected_year,12,31)
                previous_start, previous_end = date(selected_year-1,1,1), date(selected_year-1,12,31)
                current_label, previous_label = str(selected_year), str(selected_year-1)
            elif compare_type == "custom":
                current_start = datetime.strptime(custom_from,"%Y-%m-%d").date()
                current_end = datetime.strptime(custom_to,"%Y-%m-%d").date()
                if current_end < current_start:
                    raise ValueError()
                duration = current_end-current_start+timedelta(days=1)
                previous_end = current_start-timedelta(days=1)
                previous_start = previous_end-duration+timedelta(days=1)
                current_label = f"{current_start:%m/%d/%Y} – {current_end:%m/%d/%Y}"
                previous_label = f"{previous_start:%m/%d/%Y} – {previous_end:%m/%d/%Y}"
            else:
                anchor = datetime.strptime(anchor_text,"%Y-%m-%d").date()
                if compare_type == "month":
                    current_start = anchor.replace(day=1)
                    next_month = (current_start.replace(day=28)+timedelta(days=4)).replace(day=1)
                    current_end = next_month-timedelta(days=1)
                    previous_end = current_start-timedelta(days=1)
                    previous_start = previous_end.replace(day=1)
                elif compare_type == "week":
                    current_start = anchor-timedelta(days=anchor.weekday())
                    current_end = current_start+timedelta(days=6)
                    previous_start = current_start-timedelta(days=7)
                    previous_end = current_start-timedelta(days=1)
                elif compare_type == "quarter":
                    quarter_start_month = ((anchor.month-1)//3)*3+1
                    current_start = date(anchor.year,quarter_start_month,1)
                    next_quarter_month = quarter_start_month+3
                    if next_quarter_month > 12:
                        next_quarter = date(anchor.year+1,1,1)
                    else:
                        next_quarter = date(anchor.year,next_quarter_month,1)
                    current_end = next_quarter-timedelta(days=1)
                    previous_end = current_start-timedelta(days=1)
                    prev_q_month = quarter_start_month-3
                    previous_start = date(anchor.year-1,10,1) if prev_q_month < 1 else date(anchor.year,prev_q_month,1)
                else:
                    compare_type = "year"
                    current_start, current_end = date(anchor.year,1,1), date(anchor.year,12,31)
                    previous_start, previous_end = date(anchor.year-1,1,1), date(anchor.year-1,12,31)
                current_label = f"{current_start:%m/%d/%Y} – {current_end:%m/%d/%Y}"
                previous_label = f"{previous_start:%m/%d/%Y} – {previous_end:%m/%d/%Y}"
        except (ValueError, TypeError):
            flash("Please select a valid comparison period and date range.", "error")
            return redirect(url_for("jobtime.comparison_report"))

        def load_period(start_date, end_date):
            cur.execute("""
                SELECT
                    COALESCE(NULLIF(TRIM(j.engagement_type),''),'Unspecified') AS engagement_type,
                    COALESCE(NULLIF(TRIM(j.management_company),''),'Not specified') AS management_company,
                    COUNT(*) AS jobs_received,
                    COALESCE(SUM(COALESCE(f.agreed_fees,0)),0) AS fees,
                    COALESCE(SUM(COALESCE(b.total_budget_hours,0)),0) AS budget_hours,
                    COUNT(*) FILTER (WHERE j.overall_status='Completed') AS completed_jobs,
                    COUNT(*) FILTER (WHERE j.overall_status='In Progress') AS in_progress_jobs,
                    COUNT(*) FILTER (WHERE j.overall_status='Pending') AS not_started_jobs
                FROM jobs j
                LEFT JOIN wm_job_fees f ON f.job_id=j.job_id
                LEFT JOIN wm_job_budgets b ON b.job_id=j.job_id
                WHERE j.job_intake_date IS NOT NULL
                  AND j.job_intake_date::date BETWEEN %s AND %s
                GROUP BY 1,2
                ORDER BY 1,2
            """, (start_date,end_date))
            return cur.fetchall()

        current_rows = load_period(current_start,current_end)
        previous_rows = load_period(previous_start,previous_end)

        def totals_for(rows):
            return {
                "jobs": sum(int(r[2] or 0) for r in rows),
                "fees": sum(float(r[3] or 0) for r in rows),
                "budget_hours": sum(float(r[4] or 0) for r in rows),
                "completed": sum(int(r[5] or 0) for r in rows),
                "in_progress": sum(int(r[6] or 0) for r in rows),
                "not_started": sum(int(r[7] or 0) for r in rows),
            }
        current_totals = totals_for(current_rows)
        previous_totals = totals_for(previous_rows)

        def aggregate_dimension(rows, index):
            result = {}
            for row in rows:
                label = row[index] or 'Not specified'
                item = result.setdefault(label, {'jobs':0,'fees':0.0})
                item['jobs'] += int(row[2] or 0)
                item['fees'] += float(row[3] or 0)
            return result

        current_engagement = aggregate_dimension(current_rows, 0)
        previous_engagement = aggregate_dimension(previous_rows, 0)
        current_management = aggregate_dimension(current_rows, 1)
        previous_management = aggregate_dimension(previous_rows, 1)

        def comparison_dimension(current, previous):
            labels = sorted(set(current) | set(previous))
            rows = []
            for label in labels:
                c, p = current.get(label, {}), previous.get(label, {})
                rows.append({
                    'label':label,
                    'current_jobs':c.get('jobs',0),'previous_jobs':p.get('jobs',0),
                    'current_fees':c.get('fees',0.0),'previous_fees':p.get('fees',0.0)
                })
            return rows

        engagement_summary = comparison_dimension(current_engagement, previous_engagement)
        management_summary = comparison_dimension(current_management, previous_management)
        year_end_summary = [
            {'label':current_label,'jobs':current_totals['jobs'],'fees':current_totals['fees']},
            {'label':previous_label,'jobs':previous_totals['jobs'],'fees':previous_totals['fees']}
        ]
        chart_rows = management_summary if len(management_summary) else engagement_summary
        chart_max_jobs = max([max(x['current_jobs'],x['previous_jobs']) for x in chart_rows] or [1]) or 1
        chart_max_fees = max([max(x['current_fees'],x['previous_fees']) for x in chart_rows] or [1]) or 1

        keys = sorted({(r[0],r[1]) for r in current_rows} | {(r[0],r[1]) for r in previous_rows})
        current_map = {(r[0],r[1]):r for r in current_rows}
        previous_map = {(r[0],r[1]):r for r in previous_rows}
        comparison_rows = []
        for key in keys:
            c = current_map.get(key)
            p = previous_map.get(key)
            comparison_rows.append({
                "engagement":key[0],"management":key[1],
                "current_jobs":int(c[2] or 0) if c else 0,
                "previous_jobs":int(p[2] or 0) if p else 0,
                "current_fees":float(c[3] or 0) if c else 0,
                "previous_fees":float(p[3] or 0) if p else 0,
                "current_budget":float(c[4] or 0) if c else 0,
                "previous_budget":float(p[4] or 0) if p else 0,
                "current_completed":int(c[5] or 0) if c else 0,
                "previous_completed":int(p[5] or 0) if p else 0,
                "current_progress":int(c[6] or 0) if c else 0,
                "previous_progress":int(p[6] or 0) if p else 0,
                "current_pending":int(c[7] or 0) if c else 0,
                "previous_pending":int(p[7] or 0) if p else 0,
            })
        filters = {"period":compare_type,"anchor":anchor_text,"year":year_text,"date_from":custom_from,"date_to":custom_to}
        if request.args.get("export") == "xlsx":
            wb = Workbook()
            ws = wb.active
            ws.title = "Period Summary"
            ws.append(["Comparison Report"])
            ws.append(["Current Period", current_label, "Jobs", current_totals["jobs"], "Total Fees (USD)", current_totals["fees"]])
            ws.append(["Previous Period", previous_label, "Jobs", previous_totals["jobs"], "Total Fees (USD)", previous_totals["fees"]])
            for title, rows in (("Engagement Summary", engagement_summary), ("Management Summary", management_summary)):
                sh = wb.create_sheet(title)
                sh.append([title, "Current Jobs", "Previous Jobs", "Current Fees (USD)", "Previous Fees (USD)"])
                for r in rows:
                    sh.append([r["label"],r["current_jobs"],r["previous_jobs"],r["current_fees"],r["previous_fees"]])
            sh = wb.create_sheet("Year-end Summary")
            sh.append(["Period","Total Job Count","Total Agreed Fees (USD)"])
            for r in year_end_summary:
                sh.append([r["label"],r["jobs"],r["fees"]])
            for sh in wb.worksheets:
                sh.freeze_panes = "A2"
                sh.auto_filter.ref = sh.dimensions
                for col in sh.columns:
                    letter = col[0].column_letter
                    sh.column_dimensions[letter].width = min(max(max(len(str(c.value or "")) for c in col)+2,14),34)
            output = BytesIO()
            wb.save(output); output.seek(0)
            return send_file(output, as_attachment=True, download_name="Comparison_Report.xlsx",
                             mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        return render_template(
            "comparison_report.html", filters=filters,
            current_label=current_label, previous_label=previous_label,
            current_totals=current_totals, previous_totals=previous_totals,
            comparison_rows=comparison_rows,
            engagement_summary=engagement_summary,
            management_summary=management_summary,
            year_end_summary=year_end_summary,
            chart_rows=chart_rows,
            chart_max_jobs=chart_max_jobs,
            chart_max_fees=chart_max_fees
        )
    finally:
        cur.close()
        conn.close()




@jobtime_bp.route("/non-job-time", methods=["GET", "POST"])
def non_job_time():
    """Legacy URL: redirect to the integrated Job Workflow & Time Entry page."""
    if not logged_in():
        return redirect(url_for("login"))
    work_date = request.values.get("work_date") or date.today().isoformat()
    return redirect(url_for("jobtime.index", work_date=work_date) + "#internal-leave-entry-panel")




@jobtime_bp.route("/stage-budget-overrun", methods=["GET"])
def stage_budget_overrun():
    """Compare individual assigned-employee and overall workflow-stage budgets."""
    if not logged_in():
        return redirect(url_for("login"))

    conn = get_connection()
    cur = conn.cursor()
    try:
        roles = roles_for_user(cur, session["user_id"])
        if not any(role in roles for role in ("ADMIN", "PARTNER")):
            flash("You do not have permission to access Stage Budget Overrun Reports.", "error")
            return redirect(url_for("jobtime.index"))

        ensure_tables(cur)
        conn.commit()

        filters = {
            "job_search": request.args.get("job_search", "").strip(),
            "employee": request.args.get("employee", "").strip(),
            "stage": request.args.get("stage", "").strip().upper(),
            "overruns_only": request.args.get("overruns_only", "").lower() in ("1", "true", "yes", "on"),
        }
        stage_defs = [
            ("PREPARER", "Preparation", "preparer_id", "preparer_hours", 0.60),
            ("INTERNAL_REVIEWER", "Internal Review", "internal_reviewer_id", "reviewer_hours", 0.20),
            ("MANAGER", "Manager Review", "manager_reviewer_id", "manager_hours", 0.10),
            ("PARTNER", "Partner Review", "partner_reviewer_id", "partner_hours", 0.10),
        ]
        if filters["stage"] not in ("", "PREPARER", "INTERNAL_REVIEWER", "MANAGER", "PARTNER"):
            filters["stage"] = ""

        cur.execute("""
            SELECT DISTINCT u.user_id, u.full_name
            FROM users u
            WHERE u.active = TRUE
            ORDER BY u.full_name
        """)
        employee_options = cur.fetchall()

        cur.execute("""
            SELECT
                j.job_id, j.job_name, COALESCE(j.management_company,''),
                j.preparer_id, COALESCE(up.full_name,'Unassigned'),
                j.internal_reviewer_id, COALESCE(ui.full_name,'Unassigned'),
                j.manager_reviewer_id, COALESCE(um.full_name,'Unassigned'),
                j.partner_reviewer_id, COALESCE(ux.full_name,'Unassigned'),
                COALESCE(b.total_budget_hours,0),
                COALESCE(b.preparer_hours,0), COALESCE(b.reviewer_hours,0),
                COALESCE(b.manager_hours,0), COALESCE(b.partner_hours,0)
            FROM jobs j
            LEFT JOIN users up ON up.user_id=j.preparer_id
            LEFT JOIN users ui ON ui.user_id=j.internal_reviewer_id
            LEFT JOIN users um ON um.user_id=j.manager_reviewer_id
            LEFT JOIN users ux ON ux.user_id=j.partner_reviewer_id
            LEFT JOIN wm_job_budgets b ON b.job_id=j.job_id
            ORDER BY j.job_id
        """)
        job_rows = cur.fetchall()
        # Autocomplete suggestions show each Job ID together with its association/job name.
        job_suggestions = [
            {"job_id": row[0], "job_name": row[1] or ""}
            for row in job_rows
        ]

        # Only job-linked time is included. Internal / Leave entries are excluded.
        cur.execute("""
            SELECT t.job_id, t.user_id,
                   CASE
                     WHEN LOWER(TRIM(COALESCE(t.activity,''))) IN ('preparation','preparer','prepare') THEN 'PREPARER'
                     WHEN LOWER(TRIM(COALESCE(t.activity,''))) IN ('internal review','reviewer','internal reviewer') THEN 'INTERNAL_REVIEWER'
                     WHEN LOWER(TRIM(COALESCE(t.activity,''))) IN ('manager review','manager') THEN 'MANAGER'
                     WHEN LOWER(TRIM(COALESCE(t.activity,''))) IN ('partner review','partner') THEN 'PARTNER'
                     ELSE NULL
                   END AS stage_key,
                   COALESCE(SUM(t.hours),0)
            FROM wm_time_entries t
            WHERE t.job_id IS NOT NULL
              AND COALESCE(t.entry_type,'JOB') <> 'NON_JOB'
              AND LOWER(TRIM(COALESCE(t.activity,''))) IN (
                  'preparation','preparer','prepare',
                  'internal review','reviewer','internal reviewer',
                  'manager review','manager','partner review','partner'
              )
            GROUP BY t.job_id,t.user_id,stage_key
        """)
        time_rows = cur.fetchall()
        stage_totals = {}
        user_stage_totals = {}
        for job_id, user_id, stage_key, hours in time_rows:
            if not stage_key:
                continue
            numeric_hours = float(hours or 0)
            stage_totals[(job_id, stage_key)] = stage_totals.get((job_id, stage_key), 0.0) + numeric_hours
            user_stage_totals[(job_id, user_id, stage_key)] = numeric_hours

        combined_rows = []
        search = filters["job_search"].lower()
        selected_employee = None
        if filters["employee"]:
            try:
                selected_employee = int(filters["employee"])
            except (TypeError, ValueError):
                selected_employee = None

        for job in job_rows:
            job_id, job_name, management_company = job[0], job[1] or "", job[2] or ""
            for stage_key, stage_label, user_col, budget_col, pct in stage_defs:
                if filters["stage"] and filters["stage"] != stage_key:
                    continue
                stage_index = {"PREPARER": 0, "INTERNAL_REVIEWER": 1, "MANAGER": 2, "PARTNER": 3}[stage_key]
                assigned_user_id = job[3 + stage_index * 2]
                assigned_user_name = job[4 + stage_index * 2]
                if selected_employee is not None and assigned_user_id != selected_employee:
                    continue
                if search and not any(search in str(value or "").lower() for value in
                                      (job_id, job_name, management_company, stage_label, assigned_user_name)):
                    continue

                allocated = float(job[12 + stage_index] or 0)
                stage_actual = stage_totals.get((job_id, stage_key), 0.0)
                variance = stage_actual - allocated
                status = ("Over Budget" if variance > 0.0001 else
                          ("On Budget" if abs(variance) <= 0.0001 else "Within Budget"))
                row = {
                    "job_id": job_id, "job_name": job_name,
                    "management_company": management_company,
                    "stage_key": stage_key, "stage": stage_label,
                    "employee": assigned_user_name,
                    "allocated": allocated, "actual": stage_actual,
                    "variance": variance, "status": status,
                    "stage_overrun": variance > 0.0001,
                }
                if filters["overruns_only"] and not row["stage_overrun"]:
                    continue
                combined_rows.append(row)

        combined_rows.sort(key=lambda r: (r["job_id"], r["stage_key"]))

        if request.args.get("export") == "xlsx":
            wb = Workbook()
            ws = wb.active
            ws.title = "Stage Budget Report"
            ws.append(["Job ID", "Association / Job Name", "Management Company",
                       "Workflow Stage", "Assigned Employee", "Stage Allocation Hours",
                       "Total Stage Actual Hours", "Excess / Remaining Hours", "Stage Status"])
            for r in combined_rows:
                ws.append([r["job_id"], r["job_name"], r["management_company"],
                           r["stage"], r["employee"], r["allocated"], r["actual"],
                           abs(r["variance"]), r["status"]])
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="173B67")
            for column_cells in ws.columns:
                max_len = min(max(len(str(c.value or "")) for c in column_cells) + 2, 42)
                ws.column_dimensions[get_column_letter(column_cells[0].column)].width = max(12, max_len)
            output = BytesIO()
            wb.save(output)
            output.seek(0)
            return send_file(output, as_attachment=True,
                             download_name="Stage_Budget_Overrun_Report.xlsx",
                             mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        stage_overrun_count = sum(1 for r in combined_rows if r["stage_overrun"])
        total_stage_excess = sum(max(r["variance"], 0) for r in combined_rows)
        return render_template(
            "stage_budget_overrun.html",
            filters=filters, employee_options=employee_options,
            job_suggestions=job_suggestions, combined_rows=combined_rows,
            stage_overrun_count=stage_overrun_count,
            total_stage_excess=total_stage_excess,
        )

    finally:
        cur.close()
        conn.close()


@jobtime_bp.route("/timesheet-report", methods=["GET"])
def timesheet_report():
    """Detailed timesheet report available to Admin and Partner roles only."""
    if not logged_in():
        return redirect(url_for("login"))

    conn = get_connection()
    cur = conn.cursor()
    try:
        roles = roles_for_user(cur, session["user_id"])
        if not any(role in roles for role in ("ADMIN", "PARTNER")):
            flash("You do not have permission to access Timesheet Reports.", "error")
            return redirect(url_for("jobtime.index"))

        ensure_tables(cur)
        conn.commit()
        filters = {
            "mode": request.args.get("mode", "job").strip().lower(),
            "job_search": request.args.get("job_search", "").strip(),
            "team_member": request.args.get("team_member", "").strip(),
            "date_from": request.args.get("date_from", "").strip(),
            "date_to": request.args.get("date_to", "").strip(),
            "activity_search": request.args.get("activity_search", "").strip(),
        }
        if filters["mode"] not in ("job", "team"):
            filters["mode"] = "job"

        # Job search and team-member search are deliberately separate modes.
        # Only the selected mode's search term is applied to the report.
        conditions, params = [], []
        if filters["mode"] == "job" and filters["job_search"]:
            pattern = "%" + filters["job_search"] + "%"
            conditions.append("(j.job_id ILIKE %s OR j.job_name ILIKE %s OR COALESCE(c.client_name,'') ILIKE %s)")
            params.extend([pattern, pattern, pattern])
        elif filters["mode"] == "team" and filters["team_member"]:
            try:
                selected_team_user_id = int(filters["team_member"])
            except (TypeError, ValueError):
                selected_team_user_id = None
            if selected_team_user_id is not None:
                conditions.append("u.user_id = %s")
                params.append(selected_team_user_id)
            else:
                filters["team_member"] = ""
        if filters["activity_search"]:
            conditions.append("COALESCE(NULLIF(t.activity,''),'Unspecified') = %s")
            params.append(filters["activity_search"])
        for field, operator in (("date_from", ">="), ("date_to", "<=")):
            if filters[field]:
                try:
                    parsed_date = datetime.strptime(filters[field], "%Y-%m-%d").date()
                except ValueError:
                    flash("Please enter valid timesheet dates.", "error")
                    return redirect(url_for("jobtime.timesheet_report"))
                conditions.append(f"t.work_date {operator} %s")
                params.append(parsed_date)

        base_from = """
            FROM wm_time_entries t
            LEFT JOIN jobs j ON j.job_id=t.job_id
            LEFT JOIN client_jobs cj ON cj.job_id=j.job_id AND cj.active=TRUE
            LEFT JOIN clients c ON c.client_id=cj.client_id
            JOIN users u ON u.user_id=t.user_id        """
        filter_sql = (" AND " + " AND ".join(conditions)) if conditions else ""

        # Show the full active employee list in the dropdown, including people
        # who have not yet entered time. Selecting a name filters by exact user ID.
        cur.execute("""
            SELECT DISTINCT u.user_id, u.full_name
            FROM users u
            WHERE u.active = TRUE
            ORDER BY u.full_name
        """)
        team_members = cur.fetchall()

        cur.execute("""
            SELECT COUNT(*),COALESCE(SUM(t.hours),0),
                   COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,'billable'))='billable'),0),
                   COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,'')) IN ('non billable','non-billable','nonbillable')),0),
                   COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,''))='other'),0)
        """ + base_from + filter_sql, tuple(params))
        totals = cur.fetchone() or (0, 0, 0, 0, 0)

        cur.execute("""
            SELECT COALESCE(j.job_id,'—'),COALESCE(j.job_name,'Internal / Leave'),
                   COALESCE(c.client_name,'Non-job'),
                   u.user_id,u.full_name,COUNT(*),COALESCE(SUM(t.hours),0),
                   COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,'billable'))='billable'),0),
                   COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,'')) IN ('non billable','non-billable','nonbillable')),0),
                   CASE WHEN t.job_id IS NULL OR COALESCE(t.entry_type,'')='NON_JOB'
                        THEN 'Internal / Leave Entry' ELSE 'Job Entry' END AS entry_type,
                   COALESCE(NULLIF(t.activity_code,''),NULLIF(t.activity,''),'Unspecified') AS activity_code
        """ + base_from + filter_sql + """
            GROUP BY j.job_id,j.job_name,c.client_name,u.user_id,u.full_name,
                     CASE WHEN t.job_id IS NULL OR COALESCE(t.entry_type,'')='NON_JOB'
                          THEN 'Internal / Leave Entry' ELSE 'Job Entry' END,
                     COALESCE(NULLIF(t.activity_code,''),NULLIF(t.activity,''),'Unspecified')
            ORDER BY c.client_name,j.job_name,u.full_name,entry_type,activity_code
        """, tuple(params))
        summary_rows = cur.fetchall()

        # Chart datasets use exactly the same job/team/date filters as the tables.
        cur.execute("""
            SELECT
                u.user_id,
                u.full_name,
                COALESCE(SUM(t.hours),0) AS total_hours,
                COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,'billable'))='billable'),0) AS billable_hours,
                COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,'')) IN ('non billable','non-billable','nonbillable')),0) AS nonbillable_hours,
                COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,''))='other'),0) AS other_hours
        """ + base_from + filter_sql + """
            GROUP BY u.user_id,u.full_name
            ORDER BY total_hours DESC,u.full_name
            LIMIT 10
        """, tuple(params))
        employee_chart = cur.fetchall()

        cur.execute("""
            SELECT COALESCE(j.job_id,'—'),COALESCE(c.client_name,'Non-job'),
                   COALESCE(j.job_name,'Internal / Leave'),
                   COALESCE(SUM(t.hours),0) AS total_hours
        """ + base_from + filter_sql + """
            GROUP BY j.job_id,c.client_name,j.job_name
            ORDER BY total_hours DESC,j.job_id
            LIMIT 10
        """, tuple(params))
        job_chart = cur.fetchall()

        cur.execute("""
            SELECT COALESCE(NULLIF(t.activity,''),'Unspecified') AS activity,
                   COALESCE(SUM(t.hours),0) AS total_hours
        """ + base_from + filter_sql + """
            GROUP BY COALESCE(NULLIF(t.activity,''),'Unspecified')
            ORDER BY total_hours DESC,activity
            LIMIT 10
        """, tuple(params))
        activity_chart = cur.fetchall()

        cur.execute("""
            SELECT t.work_date,
                   COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,'billable'))='billable'),0) AS billable_hours,
                   COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,'')) IN ('non billable','non-billable','nonbillable')),0) AS nonbillable_hours,
                   COALESCE(SUM(t.hours) FILTER (WHERE LOWER(COALESCE(t.billing_type,''))='other'),0) AS other_hours
        """ + base_from + filter_sql + """
            GROUP BY t.work_date
            ORDER BY t.work_date DESC
            LIMIT 30
        """, tuple(params))
        trend_chart = list(reversed(cur.fetchall()))

        cur.execute("""
            SELECT t.work_date,COALESCE(j.job_id,'—'),COALESCE(j.job_name,'Internal / Leave'),
                   COALESCE(c.client_name,'Non-job'),u.full_name,
                   CASE WHEN t.job_id IS NULL OR COALESCE(t.entry_type,'')='NON_JOB'
                        THEN 'Internal / Leave Entry' ELSE 'Job Entry' END AS entry_type,
                   COALESCE(NULLIF(t.activity_code,'' ) || ' – ','') || t.activity,
                   COALESCE(t.description,''),t.hours,
                   COALESCE(t.billing_type,'Billable'),t.billable
        """ + base_from + filter_sql + """
            ORDER BY t.work_date DESC,t.created_at DESC,t.time_entry_id DESC
            LIMIT 2000
        """, tuple(params))
        detail_rows = cur.fetchall()

        billable_pct = (float(totals[2] or 0) / float(totals[1] or 1)) * 100 if totals[1] else 0
        nonbillable_pct = (float(totals[3] or 0) / float(totals[1] or 1)) * 100 if totals[1] else 0
        other_pct = (float(totals[4] or 0) / float(totals[1] or 1)) * 100 if totals[1] else 0

        # Excel export must be handled after the report queries so the workbook
        # contains exactly the rows and totals shown by the active filters.
        if request.args.get("export", "").lower() in ("xlsx", "excel"):
            wb = Workbook()
            ws = wb.active
            ws.title = "Timesheet Overview"
            ws.append(["Timesheet Report"])
            ws.append(["Search Mode", filters["mode"]])
            ws.append(["Job Search", filters["job_search"]])
            ws.append(["Team Member ID", filters["team_member"]])
            ws.append(["Date From", filters["date_from"]])
            ws.append(["Date To", filters["date_to"]])
            ws.append([])
            ws.append(["Entries", "Total Hours", "Billable Hours", "Non-Billable Hours", "Other Hours"])
            ws.append([totals[0], totals[1], totals[2], totals[3], totals[4]])

            sh = wb.create_sheet("Grouped Summary")
            sh.append(["Job ID", "Job Name", "Client", "User ID", "Team Member",
                       "Entries", "Total Hours", "Billable Hours", "Non-Billable Hours",
                       "Entry Type", "Activity"])
            for row in summary_rows:
                sh.append(list(row))

            sh = wb.create_sheet("Detailed Entries")
            sh.append(["Work Date", "Job ID", "Job Name", "Client", "Team Member",
                       "Entry Type", "Activity", "Description", "Hours", "Billing Type", "Billable"])
            for row in detail_rows:
                sh.append([value.isoformat() if hasattr(value, "isoformat") else value for value in row])

            sh = wb.create_sheet("Employee Hours")
            sh.append(["User ID", "Team Member", "Total Hours", "Billable Hours", "Non-Billable Hours", "Other Hours"])
            for row in employee_chart:
                sh.append(list(row))

            sh = wb.create_sheet("Job Hours")
            sh.append(["Job ID", "Client", "Job Name", "Total Hours"])
            for row in job_chart:
                sh.append(list(row))

            sh = wb.create_sheet("Activity Hours")
            sh.append(["Activity", "Total Hours"])
            for row in activity_chart:
                sh.append(list(row))

            for sheet in wb.worksheets:
                sheet.freeze_panes = "A2"
                if sheet.max_row > 1:
                    sheet.auto_filter.ref = sheet.dimensions
                for column in sheet.columns:
                    letter = column[0].column_letter
                    max_width = max((len(str(cell.value or "")) for cell in column), default=10)
                    sheet.column_dimensions[letter].width = min(max(max_width + 2, 12), 42)

            output = BytesIO()
            wb.save(output)
            output.seek(0)
            return send_file(
                output,
                as_attachment=True,
                download_name="Timesheet_Report.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        return render_template("timesheet_report.html", filters=filters,
                               team_members=team_members, totals=totals,
                               summary_rows=summary_rows, detail_rows=detail_rows,
                               billable_pct=billable_pct, nonbillable_pct=nonbillable_pct, other_pct=other_pct,
                               employee_chart=employee_chart,
                               job_chart=job_chart, activity_chart=activity_chart,
                               trend_chart=trend_chart)
    finally:
        cur.close()
        conn.close()




@jobtime_bp.route("/reports/suggestions", methods=["GET"])
def report_job_suggestions():
    """Return a small, searchable set of jobs for the Workstream Reports autocomplete."""
    if not logged_in():
        return jsonify({"suggestions": []}), 401

    conn = get_connection()
    cur = conn.cursor()
    try:
        roles = roles_for_user(cur, session["user_id"])
        if not any(role in roles for role in ("ADMIN", "MANAGER", "PARTNER")):
            return jsonify({"suggestions": []}), 403

        query = (request.args.get("q") or "").strip()
        if len(query) < 2:
            return jsonify({"suggestions": []})

        term = "%" + query + "%"
        cur.execute("""
            SELECT
                j.job_id,
                COALESCE(j.job_name, '') AS job_name,
                COALESCE(linked_clients.client_names, '') AS client_names,
                COALESCE(j.engagement_type, '') AS engagement_type,
                COALESCE(j.year_end::text, '') AS year_end
            FROM jobs j
            LEFT JOIN LATERAL (
                SELECT STRING_AGG(DISTINCT c.client_name, ', ' ORDER BY c.client_name) AS client_names
                FROM client_jobs cj
                JOIN clients c ON c.client_id = cj.client_id
                WHERE cj.job_id = j.job_id
                  AND cj.active = TRUE
            ) linked_clients ON TRUE
            WHERE j.job_id ILIKE %s
               OR COALESCE(j.job_name, '') ILIKE %s
               OR COALESCE(linked_clients.client_names, '') ILIKE %s
            ORDER BY j.job_name, j.job_id
            LIMIT 10
        """, (term, term, term))

        suggestions = []
        for row in cur.fetchall():
            suggestions.append({
                "job_id": row[0] or "",
                "job_name": row[1] or "",
                "client_names": row[2] or "",
                "engagement_type": row[3] or "",
                "year_end": row[4] or ""
            })
        return jsonify({"suggestions": suggestions})
    finally:
        cur.close()
        conn.close()


@jobtime_bp.route("/reports", methods=["GET"])
def reports():
    if not logged_in():
        return redirect(url_for("login"))
    conn = get_connection()
    cur = conn.cursor()
    try:
        roles = roles_for_user(cur, session["user_id"])
        if not any(role in roles for role in ("ADMIN", "MANAGER", "PARTNER")):
            flash("You do not have permission to access Workstream Reports.", "error")
            return redirect(url_for("jobtime.index"))
        ensure_tables(cur)
        conn.commit()
        filters = {k: request.args.get(k, "").strip() for k in (
            "association", "engagement", "status", "intake_from", "intake_to", "employee",
            "management_company", "order_reference", "priority", "year_end"
        )}
        where, params = [], []
        if filters["association"]:
            # One compact search box supports partial Job ID, job/association name,
            # and linked client name. No full-name suggestion list is loaded.
            where.append("""(
                j.job_id ILIKE %s
                OR j.job_name ILIKE %s
                OR EXISTS (
                    SELECT 1
                    FROM client_jobs cj_search
                    JOIN clients c_search ON c_search.client_id = cj_search.client_id
                    WHERE cj_search.job_id = j.job_id
                      AND cj_search.active = TRUE
                      AND COALESCE(c_search.client_name, '') ILIKE %s
                )
            )""")
            search_term = "%" + filters["association"] + "%"
            params.extend([search_term, search_term, search_term])
        if filters["engagement"]:
            where.append("j.engagement_type ILIKE %s"); params.append("%"+filters["engagement"]+"%")
        if filters["year_end"]:
            where.append("CAST(j.year_end AS TEXT) ILIKE %s"); params.append("%"+filters["year_end"]+"%")
        if filters["status"]:
            where.append("j.overall_status = %s"); params.append(filters["status"])
        if filters["management_company"]:
            where.append("j.management_company ILIKE %s"); params.append("%" + filters["management_company"] + "%")
        if filters["order_reference"]:
            where.append("j.order_reference ILIKE %s"); params.append("%" + filters["order_reference"] + "%")
        if filters["priority"]:
            where.append("j.priority = %s"); params.append(filters["priority"])
        # The employee selector is also a report filter: restrict the shared
        # filtered job set to jobs on which the selected employee recorded time.
        # This keeps the detail table, analytics, stage graphs and Excel export aligned.
        if filters["employee"]:
            where.append("""
                EXISTS (
                    SELECT 1
                    FROM wm_time_entries employee_filter
                    WHERE employee_filter.job_id = j.job_id
                      AND employee_filter.user_id = %s
                )
            """)
            params.append(filters["employee"])
        for field, op in (("intake_from", ">="), ("intake_to", "<=")):
            if filters[field]:
                try:
                    parsed_filter_date = datetime.strptime(filters[field], "%m/%d/%Y").date()
                except ValueError:
                    flash(f"{field.replace('_', ' ').title()} must use MM/DD/YYYY.", "error")
                    return redirect(url_for("jobtime.reports"))
                where.append(f"j.job_intake_date {op} %s")
                params.append(parsed_filter_date)
        sql = """
            SELECT j.job_id, j.job_name, c.client_name, c.email, j.engagement_type,
                   j.job_intake_date, j.year_end, j.overall_status, j.current_stage,
                   p.full_name, ir.full_name, mr.full_name, pr.full_name,
                   COALESCE(f.agreed_fees,0), COALESCE(b.total_budget_hours,0),
                   COALESCE(t.actual_hours,0),
                   COALESCE(t.preparer_hours,0), COALESCE(t.reviewer_hours,0),
                   COALESCE(t.manager_hours,0), COALESCE(t.partner_hours,0),
                   wp.completed_at::date, wi.completed_at::date, wm.completed_at::date, wx.completed_at::date,
                   CASE WHEN LOWER(COALESCE(sp.status,''))='completed' THEN sp.signed_off_at::date ELSE NULL END,
                   CASE WHEN LOWER(COALESCE(si.status,''))='completed' THEN si.signed_off_at::date ELSE NULL END,
                   CASE WHEN LOWER(COALESCE(sm.status,''))='completed' THEN sm.signed_off_at::date ELSE NULL END,
                   CASE WHEN LOWER(COALESCE(sx.status,''))='completed' THEN sx.signed_off_at::date ELSE NULL END,
                   sp.status, si.status, sm.status, sx.status,
                   sp.remarks, si.remarks, sm.remarks, sx.remarks,
                   j.priority, j.management_company, j.order_reference
            FROM jobs j
            LEFT JOIN client_jobs cj ON cj.job_id=j.job_id AND cj.active=TRUE
            LEFT JOIN clients c ON c.client_id=cj.client_id
            LEFT JOIN users p ON p.user_id=j.preparer_id
            LEFT JOIN users ir ON ir.user_id=j.internal_reviewer_id
            LEFT JOIN users mr ON mr.user_id=j.manager_reviewer_id
            LEFT JOIN users pr ON pr.user_id=j.partner_reviewer_id
            LEFT JOIN wm_job_fees f ON f.job_id=j.job_id
            LEFT JOIN wm_job_budgets b ON b.job_id=j.job_id
            LEFT JOIN (
                SELECT t.job_id,
                       SUM(t.hours) AS actual_hours,
                       SUM(t.hours) FILTER (WHERE LOWER(TRIM(t.activity)) IN ('preparation','preparer')) AS preparer_hours,
                       SUM(t.hours) FILTER (WHERE LOWER(TRIM(t.activity)) IN ('internal review','reviewer','internal reviewer')) AS reviewer_hours,
                       SUM(t.hours) FILTER (WHERE LOWER(TRIM(t.activity)) IN ('manager review','manager')) AS manager_hours,
                       SUM(t.hours) FILTER (WHERE LOWER(TRIM(t.activity)) IN ('partner review','partner')) AS partner_hours
                FROM wm_time_entries t
                LEFT JOIN users tu ON tu.user_id=t.user_id
                WHERE NOT (
                    UPPER(COALESCE(tu.role,'')) IN ('ADMIN','SYSTEM ADMINISTRATOR')
                    OR EXISTS (SELECT 1 FROM user_roles ur WHERE ur.user_id=t.user_id
                               AND UPPER(COALESCE(ur.role,'')) IN ('ADMIN','SYSTEM ADMINISTRATOR'))
                )
                GROUP BY t.job_id
            ) t ON t.job_id=j.job_id
            LEFT JOIN workflow wp ON wp.job_id=j.job_id AND wp.stage='Preparer'
            LEFT JOIN workflow wi ON wi.job_id=j.job_id AND wi.stage='Internal Review'
            LEFT JOIN workflow wm ON wm.job_id=j.job_id AND wm.stage='Manager Review'
            LEFT JOIN workflow wx ON wx.job_id=j.job_id AND wx.stage='Partner Review'
            LEFT JOIN wm_job_signoffs sp ON sp.job_id=j.job_id AND sp.stage='PREPARER'
            LEFT JOIN wm_job_signoffs si ON si.job_id=j.job_id AND si.stage='INTERNAL_REVIEWER'
            LEFT JOIN wm_job_signoffs sm ON sm.job_id=j.job_id AND sm.stage='MANAGER'
            LEFT JOIN wm_job_signoffs sx ON sx.job_id=j.job_id AND sx.stage='PARTNER'
        """
        if where: sql += " WHERE " + " AND ".join(where)
        sql += " ORDER BY c.client_name,j.job_name"
        cur.execute(sql, params)
        rows = cur.fetchall()

        cur.execute("""
            SELECT COALESCE(NULLIF(j.management_company,''),'Not specified') AS management_company,
                   COALESCE(NULLIF(j.engagement_type,''),'Unspecified') AS engagement_type,
                   COUNT(*) AS total_jobs,
                   COUNT(*) FILTER (WHERE j.overall_status='Completed') AS completed_jobs,
                   COUNT(*) FILTER (WHERE j.overall_status='In Progress') AS in_progress_jobs,
                   COUNT(*) FILTER (WHERE j.overall_status='Pending') AS pending_jobs,
                   COALESCE(SUM(b.total_budget_hours),0) AS budget_hours,
                   COALESCE(SUM(f.agreed_fees),0) AS total_fees,
                   COALESCE(SUM(f.agreed_fees) FILTER (WHERE j.overall_status='Completed'),0) AS completed_fees,
                   COALESCE(SUM(f.agreed_fees) FILTER (WHERE j.overall_status='In Progress'),0) AS in_progress_fees,
                   COALESCE(SUM(f.agreed_fees) FILTER (WHERE j.overall_status='Pending'),0) AS pending_fees
            FROM jobs j
            LEFT JOIN wm_job_budgets b ON b.job_id=j.job_id
            LEFT JOIN wm_job_fees f ON f.job_id=j.job_id
        """ + ((" WHERE " + " AND ".join(where)) if where else "") +
        " GROUP BY 1,2 ORDER BY 1,2", params)
        management_summaries = cur.fetchall()

        cur.execute("""
            SELECT COALESCE(NULLIF(j.order_reference,''),'Not specified') AS order_reference,
                   COALESCE(NULLIF(j.engagement_type,''),'Unspecified') AS engagement_type,
                   COUNT(*) AS total_jobs,
                   COUNT(*) FILTER (WHERE j.overall_status='Completed') AS completed_jobs,
                   COUNT(*) FILTER (WHERE j.overall_status='In Progress') AS in_progress_jobs,
                   COUNT(*) FILTER (WHERE j.overall_status='Pending') AS pending_jobs,
                   COALESCE(SUM(f.agreed_fees),0) AS total_fees,
                   COALESCE(SUM(f.agreed_fees) FILTER (WHERE j.overall_status='Completed'),0) AS completed_fees,
                   COALESCE(SUM(f.agreed_fees) FILTER (WHERE j.overall_status='In Progress'),0) AS in_progress_fees,
                   COALESCE(SUM(f.agreed_fees) FILTER (WHERE j.overall_status='Pending'),0) AS pending_fees
            FROM jobs j
            LEFT JOIN wm_job_fees f ON f.job_id=j.job_id
        """ + ((" WHERE " + " AND ".join(where)) if where else "") +
        " GROUP BY 1,2 ORDER BY 1,2", params)
        order_summaries = cur.fetchall()

        # Alphabetically sorted filter options for Management Company and Order.
        cur.execute("SELECT management_company FROM jobs WHERE NULLIF(TRIM(management_company),'') IS NOT NULL GROUP BY management_company ORDER BY LOWER(management_company)")
        management_company_options = [r[0] for r in cur.fetchall()]
        cur.execute("SELECT order_reference FROM jobs WHERE NULLIF(TRIM(order_reference),'') IS NOT NULL GROUP BY order_reference ORDER BY LOWER(order_reference)")
        order_options = [r[0] for r in cur.fetchall()]

        # Employee selector and individual time analysis (Admin / Partner only).
        employee_options = []
        individual_report = None
        if any(role in roles for role in ("ADMIN", "PARTNER")):
            cur.execute("""
                SELECT DISTINCT u.user_id, u.full_name
                FROM wm_time_entries t
                JOIN users u ON u.user_id=t.user_id
                WHERE UPPER(COALESCE(u.role,'')) NOT IN ('ADMIN','SYSTEM ADMINISTRATOR')
                  AND NOT EXISTS (
                    SELECT 1 FROM user_roles ur
                    WHERE ur.user_id=u.user_id
                      AND UPPER(COALESCE(ur.role,'')) IN ('ADMIN','SYSTEM ADMINISTRATOR')
                  )
                ORDER BY u.full_name
            """)
            employee_options = cur.fetchall()
            if filters["employee"]:
                cur.execute("""
                    SELECT t.job_id, j.job_name, j.engagement_type, j.year_end,
                           j.overall_status,
                           COALESCE(SUM(t.hours),0) AS total_hours,
                           COALESCE(SUM(t.hours) FILTER (
                             WHERE LOWER(COALESCE(t.billing_type,''))='billable'
                               AND LOWER(COALESCE(t.billing_type,'')) NOT IN ('other')
                           ),0) AS billable_hours,
                           COALESCE(SUM(t.hours) FILTER (
                             WHERE LOWER(COALESCE(t.billing_type,'')) IN ('non billable','non-billable','nonbillable')
                           ),0) AS non_billable_hours,
                           COALESCE(SUM(t.hours) FILTER (
                             WHERE LOWER(COALESCE(t.billing_type,''))='other'
                           ),0) AS other_hours,
                           COALESCE(SUM(t.hours) FILTER (WHERE LOWER(TRIM(t.activity)) IN ('preparation','preparer')),0) AS preparation_hours,
                           COALESCE(SUM(t.hours) FILTER (WHERE LOWER(TRIM(t.activity)) IN ('internal review','reviewer','internal reviewer')),0) AS internal_review_hours,
                           COALESCE(SUM(t.hours) FILTER (WHERE LOWER(TRIM(t.activity)) IN ('manager review','manager')),0) AS manager_review_hours,
                           COALESCE(SUM(t.hours) FILTER (WHERE LOWER(TRIM(t.activity)) IN ('partner review','partner')),0) AS partner_review_hours
                    FROM wm_time_entries t
                    JOIN jobs j ON j.job_id=t.job_id
                    WHERE t.user_id=%s
                    {report_filter_clause}
                    GROUP BY t.job_id,j.job_name,j.engagement_type,j.year_end,j.overall_status
                    ORDER BY j.job_name
                """.format(report_filter_clause=(" AND " + " AND ".join(where)) if where else ""), (filters["employee"], *params))
                individual_rows = cur.fetchall()
                cur.execute("SELECT full_name FROM users WHERE user_id=%s", (filters["employee"],))
                employee_name_row = cur.fetchone()
                employee_name = employee_name_row[0] if employee_name_row else "Selected employee"
                individual_report = {
                    "name": employee_name,
                    "rows": individual_rows,
                    "total_jobs": len(individual_rows),
                    "completed_jobs": sum(1 for r in individual_rows if str(r[4] or "").strip().lower()=="completed"),
                    "total_hours": round(sum(float(r[5] or 0) for r in individual_rows),2),
                    "billable_hours": round(sum(float(r[6] or 0) for r in individual_rows),2),
                    "non_billable_hours": round(sum(float(r[7] or 0) for r in individual_rows),2),
                    "other_hours": round(sum(float(r[8] or 0) for r in individual_rows),2),
                }
                bill_values = [
                    individual_report["billable_hours"],
                    individual_report["non_billable_hours"],
                    individual_report["other_hours"],
                ]
                bill_total = sum(bill_values)
                bill_colors = ["#39856e", "#3978b8", "#d59b4b"]
                running = 0.0
                bill_stops = []
                for value, color in zip(bill_values, bill_colors):
                    next_running = running + (value / bill_total * 100 if bill_total else 0)
                    bill_stops.append(f"{color} {running:.2f}% {next_running:.2f}%")
                    running = next_running
                individual_report["billing_pie"] = (
                    "conic-gradient(" + ", ".join(bill_stops) + ")"
                    if bill_total else "conic-gradient(#e5eaf1 0% 100%)"
                )
        if request.args.get("export") == "excel":
            wb = Workbook(); ws = wb.active; ws.title = "Workstream Report"
            headers = ["Job ID","Priority","Management Company","Order","Association Name","Contact Person","Contact Email","Engagement Type","Job Intake Date","Year End Date","Job Status","Current Stage","Preparer","Internal Reviewer","Manager","Partner","Fees (USD)","Total Budget Hours","Total Actual Hours","Over / (Under) Budget Hours"]
            for stage in ("Preparation", "Internal Review", "Manager Review", "Partner Review"):
                headers.extend([f"{stage} - Actual Hours", f"{stage} - Completion Date", f"{stage} - Workstream Sign-off Date", f"{stage} - Sign-off Status", f"{stage} - Remarks"])
            ws.append(headers)
            for r in rows:
                ws.append(list(r[:1]) + list(r[36:39]) + list(r[1:16]) + [float(r[15] or 0)-float(r[14] or 0)] + list(r[16:36]))
            ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
            # Fees are stored as numeric values; display them as US dollars in Excel.
            for cell in ws["N"][1:]:
                cell.number_format = '$#,##0.00'
            # Display all Excel dates in US format.
            for col_letter in ("F", "S", "T", "X", "Y", "AC", "AD", "AH", "AI"):
                for cell in ws[col_letter][1:]:
                    cell.number_format = 'mm/dd/yyyy'
            # Stage-wise hours and dates: dates are date-only, never timestamps.
            for col_letter in ("R", "W", "AB", "AG"):
                for cell in ws[col_letter][1:]:
                    cell.number_format = '0.00'
            for col_letter in ("S", "T", "X", "Y", "AC", "AD", "AH", "AI"):
                for cell in ws[col_letter][1:]:
                    cell.number_format = 'mm/dd/yyyy'
            for col in ws.columns:
                letter = col[0].column_letter
                ws.column_dimensions[letter].width = min(max(max(len(str(cell.value or "")) for cell in col)+2, 12), 32)
            if individual_report:
                detail_ws = wb.create_sheet("Individual Analysis")
                detail_ws.append(["Employee", individual_report["name"]])
                detail_ws.append(["Total Jobs Worked", individual_report["total_jobs"]])
                detail_ws.append(["Completed Jobs", individual_report["completed_jobs"]])
                detail_ws.append(["Total Hours", individual_report["total_hours"]])
                detail_ws.append(["Billable Hours", individual_report["billable_hours"]])
                detail_ws.append(["Non-Billable Hours", individual_report["non_billable_hours"]])
                detail_ws.append(["Other Hours", individual_report["other_hours"]])
                detail_ws.append([])
                detail_ws.append(["Job ID","Job Name","Engagement Type","Year End","Job Status",
                                  "Total Hours","Billable Hours","Non-Billable Hours","Other Hours",
                                  "Preparation Hours","Internal Review Hours","Manager Review Hours","Partner Review Hours"])
                for item in individual_report["rows"]:
                    detail_ws.append(list(item))
                detail_ws.freeze_panes = "A9"
                detail_ws.auto_filter.ref = f"A9:M{detail_ws.max_row}"
                for col in detail_ws.columns:
                    letter=col[0].column_letter
                    detail_ws.column_dimensions[letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,12),42)
            output = BytesIO(); wb.save(output); output.seek(0)
            return send_file(output, as_attachment=True, download_name="Workstream_Report.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        cur.execute("SELECT DISTINCT overall_status FROM jobs WHERE overall_status IS NOT NULL ORDER BY overall_status")
        statuses = [r[0] for r in cur.fetchall()]

        # Visual analytics are available to Admin and Partner only.
        analytics = None
        if any(role in roles for role in ("ADMIN", "MANAGER", "PARTNER")):
            from collections import defaultdict
            from datetime import date

            stage_names = ["Preparation", "Internal Review", "Manager Review", "Partner Review"]
            stage_hours = [0.0, 0.0, 0.0, 0.0]
            status_counts = defaultdict(int)
            engagement_counts = defaultdict(int)
            monthly_stage_completions = defaultdict(lambda: [0, 0, 0, 0])

            for row in rows:
                status_counts[str(row[7] or "Unspecified")] += 1
                engagement_counts[str(row[4] or "Unspecified")] += 1
                for idx in range(4):
                    try:
                        stage_hours[idx] += float(row[16 + idx] or 0)
                    except (TypeError, ValueError):
                        pass
                    completed_on = row[20 + idx]
                    if completed_on:
                        # Completion date is date-only in this report.
                        month_key = completed_on.strftime("%Y-%m")
                        monthly_stage_completions[month_key][idx] += 1

            total_hours = sum(stage_hours)
            hours_percent = [
                round((value / total_hours) * 100, 1) if total_hours else 0
                for value in stage_hours
            ]
            total_jobs = len(rows)
            closed_count_sql = "SELECT COUNT(*) FROM jobs j WHERE COALESCE(j.is_closed,FALSE)=TRUE"
            if where:
                closed_count_sql += " AND " + " AND ".join(where)
            cur.execute(closed_count_sql, params)
            closed_jobs = int(cur.fetchone()[0] or 0)
            status_data = [
                {"label": label, "value": value,
                 "percent": round((value / total_jobs) * 100, 1) if total_jobs else 0}
                for label, value in sorted(status_counts.items())
            ]
            engagement_data = [
                {"label": label, "value": value,
                 "percent": round((value / total_jobs) * 100, 1) if total_jobs else 0}
                for label, value in sorted(engagement_counts.items())
            ]
            completion_months = []
            for month in sorted(monthly_stage_completions):
                counts = monthly_stage_completions[month]
                completion_months.append({
                    "month": month,
                    "preparation": counts[0],
                    "internal_review": counts[1],
                    "manager_review": counts[2],
                    "partner_review": counts[3],
                    "total": sum(counts)
                })
            analytics = {
                "stage_names": stage_names,
                "stage_hours": [round(x, 2) for x in stage_hours],
                "stage_hours_percent": hours_percent,
                "total_hours": round(total_hours, 2),
                "status_data": status_data,
                "engagement_data": engagement_data,
                "completion_months": completion_months,
                "total_jobs": total_jobs,
                "closed_jobs": closed_jobs,
                "stage_pie": "conic-gradient(" + ", ".join(
                    f"{color} {sum(hours_percent[:i])}% {sum(hours_percent[:i+1])}%"
                    for i, color in enumerate(["#245a91","#4f91c9","#9a83c6","#d59b4b"])
                ) + ")" if total_hours else "conic-gradient(#e5eaf1 0% 100%)",
                "status_pie": "conic-gradient(" + ", ".join(
                    f"{color} {sum(x['percent'] for x in status_data[:i])}% {sum(x['percent'] for x in status_data[:i+1])}%"
                    for i, color in enumerate(["#39856e","#3978b8","#d59b4b","#9a83c6","#b85c5c","#7b8794"][:len(status_data)])
                ) + ")" if status_data else "conic-gradient(#e5eaf1 0% 100%)",
            }

            # Financial and workflow-stage dashboard. Fees are grouped by the
            # job's overall status and, separately, by each stage's sign-off status.
            # Stage fee values are exposure/value of jobs at that stage (not additive
            # across stages because one job can appear in several stage columns).
            from collections import defaultdict
            money = lambda value: round(float(value or 0), 2)
            overall = defaultdict(lambda: {"jobs": 0, "fees": 0.0})
            stage_summary = []

            def _normalise_stage(value):
                value = str(value or "").strip().lower()
                value = re.sub(r"[^a-z0-9]", "", value)
                aliases = {
                    "preparer": 0, "preparation": 0, "prepare": 0,
                    "internalreviewer": 1, "internalreview": 1, "reviewer": 1,
                    "manager": 2, "managerreview": 2, "managerreviewer": 2,
                    "partner": 3, "partnerreview": 3, "partnerreviewer": 3,
                }
                return aliases.get(value)

            def _stage_bucket(row, idx):
                # Stage completion is based on the stage's own sign-off/workflow
                # completion, not merely the job's overall status. The current
                # stage is used to identify the active stage and the stages
                # preceding it in the sequential workflow.
                signoff_status = str(row[28 + idx] or "").strip().lower()
                workflow_completed_at = row[24 + idx]
                overall_status = str(row[7] or "").strip().lower()
                current_stage_index = _normalise_stage(row[8])

                if signoff_status in ("complete", "completed", "signed off", "signed-off") or workflow_completed_at:
                    return "Completed"
                if signoff_status in ("returned", "rejected", "in progress", "in-progress", "started", "working"):
                    return "In Progress"
                if overall_status == "completed":
                    return "Completed"
                if current_stage_index is not None:
                    if idx < current_stage_index:
                        return "Completed"
                    if idx == current_stage_index:
                        return "In Progress" if overall_status != "pending" else "Pending"
                    return "Pending"
                if overall_status in ("in progress", "in-progress"):
                    # If older records have no current_stage value, infer the
                    # active stage as the first stage without a completion record.
                    for prior_idx in range(idx):
                        prior_signoff = str(row[28 + prior_idx] or "").strip().lower()
                        prior_workflow_done = row[24 + prior_idx]
                        if prior_signoff not in ("complete", "completed", "signed off", "signed-off") and not prior_workflow_done:
                            return "Pending"
                    return "In Progress" if idx == 0 else "Pending"
                return "Pending"

            for idx, stage_name in enumerate(stage_names):
                bucket = defaultdict(lambda: {"jobs": 0, "fees": 0.0})
                for row in rows:
                    key = _stage_bucket(row, idx)
                    bucket[key]["jobs"] += 1
                    bucket[key]["fees"] += money(row[13])
                stage_summary.append({"name": stage_name, "completed_jobs": bucket["Completed"]["jobs"],
                    "completed_fees": round(bucket["Completed"]["fees"], 2),
                    "in_progress_jobs": bucket["In Progress"]["jobs"],
                    "in_progress_fees": round(bucket["In Progress"]["fees"], 2),
                    "pending_jobs": bucket["Pending"]["jobs"],
                    "pending_fees": round(bucket["Pending"]["fees"], 2)})
            for row in rows:
                raw = str(row[7] or "Pending").strip().lower()
                key = "Completed" if raw == "completed" else ("In Progress" if raw in ("in progress", "in-progress") else "Pending")
                overall[key]["jobs"] += 1
                overall[key]["fees"] += money(row[13])
            analytics["financial"] = {
                "total_jobs": len(rows), "total_fees": round(sum(money(r[13]) for r in rows), 2),
                "completed_jobs": overall["Completed"]["jobs"], "completed_fees": round(overall["Completed"]["fees"], 2),
                "in_progress_jobs": overall["In Progress"]["jobs"], "in_progress_fees": round(overall["In Progress"]["fees"], 2),
                "pending_jobs": overall["Pending"]["jobs"], "pending_fees": round(overall["Pending"]["fees"], 2),
                "stages": stage_summary,
            }
        return render_template("workstream_reports.html", rows=rows, filters=filters,
                               statuses=statuses, analytics=analytics,
                               employee_options=employee_options, individual_report=individual_report,
                               management_summaries=management_summaries, order_summaries=order_summaries,
                               management_company_options=management_company_options, order_options=order_options)
    finally:
        cur.close(); conn.close()
