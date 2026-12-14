from flask import Flask, render_template, request, redirect, url_for, session, send_from_directory, abort
from datetime import date, datetime, timedelta
import os

import bcrypt

from database import get_connection
from client_request_store import ensure_client_request_table

CLIENT_SHARED_UPLOAD_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'client_shared_uploads')


app = Flask(__name__, template_folder="client_templates")


# ============================================================
# DATE DISPLAY FILTER
# Handles PostgreSQL date/datetime values AND text values.
# ============================================================

def format_portal_date(value):
    if value is None or value == "":
        return "-"

    if isinstance(value, (date, datetime)):
        return value.strftime("%m/%d/%Y")

    if isinstance(value, str):
        value = value.strip()
        if not value:
            return "-"

        # Accept common date strings returned by text/varchar columns.
        for fmt in (
            "%Y-%m-%d",
            "%Y-%m-%d %H:%M:%S",
            "%Y-%m-%dT%H:%M:%S",
            "%m/%d/%Y",
            "%d-%m-%Y",
        ):
            try:
                return datetime.strptime(value, fmt).strftime("%m/%d/%Y")
            except ValueError:
                pass

        # Handle ISO timestamps that include fractional seconds/timezone.
        try:
            return datetime.fromisoformat(value.replace("Z", "+00:00")).strftime("%m/%d/%Y")
        except ValueError:
            # Keep an unrecognised value visible rather than crashing the page.
            return value

    return str(value)


app.jinja_env.filters["portal_date"] = format_portal_date


# ============================================================
# CLIENT PORTAL SESSION SETTINGS
# ============================================================

app.secret_key = "CHANGE-THIS-CLIENT-PORTAL-SECRET-KEY"

# Session expires after 30 minutes of inactivity
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(minutes=30)

# Refresh the session while the client is actively using the portal
app.config["SESSION_REFRESH_EACH_REQUEST"] = True

# Use a separate cookie for the Client Portal
# so it does not conflict with the Workflow Management System.
app.config["SESSION_COOKIE_NAME"] = "client_portal_session"

# Security settings
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"


def logged_in():
    return "client_id" in session


def allowed(job_id):
    if not logged_in():
        return False

    conn = get_connection()
    cur = conn.cursor()

    cur.execute("""
        SELECT 1
        FROM client_jobs
        WHERE client_id = %s
          AND job_id = %s
          AND active = TRUE
    """, (session["client_id"], job_id))

    ok = cur.fetchone() is not None

    cur.close()
    conn.close()

    return ok

@app.route("/")
def index():
    return redirect(url_for("login"))


@app.route("/client/login", methods=["GET", "POST"])
def login():

    if logged_in():
        return redirect(url_for("dashboard"))

    error = None

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        if not username or not password:
            error = "Please enter username and password."

        else:
            conn = get_connection()
            cur = conn.cursor()

            try:
                cur.execute("""
                    SELECT
                        client_id,
                        client_name,
                        username,
                        password_hash,
                        active
                    FROM clients
                    WHERE LOWER(username) = LOWER(%s)
                """, (username,))

                u = cur.fetchone()

            finally:
                cur.close()
                conn.close()

            # ----------------------------------------------------
            # Check client account
            # ----------------------------------------------------
            if not u or not u[4]:

                error = "Invalid username or password."

            else:

                # ------------------------------------------------
                # Verify bcrypt password
                # ------------------------------------------------
                try:
                    password_correct = bcrypt.checkpw(
                        password.encode("utf-8"),
                        u[3].encode("utf-8")
                    )
                except (ValueError, TypeError, AttributeError):
                    password_correct = False

                if not password_correct:

                    error = "Invalid username or password."

                else:

                    # --------------------------------------------
                    # Successful login
                    # --------------------------------------------
                    session.clear()

                    session.permanent = True

                    session["client_id"] = u[0]
                    session["client_name"] = u[1]
                    session["client_username"] = u[2]

                    return redirect(url_for("dashboard"))

    return render_template(
        "client_login.html",
        error=error
    )

@app.route("/client/dashboard")
def dashboard():
    if not logged_in():
        return redirect(url_for("login"))

    ensure_client_request_table()
    conn = get_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            SELECT
                j.job_id,
                j.job_name,
                j.year_end,
                j.date_of_el,
                j.current_stage,
                j.overall_status,
                j.updated_at,
                j.engagement_type,
                (
                    SELECT COUNT(*) FROM job_client_requests r
                    WHERE r.job_id=j.job_id::text
                      AND NOT EXISTS (
                          SELECT 1 FROM client_notification_reads nr
                          WHERE nr.client_id=cj.client_id
                            AND nr.event_type='request'
                            AND nr.event_id=r.request_id
                      )
                ) +
                (
                    SELECT COUNT(*) FROM job_client_documents d
                    WHERE d.job_id=j.job_id::text
                      AND NOT EXISTS (
                          SELECT 1 FROM client_notification_reads nd
                          WHERE nd.client_id=cj.client_id
                            AND nd.event_type='document'
                            AND nd.event_id=d.document_id
                      )
                ) AS unread_count
            FROM client_jobs cj
            JOIN jobs j ON j.job_id::text=cj.job_id::text
            WHERE cj.client_id=%s
              AND cj.active=TRUE
            ORDER BY j.updated_at DESC
        """, (session["client_id"],))
        jobs = cur.fetchall()
    finally:
        cur.close()
        conn.close()

    return render_template(
        "client_dashboard.html",
        jobs=jobs,
        client_name=session.get("client_username", session.get("client_name", ""))
    )


@app.route("/client/jobs/<job_id>")
def job_details(job_id):
    if not allowed(job_id):
        return render_template(
            "client_error.html",
            message="You do not have access to this job."
        ), 403

    conn = get_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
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
        cur.execute("""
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
        conn.commit()
        cur.execute("""
            SELECT job_id, job_name, description, year_end, date_of_el,
                   current_stage, overall_status, updated_at, engagement_type
            FROM jobs
            WHERE job_id::text=%s
        """, (job_id,))
        job = cur.fetchone()
    finally:
        cur.close()
        conn.close()

    if not job:
        return render_template(
            "client_error.html",
            message="Job not found."
        ), 404

    # Read actual workflow completion timestamps from the workflow records.
    conn = get_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            SELECT
                w.stage,
                w.status,
                CASE
                    WHEN LOWER(TRIM(w.stage)) IN ('preparer', 'preparation') THEN (
                        SELECT s.signed_off_at::date
                        FROM wm_job_signoffs s
                        WHERE s.job_id = w.job_id
                          AND UPPER(TRIM(s.stage)) IN ('PREPARER','PREPARATION')
                          AND LOWER(TRIM(s.status)) = 'completed'
                        ORDER BY s.signed_off_at DESC
                        LIMIT 1
                    )
                    WHEN LOWER(TRIM(w.stage)) IN ('internal review', 'internal reviewer') THEN (
                        SELECT s.signed_off_at::date
                        FROM wm_job_signoffs s
                        WHERE s.job_id = w.job_id
                          AND UPPER(TRIM(s.stage)) IN ('INTERNAL_REVIEWER','INTERNAL REVIEW','INTERNAL REVIEWER')
                          AND LOWER(TRIM(s.status)) = 'completed'
                        ORDER BY s.signed_off_at DESC
                        LIMIT 1
                    )
                    WHEN LOWER(TRIM(w.stage)) IN ('manager review', 'manager') THEN (
                        SELECT s.signed_off_at::date
                        FROM wm_job_signoffs s
                        WHERE s.job_id = w.job_id
                          AND UPPER(TRIM(s.stage)) IN ('MANAGER','MANAGER REVIEW')
                          AND LOWER(TRIM(s.status)) = 'completed'
                        ORDER BY s.signed_off_at DESC
                        LIMIT 1
                    )
                    WHEN LOWER(TRIM(w.stage)) IN ('partner review', 'partner') THEN (
                        SELECT s.signed_off_at::date
                        FROM wm_job_signoffs s
                        WHERE s.job_id = w.job_id
                          AND UPPER(TRIM(s.stage)) IN ('PARTNER','PARTNER REVIEW')
                          AND LOWER(TRIM(s.status)) = 'completed'
                        ORDER BY s.signed_off_at DESC
                        LIMIT 1
                    )
                    ELSE NULL
                END AS actual_stage_completion_date,
                (
                    SELECT d.expected_completion_date
                    FROM wm_stage_expected_dates d
                    WHERE d.job_id=w.job_id
                      AND d.stage=CASE
                        WHEN LOWER(TRIM(w.stage)) IN ('preparer','preparation') THEN 'Preparation'
                        WHEN LOWER(TRIM(w.stage)) IN ('internal review','internal reviewer') THEN 'Internal Review'
                        WHEN LOWER(TRIM(w.stage)) IN ('manager review','manager') THEN 'Manager Review'
                        WHEN LOWER(TRIM(w.stage)) IN ('partner review','partner') THEN 'Partner Review'
                        ELSE ''
                      END
                    LIMIT 1
                ) AS expected_completion_date
            FROM workflow w
            WHERE w.job_id=%s
            ORDER BY CASE LOWER(TRIM(w.stage))
                WHEN 'preparer' THEN 1
                WHEN 'preparation' THEN 1
                WHEN 'internal review' THEN 2
                WHEN 'internal reviewer' THEN 2
                WHEN 'manager review' THEN 3
                WHEN 'manager' THEN 3
                WHEN 'partner review' THEN 4
                WHEN 'partner' THEN 4
                ELSE 5
            END
        """, (job_id,))
        workflow_progress = cur.fetchall()

        # A stage is completed only when its completed sign-off has a timestamp.
        # Otherwise, only the job's current stage is shown as In Progress;
        # later stages remain Pending.
        current_stage = (job[5] or '').strip().lower()
        stage_aliases = {
            'preparer': {'preparer', 'preparation'},
            'preparation': {'preparer', 'preparation'},
            'internal review': {'internal review', 'internal reviewer'},
            'internal reviewer': {'internal review', 'internal reviewer'},
            'manager review': {'manager review', 'manager'},
            'manager': {'manager review', 'manager'},
            'partner review': {'partner review', 'partner'},
            'partner': {'partner review', 'partner'},
        }
        revised_progress = []
        for stage_name, _stored_status, actual_date, expected_date in workflow_progress:
            stage_key = (stage_name or '').strip().lower()
            active_aliases = stage_aliases.get(current_stage, {current_stage})
            if actual_date:
                display_status = 'Completed'
            elif stage_key in active_aliases:
                display_status = 'In Progress'
            else:
                display_status = 'Pending'
            revised_progress.append((stage_name, display_status, actual_date, expected_date))
        workflow_progress = revised_progress
    finally:
        cur.close()
        conn.close()

    ensure_client_request_table()
    conn = get_connection()
    cur = conn.cursor()
    try:
        # Opening this specific job marks its currently visible notifications as read.
        cur.execute("""
            INSERT INTO client_notification_reads (client_id, job_id, event_type, event_id)
            SELECT %s, %s, 'request', r.request_id
            FROM job_client_requests r
            WHERE r.job_id=%s
            ON CONFLICT (client_id, event_type, event_id) DO NOTHING
        """, (session["client_id"], str(job_id), str(job_id)))
        cur.execute("""
            INSERT INTO client_notification_reads (client_id, job_id, event_type, event_id)
            SELECT %s, %s, 'document', d.document_id
            FROM job_client_documents d
            WHERE d.job_id=%s
            ON CONFLICT (client_id, event_type, event_id) DO NOTHING
        """, (session["client_id"], str(job_id), str(job_id)))
        cur.execute("""
            SELECT r.request_id, r.title, r.details, r.requested_by_name, r.requested_by_role,
                   r.status, r.response_channel, r.response_note, r.created_at, r.updated_at,
                   COALESCE(
                       NULLIF(TRIM(CONCAT_WS(' ',
                           NULLIF(TRIM(c.client_name), ''),
                           NULLIF(TRIM(c.contact_person), '')
                       )), ''),
                       NULLIF(TRIM(r.contact_person), '')
                   ) AS contact_person
            FROM job_client_requests r
            LEFT JOIN client_jobs cj
                   ON cj.job_id::text = r.job_id AND cj.active = TRUE
            LEFT JOIN clients c ON c.client_id = cj.client_id
            WHERE r.job_id=%s
            ORDER BY r.created_at DESC, r.request_id DESC
        """, (str(job_id),))
        document_requests = cur.fetchall()
        cur.execute("""
            SELECT document_id, original_filename, description, uploaded_by_name, created_at
            FROM job_client_documents
            WHERE job_id=%s
            ORDER BY created_at DESC, document_id DESC
        """, (str(job_id),))
        shared_documents = cur.fetchall()
        conn.commit()
    finally:
        cur.close()
        conn.close()

    return render_template(
        "client_job_details.html",
        job=job,
        workflow_progress=workflow_progress,
        document_requests=document_requests,
        shared_documents=shared_documents,
        client_name=session.get("client_username", session.get("client_name", ""))
    )


@app.route("/client/jobs/<job_id>/requests/<int:request_id>/emailed", methods=["POST"])
def mark_request_emailed(job_id, request_id):
    if not allowed(job_id):
        abort(403)
    ensure_client_request_table()
    note = request.form.get("response_note", "").strip()
    if not note:
        note = "Client confirmed that the requested documents/information have been sent by email."
    conn = get_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            UPDATE job_client_requests
            SET status='Client Emailed', response_channel='Email',
                response_note=%s, updated_at=CURRENT_TIMESTAMP
            WHERE request_id=%s AND job_id=%s AND status IN ('Pending','Awaiting Client')
        """, (note, request_id, str(job_id)))
        if cur.rowcount == 0:
            abort(404)
        conn.commit()
    finally:
        cur.close()
        conn.close()
    return redirect(url_for("job_details", job_id=job_id))


@app.route("/client/jobs/<job_id>/documents/<int:document_id>/download")
def download_shared_document(job_id, document_id):
    if not allowed(job_id):
        abort(403)
    ensure_client_request_table()
    conn = get_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            SELECT stored_filename, original_filename
            FROM job_client_documents
            WHERE document_id=%s AND job_id=%s
        """, (document_id, str(job_id)))
        document = cur.fetchone()
    finally:
        cur.close()
        conn.close()
    if not document:
        abort(404)
    return send_from_directory(
        CLIENT_SHARED_UPLOAD_DIR,
        document[0],
        as_attachment=True,
        download_name=document[1]
    )


@app.route("/client/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5001, debug=True)
