from flask import Blueprint, render_template, request, redirect, url_for, session, abort, flash
from database import get_connection

docreq_bp = Blueprint("docreq", __name__, url_prefix="/document-requests")


def _roles():
    conn=get_connection(); cur=conn.cursor()
    try:
        cur.execute("SELECT role FROM user_roles WHERE user_id=%s",(session.get("user_id"),))
        roles={str(x[0]).upper() for x in cur.fetchall()}
        cur.execute("SELECT role FROM users WHERE user_id=%s AND active=TRUE",(session.get("user_id"),))
        row=cur.fetchone()
        if row and row[0]: roles.add(str(row[0]).upper())
        return roles
    finally: cur.close(); conn.close()


def _ensure(cur):
    cur.execute("""
      CREATE TABLE IF NOT EXISTS wm_document_requests (
        request_id BIGSERIAL PRIMARY KEY,
        job_id VARCHAR(120) NOT NULL,
        request_details TEXT NOT NULL,
        created_by INTEGER NOT NULL,
        created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
        updated_by INTEGER,
        updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
        status VARCHAR(50) NOT NULL DEFAULT 'Awaiting Internal Review',
        reviewer_id INTEGER,
        reviewed_at TIMESTAMP,
        reviewer_comment TEXT,
        released_by INTEGER,
        released_at TIMESTAMP,
        client_contact_person VARCHAR(200),
        client_request_id BIGINT
      )
    """)
    cur.execute("""
      CREATE TABLE IF NOT EXISTS wm_document_request_history (
        history_id BIGSERIAL PRIMARY KEY,
        request_id BIGINT NOT NULL REFERENCES wm_document_requests(request_id) ON DELETE CASCADE,
        action VARCHAR(60) NOT NULL, action_by INTEGER NOT NULL,
        action_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP, comments TEXT
      )
    """)
    # Upgrade installations created by the earlier title/email version.
    cur.execute("ALTER TABLE wm_document_requests ADD COLUMN IF NOT EXISTS request_details TEXT")
    cur.execute("ALTER TABLE wm_document_requests ADD COLUMN IF NOT EXISTS client_contact_person VARCHAR(200)")
    cur.execute("ALTER TABLE wm_document_requests ADD COLUMN IF NOT EXISTS client_request_id BIGINT")
    # Legacy schema required request_title. The current workflow is details-only,
    # so make the legacy column nullable without deleting old request data.
    cur.execute("""
        ALTER TABLE wm_document_requests
        ALTER COLUMN request_title DROP NOT NULL
    """)
    cur.execute("ALTER TABLE wm_document_requests ADD COLUMN IF NOT EXISTS internal_review_details TEXT")
    cur.execute("ALTER TABLE wm_document_requests ADD COLUMN IF NOT EXISTS final_request_details TEXT")
    cur.execute("ALTER TABLE wm_document_requests ADD COLUMN IF NOT EXISTS management_reviewer_id INTEGER")
    cur.execute("ALTER TABLE wm_document_requests ADD COLUMN IF NOT EXISTS management_reviewed_at TIMESTAMP")
    cur.execute("ALTER TABLE wm_document_requests ADD COLUMN IF NOT EXISTS management_comment TEXT")
    cur.execute("""
      CREATE TABLE IF NOT EXISTS wm_notifications (
        notification_id BIGSERIAL PRIMARY KEY, recipient_user_id INTEGER NOT NULL,
        job_id VARCHAR(120), event_type VARCHAR(40) NOT NULL,title VARCHAR(200) NOT NULL,
        message TEXT NOT NULL,created_by INTEGER,created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
        read_at TIMESTAMP
      )
    """)


def _job(cur, job_id):
    cur.execute("""
      SELECT j.job_id,j.job_name,j.year_end,j.engagement_type,
             j.preparer_id,j.internal_reviewer_id,j.manager_reviewer_id,j.partner_reviewer_id,
             NULLIF(TRIM(CONCAT_WS(' ', NULLIF(TRIM(c.client_name), ''),
                                           NULLIF(TRIM(c.contact_person), ''))), ''),
             c.client_name,c.client_id
      FROM jobs j
      LEFT JOIN client_jobs cj ON cj.job_id=j.job_id AND cj.active=TRUE
      LEFT JOIN clients c ON c.client_id=cj.client_id
      WHERE j.job_id=%s
      ORDER BY cj.client_id LIMIT 1
    """,(job_id,))
    return cur.fetchone()


def _check_job_access(job, roles):
    uid=int(session["user_id"])
    if roles.intersection({"ADMIN","MANAGER","PARTNER"}): return
    if uid not in [int(v) for v in job[4:8] if v is not None]: abort(403)


def _reviewer(job, roles):
    return "ADMIN" in roles or (job[5] is not None and int(job[5])==int(session["user_id"]))


def _release(roles):
    return bool(roles.intersection({"ADMIN","MANAGER","PARTNER"}))


def _notify_job(cur, job_id, title, message, actor):
    # Use the workflow's existing notification inbox for every currently assigned job role.
    cur.execute("""
      SELECT preparer_id,internal_reviewer_id,manager_reviewer_id,partner_reviewer_id
      FROM jobs WHERE job_id=%s
    """,(job_id,))
    row=cur.fetchone()
    recipients={int(v) for v in row if v is not None} if row else set()
    if actor is not None: recipients.discard(int(actor))
    cur.execute("""
      CREATE TABLE IF NOT EXISTS wm_notifications (
        notification_id BIGSERIAL PRIMARY KEY, recipient_user_id INTEGER NOT NULL,
        job_id VARCHAR(120),event_type VARCHAR(40) NOT NULL,title VARCHAR(200) NOT NULL,
        message TEXT NOT NULL,created_by INTEGER,created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
        read_at TIMESTAMP
      )
    """)
    for uid in recipients:
        cur.execute("""INSERT INTO wm_notifications
          (recipient_user_id,job_id,event_type,title,message,created_by)
          VALUES (%s,%s,'CLIENT_DOCUMENT_REQUEST',%s,%s,%s)""",
          (uid,job_id,title,message,actor))


@docreq_bp.route("/", methods=["GET"])
def index():
    if "user_id" not in session: return redirect(url_for("login"))
    roles=_roles(); uid=int(session["user_id"])
    conn=get_connection(); cur=conn.cursor()
    try:
        _ensure(cur); conn.commit()
        if roles.intersection({"ADMIN","MANAGER","PARTNER"}):
            cur.execute("""SELECT j.job_id,j.job_name,j.year_end,j.engagement_type,
                    COUNT(DISTINCT r.request_id) AS request_count,
                    (SELECT COUNT(*) FROM wm_notifications n
                     WHERE n.recipient_user_id=%s AND n.job_id=j.job_id AND n.event_type='CLIENT_DOCUMENT_REQUEST' AND n.read_at IS NULL) AS unread_count
              FROM jobs j LEFT JOIN wm_document_requests r ON r.job_id=j.job_id
              GROUP BY j.job_id,j.job_name,j.year_end,j.engagement_type ORDER BY j.job_id DESC""",(uid,))
        else:
            cur.execute("""SELECT j.job_id,j.job_name,j.year_end,j.engagement_type,
                    COUNT(DISTINCT r.request_id) AS request_count,
                    (SELECT COUNT(*) FROM wm_notifications n
                     WHERE n.recipient_user_id=%s AND n.job_id=j.job_id AND n.event_type='CLIENT_DOCUMENT_REQUEST' AND n.read_at IS NULL) AS unread_count
              FROM jobs j LEFT JOIN wm_document_requests r ON r.job_id=j.job_id
              WHERE j.preparer_id=%s OR j.internal_reviewer_id=%s OR j.manager_reviewer_id=%s OR j.partner_reviewer_id=%s
              GROUP BY j.job_id,j.job_name,j.year_end,j.engagement_type ORDER BY j.job_id DESC""",(uid,uid,uid,uid,uid))
        jobs=cur.fetchall()
        return render_template("document_requests/index.html",jobs=jobs)
    finally: cur.close(); conn.close()


@docreq_bp.route("/job/<job_id>", methods=["GET","POST"])
def job_requests(job_id):
    if "user_id" not in session: return redirect(url_for("login"))
    roles=_roles(); uid=int(session["user_id"])
    conn=get_connection(); cur=conn.cursor()
    try:
        _ensure(cur); job=_job(cur,job_id)
        if not job: abort(404)
        _check_job_access(job,roles)
        if request.method=="GET":
            cur.execute("""UPDATE wm_notifications SET read_at=CURRENT_TIMESTAMP
              WHERE recipient_user_id=%s AND job_id=%s AND event_type='CLIENT_DOCUMENT_REQUEST' AND read_at IS NULL""",(uid,job_id))
            conn.commit()
        if request.method=="POST":
            details=request.form.get("request_details","").strip()
            if not details:
                flash("Enter the document request details.","error")
            else:
                cur.execute("""INSERT INTO wm_document_requests(job_id,request_details,created_by,status)
                  VALUES (%s,%s,%s,'Awaiting Internal Review') RETURNING request_id""",(job_id,details,uid))
                rid=cur.fetchone()[0]
                cur.execute("""INSERT INTO wm_document_request_history(request_id,action,action_by,comments)
                  VALUES (%s,'Created',%s,'Submitted for Internal Review')""",(rid,uid))
                _notify_job(cur,job_id,"Document request submitted for review",
                            f"A new document request (#{rid}) has been submitted for Internal Review.",uid)
                conn.commit(); flash("Request submitted to the Internal Reviewer.","success")
                return redirect(url_for("docreq.job_requests",job_id=job_id))
        cur.execute("""SELECT r.request_id,r.request_details,r.created_by,u.full_name,r.created_at,r.status,
          r.reviewer_id,ru.full_name,r.reviewer_comment,r.client_contact_person,r.released_at,
          r.client_request_id,r.internal_review_details,r.final_request_details,
          r.management_reviewer_id,mru.full_name,r.management_comment,
          r.released_by,sru.full_name
          FROM wm_document_requests r LEFT JOIN users u ON u.user_id=r.created_by
          LEFT JOIN users ru ON ru.user_id=r.reviewer_id
          LEFT JOIN users mru ON mru.user_id=r.management_reviewer_id
          LEFT JOIN users sru ON sru.user_id=r.released_by
          WHERE r.job_id=%s ORDER BY r.created_at DESC,r.request_id DESC""",(job_id,))
        rows=cur.fetchall()
        # Resolve client-side response status for released requests.
        enriched=[]
        for row in rows:
            response_status=None; response_note=None; response_at=None
            if row[11]:
                cur.execute("SELECT status,response_note,updated_at FROM job_client_requests WHERE request_id=%s",(row[11],))
                rr=cur.fetchone()
                if rr: response_status,response_note,response_at=rr
            enriched.append(row+(response_status,response_note,response_at))
        return render_template("document_requests/job_requests.html",job=job,requests_list=enriched,
             roles=roles,uid=uid,can_review=_reviewer(job,roles),
             can_management_review=_release(roles))
    finally: cur.close(); conn.close()


@docreq_bp.route("/<int:request_id>/review",methods=["POST"])
def review_request(request_id):
    if "user_id" not in session: return redirect(url_for("login"))
    roles=_roles(); uid=int(session["user_id"]); conn=get_connection(); cur=conn.cursor()
    try:
        _ensure(cur)
        cur.execute("SELECT job_id,status,request_details FROM wm_document_requests WHERE request_id=%s",(request_id,))
        row=cur.fetchone()
        if not row: abort(404)
        job=_job(cur,row[0]); _check_job_access(job,roles)
        if not _reviewer(job,roles): abort(403)
        if row[1] not in ("Awaiting Internal Review","Returned to Preparer"):
            flash("This request is no longer awaiting Internal Review.","error")
            return redirect(url_for("docreq.job_requests",job_id=row[0]))
        details=request.form.get("internal_review_details","").strip()
        comment=request.form.get("reviewer_comment","").strip()
        action=request.form.get("action")
        if not details:
            flash("Enter the Internal Reviewer-approved document request list.","error")
        elif action not in ("approve","return"): abort(400)
        else:
            status="Awaiting Management Review" if action=="approve" else "Returned to Preparer"
            label="Internal Reviewer approved revised request list" if action=="approve" else "Returned to Preparer"
            cur.execute("""UPDATE wm_document_requests
              SET internal_review_details=%s,updated_by=%s,updated_at=CURRENT_TIMESTAMP,
                  status=%s,reviewer_id=%s,reviewed_at=CURRENT_TIMESTAMP,reviewer_comment=%s
              WHERE request_id=%s""",(details,uid,status,uid,comment,request_id))
            cur.execute("""INSERT INTO wm_document_request_history(request_id,action,action_by,comments)
              VALUES (%s,%s,%s,%s)""",(request_id,label,uid,comment))
            _notify_job(cur,row[0],"Document request reviewed",
                        f"Request #{request_id}: Internal Reviewer approved the revised document list. It is awaiting Manager/Partner/Admin review.",uid)
            conn.commit()
            flash("Internal Reviewer version saved. The request is now awaiting Manager/Partner/Admin review." if action=="approve" else "Request returned to preparer.","success")
        return redirect(url_for("docreq.job_requests",job_id=row[0]))
    finally: cur.close(); conn.close()


@docreq_bp.route("/<int:request_id>/management-review",methods=["POST"])
def management_review_request(request_id):
    if "user_id" not in session: return redirect(url_for("login"))
    roles=_roles()
    if not _release(roles): abort(403)
    uid=int(session["user_id"]); conn=get_connection(); cur=conn.cursor()
    try:
        _ensure(cur)
        cur.execute("""SELECT job_id,status,request_details,internal_review_details
          FROM wm_document_requests WHERE request_id=%s""",(request_id,))
        row=cur.fetchone()
        if not row: abort(404)
        job=_job(cur,row[0]); _check_job_access(job,roles)
        if row[1]!="Awaiting Management Review":
            flash("Only an Internal Reviewer-approved request can be reviewed at this stage.","error")
            return redirect(url_for("docreq.job_requests",job_id=row[0]))
        final_details=request.form.get("final_request_details","").strip()
        comment=request.form.get("management_comment","").strip()
        action=request.form.get("action")
        if not final_details:
            flash("Final document request details cannot be blank.","error")
            return redirect(url_for("docreq.job_requests",job_id=row[0]))
        if action=="save":
            cur.execute("""UPDATE wm_document_requests SET final_request_details=%s,
              management_reviewer_id=%s,management_reviewed_at=CURRENT_TIMESTAMP,
              management_comment=%s,updated_by=%s,updated_at=CURRENT_TIMESTAMP
              WHERE request_id=%s""",(final_details,uid,comment,uid,request_id))
            cur.execute("""INSERT INTO wm_document_request_history(request_id,action,action_by,comments)
              VALUES (%s,'Management review edited final list',%s,%s)""",(request_id,uid,comment))
            conn.commit()
            flash("Management review changes saved. The request remains awaiting final release.","success")
        elif action=="send":
            contact=job[8] or job[9] or "Client Contact"
            client_id=job[10]
            if not client_id:
                flash("No client is linked to this job. Please link the client to the job first.")
                return redirect(url_for("docreq.job_requests",job_id=row[0]))
            cur.execute("""INSERT INTO job_client_requests
              (job_id,title,details,requested_by_name,requested_by_role,status,contact_person)
              VALUES (%s,%s,%s,%s,%s,'Pending',%s) RETURNING request_id""",
              (str(row[0]),f"Document Request #{request_id}",final_details,
               session.get("full_name","Workflow Team"),next((r.title() for r in roles if r in ("ADMIN","MANAGER","PARTNER")),"Workflow Team"),contact))
            client_request_id=cur.fetchone()[0]
            cur.execute("""UPDATE wm_document_requests SET final_request_details=%s,
              status='Sent to Client',released_by=%s,released_at=CURRENT_TIMESTAMP,
              client_contact_person=%s,client_request_id=%s,management_reviewer_id=%s,
              management_reviewed_at=CURRENT_TIMESTAMP,management_comment=%s,
              updated_by=%s,updated_at=CURRENT_TIMESTAMP WHERE request_id=%s""",
              (final_details,uid,contact,client_request_id,uid,comment,uid,request_id))
            cur.execute("""INSERT INTO wm_document_request_history(request_id,action,action_by,comments)
              VALUES (%s,'Final list approved and sent to Client Portal',%s,%s)""",
              (request_id,uid,f"Sent to {contact}. {comment}"))
            _notify_job(cur,row[0],"Approved document request sent to client",
                        f"Final document request #{request_id} has been sent to {contact} in the Client Portal.",uid)
            conn.commit()
            flash(f"Final approved request sent to the Client Portal for {contact}.","success")
        else:
            abort(400)
        return redirect(url_for("docreq.job_requests",job_id=row[0]))
    finally: cur.close(); conn.close()


