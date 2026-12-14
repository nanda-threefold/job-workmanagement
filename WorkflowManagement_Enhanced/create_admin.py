from flask import render_template, request, redirect, url_for, session
from database import get_connection
import bcrypt
import os
from cryptography.fernet import Fernet


# ============================================================
# CLIENT PASSWORD ENCRYPTION
# ============================================================

CLIENT_PASSWORD_ENCRYPTION_KEY = os.environ.get(
    "CLIENT_PASSWORD_ENCRYPTION_KEY"
)

if not CLIENT_PASSWORD_ENCRYPTION_KEY:
    raise RuntimeError(
        "CLIENT_PASSWORD_ENCRYPTION_KEY environment variable is not set."
    )

password_cipher = Fernet(
    CLIENT_PASSWORD_ENCRYPTION_KEY.encode()
)


# ============================================================
# REGISTER CLIENT ADMIN ROUTES
# ============================================================

def register_client_admin_routes(app):

    # ========================================================
    # ADMIN CHECK
    # ========================================================

    def client_admin_required():

        if "user_id" not in session:
            return False

        roles = session.get("roles", [])

        return "ADMIN" in roles


    # ========================================================
    # CLIENT MANAGEMENT
    # ========================================================

    @app.route("/clients")
    def client_admin_clients():

        if not client_admin_required():
            return redirect(url_for("dashboard"))

        conn = get_connection()
        cur = conn.cursor()

        try:

            cur.execute("""
                SELECT
                    c.client_id,
                    c.client_name,
                    c.contact_person,
                    c.email,
                    c.username,
                    c.active,
                    c.created_at,

                    COUNT(
                        CASE
                            WHEN cj.active = TRUE
                            THEN 1
                        END
                    ) AS job_count

                FROM clients c

                LEFT JOIN client_jobs cj
                    ON c.client_id = cj.client_id

                GROUP BY
                    c.client_id,
                    c.client_name,
                    c.contact_person,
                    c.email,
                    c.username,
                    c.active,
                    c.created_at

                ORDER BY c.client_name
            """)

            clients = cur.fetchall()

        finally:

            cur.close()
            conn.close()

        return render_template(
            "clients.html",
            clients=clients
        )


    # ========================================================
    # CREATE CLIENT
    # ========================================================

    @app.route("/clients/create", methods=["GET", "POST"])
    def create_client():

        if not client_admin_required():
            return redirect(url_for("dashboard"))

        error = None

        if request.method == "POST":

            first_name = request.form.get(
                "client_name",
                ""
            ).strip()

            last_name = request.form.get(
                "contact_person",
                ""
            ).strip()

            email = request.form.get(
                "email",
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

            # ------------------------------------------------
            # VALIDATION
            # ------------------------------------------------

            if not first_name:

                error = "First Name is required."

            elif not last_name:

                error = "Last Name is required."

            elif not username:

                error = "Username is required."

            elif not password:

                error = "Password is required."


            if error:

                return render_template(
                    "create_client.html",
                    error=error
                )


            conn = get_connection()
            cur = conn.cursor()

            try:

                # --------------------------------------------
                # CHECK DUPLICATE USERNAME
                # --------------------------------------------

                cur.execute("""
                    SELECT client_id
                    FROM clients
                    WHERE LOWER(username) = LOWER(%s)
                """, (username,))

                existing = cur.fetchone()

                if existing:

                    return render_template(
                        "create_client.html",
                        error="Username already exists."
                    )


                # --------------------------------------------
                # CREATE BCRYPT HASH FOR CLIENT PORTAL LOGIN
                # --------------------------------------------

                password_hash = bcrypt.hashpw(
                    password.encode("utf-8"),
                    bcrypt.gensalt()
                ).decode("utf-8")


                # --------------------------------------------
                # CREATE ENCRYPTED PASSWORD FOR ADMIN RECOVERY
                # --------------------------------------------

                encrypted_password = password_cipher.encrypt(
                    password.encode("utf-8")
                ).decode("utf-8")


                # --------------------------------------------
                # INSERT CLIENT
                # --------------------------------------------

                cur.execute("""
                    INSERT INTO clients (
                        client_name,
                        contact_person,
                        email,
                        username,
                        password_hash,
                        active
                    )
                    VALUES (
                        %s,
                        %s,
                        %s,
                        %s,
                        %s,
                        TRUE
                    )
                    RETURNING client_id
                """, (
                    first_name,
                    last_name,
                    email,
                    username,
                    password_hash
                ))

                client_id = cur.fetchone()[0]


                # --------------------------------------------
                # INSERT ENCRYPTED PASSWORD
                # --------------------------------------------

                cur.execute("""
                    INSERT INTO client_credentials (
                        client_id,
                        encrypted_password
                    )
                    VALUES (%s, %s)
                    ON CONFLICT (client_id)
                    DO UPDATE SET
                        encrypted_password = EXCLUDED.encrypted_password,
                        updated_at = CURRENT_TIMESTAMP
                """, (
                    client_id,
                    encrypted_password
                ))


                conn.commit()

            except Exception:

                conn.rollback()
                raise

            finally:

                cur.close()
                conn.close()


            return redirect(
                url_for("client_admin_clients")
            )


        return render_template(
            "create_client.html",
            error=error
        )


    # ========================================================
    # EDIT CLIENT
    # ========================================================

    @app.route(
        "/clients/edit/<int:client_id>",
        methods=["GET", "POST"]
    )
    def edit_client(client_id):

        if not client_admin_required():
            return redirect(url_for("dashboard"))

        conn = get_connection()
        cur = conn.cursor()

        try:

            # --------------------------------------------
            # GET CLIENT
            # --------------------------------------------

            cur.execute("""
                SELECT
                    client_id,
                    client_name,
                    contact_person,
                    email,
                    username,
                    active
                FROM clients
                WHERE client_id = %s
            """, (client_id,))

            client = cur.fetchone()

            if not client:

                return "Client not found.", 404


            # --------------------------------------------
            # UPDATE CLIENT
            # --------------------------------------------

            if request.method == "POST":

                first_name = request.form.get(
                    "client_name",
                    ""
                ).strip()

                last_name = request.form.get(
                    "contact_person",
                    ""
                ).strip()

                email = request.form.get(
                    "email",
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


                if not first_name:

                    return render_template(
                        "edit_client.html",
                        client=client,
                        error="First Name is required."
                    )


                if not last_name:

                    return render_template(
                        "edit_client.html",
                        client=client,
                        error="Last Name is required."
                    )


                if not username:

                    return render_template(
                        "edit_client.html",
                        client=client,
                        error="Username is required."
                    )


                # ----------------------------------------
                # DUPLICATE USERNAME CHECK
                # ----------------------------------------

                cur.execute("""
                    SELECT client_id
                    FROM clients
                    WHERE LOWER(username) = LOWER(%s)
                      AND client_id <> %s
                """, (
                    username,
                    client_id
                ))

                duplicate = cur.fetchone()

                if duplicate:

                    return render_template(
                        "edit_client.html",
                        client=client,
                        error="Username already exists."
                    )


                # ----------------------------------------
                # UPDATE WITHOUT PASSWORD
                # ----------------------------------------

                if not password:

                    cur.execute("""
                        UPDATE clients
                        SET
                            client_name = %s,
                            contact_person = %s,
                            email = %s,
                            username = %s
                        WHERE client_id = %s
                    """, (
                        first_name,
                        last_name,
                        email,
                        username,
                        client_id
                    ))


                # ----------------------------------------
                # UPDATE WITH PASSWORD
                # ----------------------------------------

                else:

                    # Create new bcrypt hash for Client Portal login
                    password_hash = bcrypt.hashpw(
                        password.encode("utf-8"),
                        bcrypt.gensalt()
                    ).decode("utf-8")


                    # Create encrypted password for Admin recovery
                    encrypted_password = password_cipher.encrypt(
                        password.encode("utf-8")
                    ).decode("utf-8")


                    # Update client details and bcrypt password
                    cur.execute("""
                        UPDATE clients
                        SET
                            client_name = %s,
                            contact_person = %s,
                            email = %s,
                            username = %s,
                            password_hash = %s
                        WHERE client_id = %s
                    """, (
                        first_name,
                        last_name,
                        email,
                        username,
                        password_hash,
                        client_id
                    ))


                    # Insert or update encrypted password
                    cur.execute("""
                        INSERT INTO client_credentials (
                            client_id,
                            encrypted_password
                        )
                        VALUES (%s, %s)
                        ON CONFLICT (client_id)
                        DO UPDATE SET
                            encrypted_password = EXCLUDED.encrypted_password,
                            updated_at = CURRENT_TIMESTAMP
                    """, (
                        client_id,
                        encrypted_password
                    ))


                conn.commit()


                return redirect(
                    url_for("client_admin_clients")
                )


            return render_template(
                "edit_client.html",
                client=client,
                error=None
            )

        finally:

            cur.close()
            conn.close()


    # ========================================================
    # ACTIVATE / DEACTIVATE CLIENT
    # ========================================================

    @app.route(
        "/clients/<int:client_id>/toggle",
        methods=["POST"]
    )
    def toggle_client(client_id):

        if not client_admin_required():
            return redirect(url_for("dashboard"))

        conn = get_connection()
        cur = conn.cursor()

        try:

            cur.execute("""
                UPDATE clients
                SET active = NOT active
                WHERE client_id = %s
            """, (client_id,))

            conn.commit()

        finally:

            cur.close()
            conn.close()


        return redirect(
            url_for("client_admin_clients")
        )


    # ========================================================
    # MANAGE CLIENT JOBS
    # ========================================================

    @app.route("/clients/<int:client_id>/jobs")
    def client_admin_jobs(client_id):

        if not client_admin_required():
            return redirect(url_for("dashboard"))

        conn = get_connection()
        cur = conn.cursor()

        try:

            # --------------------------------------------
            # CLIENT
            # --------------------------------------------

            cur.execute("""
                SELECT
                    client_id,
                    client_name,
                    contact_person,
                    email,
                    username,
                    active
                FROM clients
                WHERE client_id = %s
            """, (client_id,))

            client = cur.fetchone()

            if not client:

                return "Client not found.", 404


            # --------------------------------------------
            # JOBS
            # --------------------------------------------

            cur.execute("""
                SELECT
                    j.job_id,
                    j.job_name,
                    j.year_end,
                    j.date_of_el,
                    j.current_stage,
                    j.overall_status,

                    (
                        SELECT
                            CONCAT_WS(
                                ' ',
                                c2.client_name,
                                c2.contact_person
                            )

                        FROM client_jobs cj2

                        INNER JOIN clients c2
                            ON c2.client_id = cj2.client_id

                        WHERE cj2.job_id::text = j.job_id::text
                          AND cj2.active = TRUE

                        ORDER BY cj2.created_at DESC

                        LIMIT 1

                    ) AS current_client,

                    EXISTS (
                        SELECT 1

                        FROM client_jobs cj3

                        WHERE cj3.job_id::text = j.job_id::text
                          AND cj3.client_id = %s
                          AND cj3.active = TRUE

                    ) AS assigned_to_this_client

                FROM jobs j

                ORDER BY j.updated_at DESC
            """, (client_id,))

            jobs = cur.fetchall()

        finally:

            cur.close()
            conn.close()


        return render_template(
            "client_jobs.html",
            client=client,
            jobs=jobs,
            message=request.args.get("message")
        )


    # ========================================================
    # SAVE CLIENT JOB ASSIGNMENTS
    # ========================================================

    @app.route(
        "/clients/<int:client_id>/jobs/save",
        methods=["POST"]
    )
    def save_client_jobs(client_id):

        if not client_admin_required():
            return redirect(url_for("dashboard"))

        selected_job_ids = request.form.getlist(
            "job_ids"
        )

        conn = get_connection()
        cur = conn.cursor()

        try:

            # --------------------------------------------
            # VERIFY CLIENT
            # --------------------------------------------

            cur.execute("""
                SELECT client_id
                FROM clients
                WHERE client_id = %s
            """, (client_id,))

            client = cur.fetchone()

            if not client:

                return "Client not found.", 404


            # --------------------------------------------
            # GET ALL JOB IDs
            # --------------------------------------------

            cur.execute("""
                SELECT job_id
                FROM jobs
            """)

            all_job_ids = {
                str(row[0])
                for row in cur.fetchall()
            }


            selected_job_ids = {
                str(job_id)
                for job_id in selected_job_ids
                if str(job_id) in all_job_ids
            }


            # --------------------------------------------
            # DEACTIVATE CURRENT CLIENT ASSIGNMENTS
            # --------------------------------------------

            cur.execute("""
                UPDATE client_jobs
                SET active = FALSE
                WHERE client_id = %s
            """, (client_id,))


            # --------------------------------------------
            # ASSIGN SELECTED JOBS
            # --------------------------------------------

            for job_id in selected_job_ids:

                cur.execute("""
                    SELECT client_job_id
                    FROM client_jobs
                    WHERE client_id = %s
                      AND job_id::text = %s
                """, (
                    client_id,
                    job_id
                ))

                existing = cur.fetchone()


                if existing:

                    cur.execute("""
                        UPDATE client_jobs
                        SET active = TRUE
                        WHERE client_job_id = %s
                    """, (existing[0],))

                else:

                    cur.execute("""
                        INSERT INTO client_jobs (
                            client_id,
                            job_id,
                            active
                        )
                        VALUES (
                            %s,
                            %s,
                            TRUE
                        )
                    """, (
                        client_id,
                        job_id
                    ))


            conn.commit()

        except Exception:

            conn.rollback()
            raise

        finally:

            cur.close()
            conn.close()


        return redirect(
            url_for(
                "client_admin_jobs",
                client_id=client_id,
                message="Job assignments updated successfully."
            )
        )


    # ========================================================
    # ASSIGN ONE JOB DIRECTLY TO CLIENT
    # ========================================================

    @app.route(
        "/jobs/<job_id>/assign-client",
        methods=["POST"]
    )
    def assign_client_to_job(job_id):

        if not client_admin_required():
            return redirect(url_for("dashboard"))

        client_id = request.form.get(
            "client_id"
        )

        if not client_id:

            return redirect(
                url_for("all_jobs")
            )


        conn = get_connection()
        cur = conn.cursor()

        try:

            # --------------------------------------------
            # CHECK CLIENT
            # --------------------------------------------

            cur.execute("""
                SELECT client_id
                FROM clients
                WHERE client_id = %s
                  AND active = TRUE
            """, (client_id,))

            client = cur.fetchone()

            if not client:

                return "Invalid client.", 400


            # --------------------------------------------
            # DEACTIVATE OTHER CLIENT ASSIGNMENTS
            # --------------------------------------------

            cur.execute("""
                UPDATE client_jobs
                SET active = FALSE
                WHERE job_id::text = %s
            """, (str(job_id),))


            # --------------------------------------------
            # CHECK EXISTING RECORD
            # --------------------------------------------

            cur.execute("""
                SELECT client_job_id
                FROM client_jobs
                WHERE client_id = %s
                  AND job_id::text = %s
            """, (
                client_id,
                str(job_id)
            ))

            existing = cur.fetchone()


            if existing:

                cur.execute("""
                    UPDATE client_jobs
                    SET active = TRUE
                    WHERE client_job_id = %s
                """, (existing[0],))

            else:

                cur.execute("""
                    INSERT INTO client_jobs (
                        client_id,
                        job_id,
                        active
                    )
                    VALUES (
                        %s,
                        %s,
                        TRUE
                    )
                """, (
                    client_id,
                    str(job_id)
                ))


            conn.commit()

        finally:

            cur.close()
            conn.close()


        return redirect(
            url_for(
                "job_details",
                job_id=job_id
            )
        )