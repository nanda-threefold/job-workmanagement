-- Job closure and controlled reopening migration (additive).
-- Run once against the Workflow Management PostgreSQL database.
ALTER TABLE jobs ADD COLUMN IF NOT EXISTS is_closed BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE jobs ADD COLUMN IF NOT EXISTS closed_at TIMESTAMP;
ALTER TABLE jobs ADD COLUMN IF NOT EXISTS closed_by INTEGER;
ALTER TABLE jobs ADD COLUMN IF NOT EXISTS closure_remarks TEXT;
ALTER TABLE jobs ADD COLUMN IF NOT EXISTS reopened_at TIMESTAMP;
ALTER TABLE jobs ADD COLUMN IF NOT EXISTS reopened_by INTEGER;

CREATE TABLE IF NOT EXISTS wm_job_closure_history (
    closure_history_id BIGSERIAL PRIMARY KEY,
    job_id VARCHAR(120) NOT NULL,
    event_type VARCHAR(40) NOT NULL,
    actor_user_id INTEGER NOT NULL,
    remarks TEXT,
    event_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    related_request_id BIGINT
);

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
);
CREATE UNIQUE INDEX IF NOT EXISTS uq_wm_pending_job_edit_request
    ON wm_job_edit_requests(job_id,requested_by) WHERE status='Pending';
CREATE INDEX IF NOT EXISTS idx_wm_job_edit_requests_job_status
    ON wm_job_edit_requests(job_id,status,created_at DESC);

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
);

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
);
CREATE INDEX IF NOT EXISTS idx_wm_closure_history_job
    ON wm_job_closure_history(job_id,event_at DESC);
