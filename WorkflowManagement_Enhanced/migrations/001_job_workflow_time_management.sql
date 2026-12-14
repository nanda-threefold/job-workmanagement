-- Additive migration for Job Workflow & Time Management.
-- Run against workflow_management. Existing application tables are not modified.
CREATE TABLE IF NOT EXISTS wm_job_signoffs (
    signoff_id BIGSERIAL PRIMARY KEY,
    job_id VARCHAR(120) NOT NULL,
    stage VARCHAR(30) NOT NULL,
    user_id INTEGER NOT NULL,
    status VARCHAR(20) NOT NULL DEFAULT 'Completed',
    remarks TEXT,
    signed_off_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(job_id, stage)
);
CREATE TABLE IF NOT EXISTS wm_time_entries (
    time_entry_id BIGSERIAL PRIMARY KEY,
    job_id VARCHAR(120) NOT NULL,
    client_id INTEGER,
    user_id INTEGER NOT NULL,
    work_date DATE NOT NULL DEFAULT CURRENT_DATE,
    activity VARCHAR(100) NOT NULL,
    description TEXT,
    hours NUMERIC(8,2) NOT NULL CHECK (hours > 0 AND hours <= 24),
    billable BOOLEAN NOT NULL DEFAULT TRUE,
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS wm_job_budgets (
    job_id VARCHAR(120) PRIMARY KEY,
    preparer_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
    reviewer_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
    manager_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
    partner_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
    updated_by INTEGER,
    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS wm_job_fees (
    job_id VARCHAR(120) PRIMARY KEY,
    quoted_fees NUMERIC(14,2) NOT NULL DEFAULT 0,
    agreed_fees NUMERIC(14,2) NOT NULL DEFAULT 0,
    invoiced_fees NUMERIC(14,2) NOT NULL DEFAULT 0,
    updated_by INTEGER,
    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_wm_time_job ON wm_time_entries(job_id);
CREATE INDEX IF NOT EXISTS idx_wm_time_user_date ON wm_time_entries(user_id, work_date);
CREATE INDEX IF NOT EXISTS idx_wm_signoffs_job ON wm_job_signoffs(job_id);
