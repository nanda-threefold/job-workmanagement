-- Migration: support non-job, internal and leave time entries.
-- PostgreSQL. Run against the same database used by Workflow Management.
-- This migration is additive and safe to run more than once.

BEGIN;

-- Ensure the base tables exist when this migration is run before the app's first startup.
CREATE TABLE IF NOT EXISTS wm_time_entries (
    time_entry_id BIGSERIAL PRIMARY KEY,
    job_id VARCHAR(120),
    client_id INTEGER,
    user_id INTEGER NOT NULL,
    work_date DATE NOT NULL DEFAULT CURRENT_DATE,
    activity VARCHAR(100) NOT NULL,
    description TEXT,
    hours NUMERIC(8,2) NOT NULL CHECK (hours > 0 AND hours <= 24),
    billable BOOLEAN NOT NULL DEFAULT TRUE,
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    billing_type VARCHAR(20) NOT NULL DEFAULT 'Billable'
);

CREATE TABLE IF NOT EXISTS wm_time_activities (
    activity_id BIGSERIAL PRIMARY KEY,
    activity_name VARCHAR(100) NOT NULL,
    active BOOLEAN NOT NULL DEFAULT TRUE,
    created_by INTEGER,
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);

-- 1. Allow a time entry to exist without a client job.
ALTER TABLE wm_time_entries
    ALTER COLUMN job_id DROP NOT NULL;

-- 2. Identify the activity code and distinguish job vs non-job entries.
ALTER TABLE wm_time_entries
    ADD COLUMN IF NOT EXISTS activity_code VARCHAR(20);

ALTER TABLE wm_time_entries
    ADD COLUMN IF NOT EXISTS entry_type VARCHAR(20) NOT NULL DEFAULT 'JOB';

ALTER TABLE wm_time_entries
    ADD COLUMN IF NOT EXISTS billing_type VARCHAR(20) NOT NULL DEFAULT 'Billable';

-- 3. Extend the shared activity master.
ALTER TABLE wm_time_activities
    ADD COLUMN IF NOT EXISTS activity_code VARCHAR(20);

ALTER TABLE wm_time_activities
    ADD COLUMN IF NOT EXISTS activity_category VARCHAR(20) NOT NULL DEFAULT 'JOB';

ALTER TABLE wm_time_activities
    ADD COLUMN IF NOT EXISTS requires_job BOOLEAN NOT NULL DEFAULT TRUE;

ALTER TABLE wm_time_activities
    ADD COLUMN IF NOT EXISTS default_billing_type VARCHAR(20) NOT NULL DEFAULT 'Non Billable';

CREATE UNIQUE INDEX IF NOT EXISTS idx_wm_time_activities_code
    ON wm_time_activities (activity_code)
    WHERE activity_code IS NOT NULL;

-- 4. Seed standard non-job activities.
-- ON CONFLICT DO NOTHING protects any existing activity-name/code unique indexes.
INSERT INTO wm_time_activities
    (activity_code, activity_name, activity_category, requires_job, default_billing_type, active)
VALUES
    ('HLDY',  'Holiday',           'LEAVE',    FALSE, 'Other',       TRUE),
    ('HLFDY', 'Half Day Leave',    'LEAVE',    FALSE, 'Other',       TRUE),
    ('SCKLV', 'Sick/Casual Leave', 'LEAVE',    FALSE, 'Other',       TRUE),
    ('PRMSN', 'Permission',        'LEAVE',    FALSE, 'Other',       TRUE),
    ('ADMN',  'Admin',             'INTERNAL', FALSE, 'Non Billable',TRUE)
ON CONFLICT DO NOTHING;

-- If one of these names already existed as a legacy custom activity, attach its code.
UPDATE wm_time_activities
SET activity_code = 'HLDY', activity_category = 'LEAVE',
    requires_job = FALSE, default_billing_type = 'Other', active = TRUE
WHERE LOWER(activity_name) = LOWER('Holiday')
  AND (activity_code IS NULL OR activity_code = 'HLDY');

UPDATE wm_time_activities
SET activity_code = 'HLFDY', activity_category = 'LEAVE',
    requires_job = FALSE, default_billing_type = 'Other', active = TRUE
WHERE LOWER(activity_name) IN ('half day leave','half-day leave')
  AND (activity_code IS NULL OR activity_code = 'HLFDY');

UPDATE wm_time_activities
SET activity_code = 'SCKLV', activity_category = 'LEAVE',
    requires_job = FALSE, default_billing_type = 'Other', active = TRUE
WHERE LOWER(activity_name) = LOWER('Sick/Casual Leave')
  AND (activity_code IS NULL OR activity_code = 'SCKLV');

UPDATE wm_time_activities
SET activity_code = 'PRMSN', activity_category = 'LEAVE',
    requires_job = FALSE, default_billing_type = 'Other', active = TRUE
WHERE LOWER(activity_name) = LOWER('Permission')
  AND (activity_code IS NULL OR activity_code = 'PRMSN');

UPDATE wm_time_activities
SET activity_code = 'ADMN', activity_category = 'INTERNAL',
    requires_job = FALSE, default_billing_type = 'Non Billable', active = TRUE
WHERE LOWER(activity_name) = LOWER('Admin')
  AND (activity_code IS NULL OR activity_code = 'ADMN');

CREATE INDEX IF NOT EXISTS idx_wm_time_entries_type_date
    ON wm_time_entries (entry_type, work_date);

CREATE INDEX IF NOT EXISTS idx_wm_time_entries_activity_code
    ON wm_time_entries (activity_code);

COMMIT;

-- 5. Verification queries (run after COMMIT).
-- SELECT column_name, is_nullable, data_type
-- FROM information_schema.columns
-- WHERE table_name='wm_time_entries'
--   AND column_name IN ('job_id','activity_code','entry_type')
-- ORDER BY column_name;
--
-- SELECT activity_code, activity_name, activity_category,
--        requires_job, default_billing_type, active
-- FROM wm_time_activities
-- WHERE activity_code IN ('HLDY','SCKLV','PRMSN','ADMN')
-- ORDER BY activity_code;
