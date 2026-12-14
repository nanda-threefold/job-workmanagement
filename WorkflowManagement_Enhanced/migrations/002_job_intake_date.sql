-- Additive migration: stores the date the job was received/assigned.
ALTER TABLE jobs ADD COLUMN IF NOT EXISTS job_intake_date DATE;
