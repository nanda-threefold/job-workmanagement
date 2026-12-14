-- Additive migration for job intake, engagement type, total budget and time categories.
ALTER TABLE jobs ADD COLUMN IF NOT EXISTS job_intake_date DATE;
ALTER TABLE jobs ADD COLUMN IF NOT EXISTS engagement_type VARCHAR(120);
ALTER TABLE wm_job_budgets ADD COLUMN IF NOT EXISTS total_budget_hours NUMERIC(8,2) NOT NULL DEFAULT 0;
UPDATE wm_job_budgets SET total_budget_hours=preparer_hours+reviewer_hours+manager_hours+partner_hours
 WHERE total_budget_hours=0 AND (preparer_hours+reviewer_hours+manager_hours+partner_hours)>0;
ALTER TABLE wm_time_entries ADD COLUMN IF NOT EXISTS billing_type VARCHAR(20) NOT NULL DEFAULT 'Billable';
CREATE TABLE IF NOT EXISTS wm_signoff_history (
 history_id BIGSERIAL PRIMARY KEY, job_id VARCHAR(120) NOT NULL, stage VARCHAR(30) NOT NULL,
 user_id INTEGER NOT NULL, action VARCHAR(20) NOT NULL, remarks TEXT,
 action_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
