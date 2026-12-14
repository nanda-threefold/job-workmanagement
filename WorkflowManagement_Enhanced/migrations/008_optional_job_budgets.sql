-- Migration 008: optional job budgets
-- Blank budget fields in Create Job are represented by 0.00 in the database.
-- Existing approved budgets and stage allocations are preserved.

BEGIN;

ALTER TABLE wm_job_budgets
    ADD COLUMN IF NOT EXISTS total_budget_hours NUMERIC(8,2) DEFAULT 0,
    ADD COLUMN IF NOT EXISTS preparer_hours NUMERIC(8,2) DEFAULT 0,
    ADD COLUMN IF NOT EXISTS reviewer_hours NUMERIC(8,2) DEFAULT 0,
    ADD COLUMN IF NOT EXISTS manager_hours NUMERIC(8,2) DEFAULT 0,
    ADD COLUMN IF NOT EXISTS partner_hours NUMERIC(8,2) DEFAULT 0;

UPDATE wm_job_budgets
SET total_budget_hours = COALESCE(total_budget_hours, 0),
    preparer_hours = COALESCE(preparer_hours, 0),
    reviewer_hours = COALESCE(reviewer_hours, 0),
    manager_hours = COALESCE(manager_hours, 0),
    partner_hours = COALESCE(partner_hours, 0);

ALTER TABLE wm_job_budgets
    ALTER COLUMN total_budget_hours SET DEFAULT 0,
    ALTER COLUMN total_budget_hours SET NOT NULL,
    ALTER COLUMN preparer_hours SET DEFAULT 0,
    ALTER COLUMN preparer_hours SET NOT NULL,
    ALTER COLUMN reviewer_hours SET DEFAULT 0,
    ALTER COLUMN reviewer_hours SET NOT NULL,
    ALTER COLUMN manager_hours SET DEFAULT 0,
    ALTER COLUMN manager_hours SET NOT NULL,
    ALTER COLUMN partner_hours SET DEFAULT 0,
    ALTER COLUMN partner_hours SET NOT NULL;

COMMIT;

-- Verification: all stage budgets should add up to the total budget.
SELECT job_id, total_budget_hours, preparer_hours, reviewer_hours,
       manager_hours, partner_hours,
       (preparer_hours + reviewer_hours + manager_hours + partner_hours) AS stage_total
FROM wm_job_budgets
ORDER BY job_id;
