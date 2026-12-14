BEGIN;

ALTER TABLE wm_job_budgets
    ADD COLUMN IF NOT EXISTS total_budget_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
    ADD COLUMN IF NOT EXISTS preparer_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
    ADD COLUMN IF NOT EXISTS reviewer_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
    ADD COLUMN IF NOT EXISTS manager_hours NUMERIC(8,2) NOT NULL DEFAULT 0,
    ADD COLUMN IF NOT EXISTS partner_hours NUMERIC(8,2) NOT NULL DEFAULT 0;

-- Preserve existing stage allocations; backfill total budget only where it is not yet populated.
UPDATE wm_job_budgets
SET total_budget_hours = preparer_hours + reviewer_hours + manager_hours + partner_hours
WHERE COALESCE(total_budget_hours, 0) = 0
  AND (COALESCE(preparer_hours,0) + COALESCE(reviewer_hours,0)
     + COALESCE(manager_hours,0) + COALESCE(partner_hours,0)) > 0;

COMMIT;

SELECT job_id, total_budget_hours, preparer_hours, reviewer_hours,
       manager_hours, partner_hours,
       preparer_hours + reviewer_hours + manager_hours + partner_hours AS stage_total
FROM wm_job_budgets
ORDER BY job_id;
