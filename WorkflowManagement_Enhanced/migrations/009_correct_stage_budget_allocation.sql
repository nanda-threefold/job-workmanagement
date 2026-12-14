-- Migration 009: Correct existing stage budget allocations to 60% / 20% / 10% / 10%.
-- Run after migrations 007 and 008. Does not change jobs with no total budget assigned.
BEGIN;
UPDATE wm_job_budgets
SET preparer_hours = ROUND(COALESCE(total_budget_hours, 0) * 0.60, 2),
    reviewer_hours = ROUND(COALESCE(total_budget_hours, 0) * 0.20, 2),
    manager_hours = ROUND(COALESCE(total_budget_hours, 0) * 0.10, 2),
    partner_hours = COALESCE(total_budget_hours, 0)
                    - ROUND(COALESCE(total_budget_hours, 0) * 0.60, 2)
                    - ROUND(COALESCE(total_budget_hours, 0) * 0.20, 2)
                    - ROUND(COALESCE(total_budget_hours, 0) * 0.10, 2),
    updated_at = CURRENT_TIMESTAMP
WHERE COALESCE(total_budget_hours, 0) > 0;
COMMIT;

SELECT job_id, total_budget_hours, preparer_hours, reviewer_hours,
       manager_hours, partner_hours,
       preparer_hours + reviewer_hours + manager_hours + partner_hours AS stage_total
FROM wm_job_budgets
ORDER BY job_id;
