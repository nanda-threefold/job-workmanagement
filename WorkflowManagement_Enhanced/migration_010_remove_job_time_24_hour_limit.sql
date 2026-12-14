-- Migration: remove the 24-hour maximum from JOB time entries.
-- Stage budget allocations remain reporting/planning values and do not restrict time entry.
-- This does not change the separate Internal / Leave entry validation.

DO $$
DECLARE
    constraint_row RECORD;
BEGIN
    FOR constraint_row IN
        SELECT conname
        FROM pg_constraint
        WHERE conrelid = 'wm_time_entries'::regclass
          AND contype = 'c'
          AND pg_get_constraintdef(oid) ILIKE '%hours%'
          AND pg_get_constraintdef(oid) ILIKE '%24%'
    LOOP
        EXECUTE format('ALTER TABLE wm_time_entries DROP CONSTRAINT %I',
                       constraint_row.conname);
    END LOOP;
END $$;

-- Verify the remaining CHECK constraints on wm_time_entries.
SELECT conname, pg_get_constraintdef(oid) AS constraint_definition
FROM pg_constraint
WHERE conrelid = 'wm_time_entries'::regclass
  AND contype = 'c';
