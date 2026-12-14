-- Workflow Management: enforce one record per visible Job ID + Engagement + Year End.
-- Prerequisite: jobs.base_job_id exists (the current multi-engagement application requires it).
-- Back up the TEST database before running this migration.
--
-- Existing ISO dates and year-range separators are standardized first so that
-- values such as 2025-12-31 and 12/31/2025 are treated as the same year end.

DO $$
BEGIN
    IF NOT EXISTS (
        SELECT 1
        FROM information_schema.columns
        WHERE table_schema = current_schema()
          AND table_name = 'jobs'
          AND column_name = 'base_job_id'
    ) THEN
        RAISE EXCEPTION
          'jobs.base_job_id is missing. Apply the approved multi-engagement base_job_id migration first.';
    END IF;
END $$;

UPDATE jobs
SET year_end = TO_CHAR(TO_DATE(BTRIM(year_end), 'YYYY-MM-DD'), 'MM/DD/YYYY')
WHERE BTRIM(COALESCE(year_end, '')) ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}$';

UPDATE jobs
SET year_end = REGEXP_REPLACE(BTRIM(year_end), E'\\s*[-–/]\\s*', ' - ', 'g')
WHERE BTRIM(COALESCE(year_end, '')) ~ '^[0-9]{4}\\s*[-–/]\\s*[0-9]{4}$';

-- PRE-CHECK: This query must return no rows before the unique index is created.
-- If it returns rows, review every listed internal_job_id and all child records.
SELECT
    LOWER(BTRIM(COALESCE(base_job_id, job_id))) AS visible_job_id,
    LOWER(BTRIM(COALESCE(engagement_type, ''))) AS engagement_type,
    LOWER(BTRIM(COALESCE(year_end, ''))) AS year_end,
    COUNT(*) AS duplicate_count,
    ARRAY_AGG(job_id ORDER BY job_id) AS internal_job_ids
FROM jobs
GROUP BY 1,2,3
HAVING COUNT(*) > 1;

DO $$
BEGIN
    IF EXISTS (
        SELECT 1
        FROM jobs
        GROUP BY
            LOWER(BTRIM(COALESCE(base_job_id, job_id))),
            LOWER(BTRIM(COALESCE(engagement_type, ''))),
            LOWER(BTRIM(COALESCE(year_end, '')))
        HAVING COUNT(*) > 1
    ) THEN
        RAISE EXCEPTION
          'Duplicate visible Job ID + Engagement Type + Year End combinations exist. Review the pre-check query before applying this index.';
    END IF;
END $$;

CREATE UNIQUE INDEX IF NOT EXISTS uq_jobs_visible_id_engagement_year_end
ON jobs (
    LOWER(BTRIM(COALESCE(base_job_id, job_id))),
    LOWER(BTRIM(COALESCE(engagement_type, ''))),
    LOWER(BTRIM(COALESCE(year_end, '')))
);
