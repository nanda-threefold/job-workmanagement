-- 005: Expected completion dates by workflow stage, with audit history.
-- Apply once to the shared PostgreSQL database used by Workflow Management and Client Portal.
-- No existing jobs, workflow rows, time entries, fees or budgets are altered.

CREATE TABLE IF NOT EXISTS wm_stage_expected_dates (
    job_id VARCHAR(120) NOT NULL,
    stage VARCHAR(40) NOT NULL
        CHECK (stage IN ('Preparation','Internal Review','Manager Review','Partner Review')),
    expected_completion_date DATE NOT NULL,
    updated_by INTEGER,
    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    reason TEXT,
    PRIMARY KEY (job_id, stage)
);

CREATE TABLE IF NOT EXISTS wm_stage_expected_date_history (
    history_id BIGSERIAL PRIMARY KEY,
    job_id VARCHAR(120) NOT NULL,
    stage VARCHAR(40) NOT NULL
        CHECK (stage IN ('Preparation','Internal Review','Manager Review','Partner Review')),
    old_expected_date DATE,
    new_expected_date DATE NOT NULL,
    reason TEXT NOT NULL,
    updated_by INTEGER,
    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS idx_wm_expected_date_history_job_stage
    ON wm_stage_expected_date_history(job_id, stage, updated_at DESC);
