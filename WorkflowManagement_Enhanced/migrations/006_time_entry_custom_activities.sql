-- 006: Shared custom activity options for time entry dropdowns.
-- Run once against the same PostgreSQL database used by Workflow Management.
CREATE TABLE IF NOT EXISTS wm_time_activities (
    activity_id BIGSERIAL PRIMARY KEY,
    activity_name VARCHAR(100) NOT NULL,
    active BOOLEAN NOT NULL DEFAULT TRUE,
    created_by INTEGER,
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE UNIQUE INDEX IF NOT EXISTS idx_wm_time_activities_name_lower
    ON wm_time_activities (LOWER(activity_name));
