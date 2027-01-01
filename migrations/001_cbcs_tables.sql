-- Migration: Add CBCS Timetable Management tables to Coordinator PostgreSQL DB
BEGIN;

CREATE TABLE IF NOT EXISTS cbcs_faculty_mappings (
    id SERIAL PRIMARY KEY,
    timetable TEXT NOT NULL,
    room_number TEXT NOT NULL DEFAULT '',
    subject TEXT NOT NULL,
    faculty TEXT NOT NULL,
    CONSTRAINT uq_cbcs_mapping_tt_sub_fac UNIQUE (timetable, subject, faculty)
);

CREATE INDEX IF NOT EXISTS idx_cbcs_mappings_tt_sub
    ON cbcs_faculty_mappings (timetable, subject);

CREATE INDEX IF NOT EXISTS idx_cbcs_mappings_faculty
    ON cbcs_faculty_mappings (faculty);

CREATE TABLE IF NOT EXISTS cbcs_master_grid (
    id SERIAL PRIMARY KEY,
    timetable TEXT NOT NULL,
    day TEXT NOT NULL,
    period TEXT NOT NULL,
    subject TEXT NOT NULL,
    CONSTRAINT uq_cbcs_grid_tt_day_period UNIQUE (timetable, day, period)
);

CREATE INDEX IF NOT EXISTS idx_cbcs_grid_day_period
    ON cbcs_master_grid (day, period);

COMMIT;
