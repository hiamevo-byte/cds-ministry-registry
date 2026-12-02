-- Allow Ministry Files to exist without an office assignment.
-- Filing and routing are separate operations.

ALTER TABLE ministry_files
  ALTER COLUMN initial_office DROP NOT NULL,
  ALTER COLUMN current_office DROP NOT NULL;