
-- Ministry Files are administrative record containers, not workflow items.
-- Verification belongs to individual documents.
-- Routing and receipt are tracked through workflow assignments and events.

ALTER TABLE ministry_files
  DROP COLUMN status;
