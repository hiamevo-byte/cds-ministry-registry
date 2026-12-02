ALTER TABLE ministry_files
ADD COLUMN initial_office_id UUID;

ALTER TABLE ministry_files
ADD COLUMN current_office_id UUID;

ALTER TABLE ministry_files
ADD COLUMN current_assignee_id UUID;

ALTER TABLE ministry_files
ADD CONSTRAINT fk_ministry_files_initial_office
FOREIGN KEY (initial_office_id)
REFERENCES offices(id);

ALTER TABLE ministry_files
ADD CONSTRAINT fk_ministry_files_current_office
FOREIGN KEY (current_office_id)
REFERENCES offices(id);

ALTER TABLE ministry_files
ADD CONSTRAINT fk_ministry_files_current_assignee
FOREIGN KEY (current_assignee_id)
REFERENCES users(id);

CREATE INDEX IF NOT EXISTS idx_ministry_files_initial_office_id
ON ministry_files(initial_office_id);

CREATE INDEX IF NOT EXISTS idx_ministry_files_current_office_id
ON ministry_files(current_office_id);

CREATE INDEX IF NOT EXISTS idx_ministry_files_current_assignee_id
ON ministry_files(current_assignee_id);