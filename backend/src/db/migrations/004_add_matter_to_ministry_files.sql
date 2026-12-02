ALTER TABLE ministry_files
ADD COLUMN matter_id UUID;

ALTER TABLE ministry_files
ADD CONSTRAINT fk_ministry_files_matter
FOREIGN KEY (matter_id)
REFERENCES matters(id);

CREATE INDEX IF NOT EXISTS idx_ministry_files_matter_id
ON ministry_files(matter_id);