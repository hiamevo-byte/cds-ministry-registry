ALTER TABLE documents
ADD COLUMN matter_id UUID;

ALTER TABLE documents
ADD CONSTRAINT fk_documents_matter
FOREIGN KEY (matter_id)
REFERENCES matters(id);

CREATE INDEX IF NOT EXISTS idx_documents_matter_id
ON documents(matter_id);