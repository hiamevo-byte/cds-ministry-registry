ALTER TABLE documents
ADD COLUMN IF NOT EXISTS verified_by UUID;

ALTER TABLE documents
ADD CONSTRAINT fk_documents_verified_by
FOREIGN KEY (verified_by)
REFERENCES users(id);

CREATE INDEX IF NOT EXISTS idx_documents_verified_by
ON documents(verified_by);