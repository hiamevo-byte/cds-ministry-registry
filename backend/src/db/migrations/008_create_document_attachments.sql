CREATE TABLE IF NOT EXISTS document_attachments (
    id UUID PRIMARY KEY DEFAULT gen_random_uuid(),

    document_id UUID NOT NULL,

    file_name TEXT NOT NULL,

    storage_key TEXT NOT NULL,

    mime_type TEXT,

    file_size BIGINT,

    file_hash TEXT,

    uploaded_by UUID,

    uploaded_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    CONSTRAINT fk_document_attachments_document
        FOREIGN KEY (document_id)
        REFERENCES documents(id)
        ON DELETE CASCADE,

    CONSTRAINT fk_document_attachments_uploaded_by
        FOREIGN KEY (uploaded_by)
        REFERENCES users(id)
);

CREATE INDEX IF NOT EXISTS idx_document_attachments_document_id
ON document_attachments(document_id);

CREATE INDEX IF NOT EXISTS idx_document_attachments_uploaded_by
ON document_attachments(uploaded_by);