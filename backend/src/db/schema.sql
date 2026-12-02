CREATE TABLE IF NOT EXISTS organizations (
    id UUID PRIMARY KEY,
    name TEXT NOT NULL,
    organization_type TEXT,
    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS ministry_files (
    id UUID PRIMARY KEY,
    file_reference TEXT NOT NULL UNIQUE,
    file_name TEXT NOT NULL,
    organization_id UUID,
    subject TEXT NOT NULL,

    initial_office TEXT NOT NULL,
    initial_unit TEXT,

    current_office TEXT NOT NULL,
    current_unit TEXT,
    current_assignee TEXT,

    status TEXT NOT NULL,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    CONSTRAINT fk_ministry_files_organization
        FOREIGN KEY (organization_id)
        REFERENCES organizations(id)
);

CREATE TABLE IF NOT EXISTS documents (
    id UUID PRIMARY KEY,
    document_id TEXT NOT NULL UNIQUE,
    file_id UUID NOT NULL,

    file_name TEXT NOT NULL,
    document_type TEXT NOT NULL,
    subject TEXT NOT NULL,

    organization_id UUID,
    sender_reference TEXT,

    received_date DATE NOT NULL,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    verified_at TIMESTAMPTZ,
    verified BOOLEAN NOT NULL DEFAULT FALSE,

    CONSTRAINT fk_documents_file
        FOREIGN KEY (file_id)
        REFERENCES ministry_files(id)
        ON DELETE CASCADE,

    CONSTRAINT fk_documents_organization
        FOREIGN KEY (organization_id)
        REFERENCES organizations(id)
);

CREATE TABLE IF NOT EXISTS workflow_events (
    id UUID PRIMARY KEY,
    file_id UUID NOT NULL,

    action TEXT NOT NULL,

    from_office TEXT,
    from_unit TEXT,

    to_office TEXT,
    to_unit TEXT,

    performed_by TEXT NOT NULL,

    occurred_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    note TEXT,

    CONSTRAINT fk_workflow_events_file
        FOREIGN KEY (file_id)
        REFERENCES ministry_files(id)
        ON DELETE CASCADE
);

CREATE TABLE IF NOT EXISTS drafts (
    id UUID PRIMARY KEY,

    process_type TEXT NOT NULL,
    current_step TEXT NOT NULL,

    created_by TEXT,

    status TEXT NOT NULL DEFAULT 'active',

    payload JSONB NOT NULL,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    last_saved_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);