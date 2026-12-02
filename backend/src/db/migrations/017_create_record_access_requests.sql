
-- 017_create_record_access_requests.sql
-- Temporary, explicitly approved access to ministry records.
-- Access grants are separate from document routing and workflow assignments.

CREATE TABLE IF NOT EXISTS record_access_requests (
    id UUID PRIMARY KEY DEFAULT gen_random_uuid(),

    requester_user_id UUID NOT NULL REFERENCES users(id),
    requester_office_id UUID NOT NULL REFERENCES offices(id),

    target_type TEXT NOT NULL
        CHECK (target_type IN (
            'document',
            'file',
            'matter',
            'selected_records',
            'office_workflow'
        )),

    target_document_id UUID REFERENCES documents(id),
    target_file_id UUID REFERENCES ministry_files(id),
    target_matter_id UUID REFERENCES matters(id),
    target_office_id UUID REFERENCES offices(id),

    -- Selected records are explicit references, not blanket office access.
    selected_records JSONB NOT NULL DEFAULT '[]'::jsonb
        CHECK (jsonb_typeof(selected_records) = 'array'),

    purpose TEXT NOT NULL
        CHECK (length(trim(purpose)) BETWEEN 5 AND 2000),

    requested_actions JSONB NOT NULL DEFAULT '["view"]'::jsonb
        CHECK (jsonb_typeof(requested_actions) = 'array'),

    requested_start_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    requested_end_at TIMESTAMPTZ NOT NULL,

    status TEXT NOT NULL DEFAULT 'pending'
        CHECK (status IN (
            'pending',
            'approved',
            'declined',
            'cancelled',
            'expired',
            'revoked'
        )),

    decided_by_user_id UUID REFERENCES users(id),
    decided_by_office_id UUID REFERENCES offices(id),
    decision_note TEXT,
    decided_at TIMESTAMPTZ,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    CHECK (requested_end_at > requested_start_at),

    CHECK (
        (target_type = 'document'
            AND target_document_id IS NOT NULL
            AND target_file_id IS NULL
            AND target_matter_id IS NULL
            AND target_office_id IS NULL)
        OR
        (target_type = 'file'
            AND target_document_id IS NULL
            AND target_file_id IS NOT NULL
            AND target_matter_id IS NULL
            AND target_office_id IS NULL)
        OR
        (target_type = 'matter'
            AND target_document_id IS NULL
            AND target_file_id IS NULL
            AND target_matter_id IS NOT NULL
            AND target_office_id IS NULL)
        OR
        (target_type = 'selected_records'
            AND target_document_id IS NULL
            AND target_file_id IS NULL
            AND target_matter_id IS NULL
            AND target_office_id IS NULL
            AND jsonb_array_length(selected_records) > 0)
        OR
        (target_type = 'office_workflow'
            AND target_document_id IS NULL
            AND target_file_id IS NULL
            AND target_matter_id IS NULL
            AND target_office_id IS NOT NULL)
    )
);

CREATE TABLE IF NOT EXISTS record_access_grants (
    id UUID PRIMARY KEY DEFAULT gen_random_uuid(),

    request_id UUID NOT NULL UNIQUE
        REFERENCES record_access_requests(id),

    grantee_office_id UUID NOT NULL REFERENCES offices(id),

    -- Approved actions are constrained further in backend validation.
    approved_actions JSONB NOT NULL DEFAULT '["view"]'::jsonb
        CHECK (jsonb_typeof(approved_actions) = 'array'),

    starts_at TIMESTAMPTZ NOT NULL,
    expires_at TIMESTAMPTZ NOT NULL,

    granted_by_user_id UUID NOT NULL REFERENCES users(id),
    granted_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    revoked_by_user_id UUID REFERENCES users(id),
    revoked_at TIMESTAMPTZ,
    revocation_note TEXT,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    CHECK (expires_at > starts_at),

    CHECK (
        (revoked_at IS NULL AND revoked_by_user_id IS NULL)
        OR
        (revoked_at IS NOT NULL AND revoked_by_user_id IS NOT NULL)
    )
);

CREATE TABLE IF NOT EXISTS record_access_audit (
    id UUID PRIMARY KEY DEFAULT gen_random_uuid(),

    request_id UUID REFERENCES record_access_requests(id),
    grant_id UUID REFERENCES record_access_grants(id),

    actor_user_id UUID NOT NULL REFERENCES users(id),
    actor_office_id UUID REFERENCES offices(id),

    action TEXT NOT NULL CHECK (action IN (
        'requested',
        'approved',
        'declined',
        'cancelled',
        'revoked',
        'expired'
    )),

    details JSONB NOT NULL DEFAULT '{}'::jsonb,
    occurred_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_record_access_requests_requester
    ON record_access_requests(requester_office_id, created_at DESC);

CREATE INDEX IF NOT EXISTS idx_record_access_requests_status
    ON record_access_requests(status, created_at DESC);

CREATE INDEX IF NOT EXISTS idx_record_access_requests_target_document
    ON record_access_requests(target_document_id);

CREATE INDEX IF NOT EXISTS idx_record_access_requests_target_file
    ON record_access_requests(target_file_id);

CREATE INDEX IF NOT EXISTS idx_record_access_requests_target_matter
    ON record_access_requests(target_matter_id);

CREATE INDEX IF NOT EXISTS idx_record_access_requests_target_office
    ON record_access_requests(target_office_id);

CREATE INDEX IF NOT EXISTS idx_record_access_grants_active
    ON record_access_grants(grantee_office_id, starts_at, expires_at)
    WHERE revoked_at IS NULL;

CREATE INDEX IF NOT EXISTS idx_record_access_audit_request
    ON record_access_audit(request_id, occurred_at DESC);

CREATE INDEX IF NOT EXISTS idx_record_access_audit_occurred
    ON record_access_audit(occurred_at DESC);
