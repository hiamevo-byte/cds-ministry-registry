CREATE TABLE IF NOT EXISTS workflow_assignments (
    id UUID PRIMARY KEY DEFAULT gen_random_uuid(),

    matter_id UUID,

    file_id UUID,

    document_id UUID,

    from_office_id UUID,

    to_office_id UUID NOT NULL,

    from_assignee_id UUID,

    to_assignee_id UUID,

    status TEXT NOT NULL DEFAULT 'Awaiting Receipt',

    assigned_by UUID NOT NULL,

    assigned_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    received_by UUID,

    received_at TIMESTAMPTZ,

    note TEXT,

    CONSTRAINT fk_workflow_assignments_matter
        FOREIGN KEY (matter_id)
        REFERENCES matters(id),

    CONSTRAINT fk_workflow_assignments_file
        FOREIGN KEY (file_id)
        REFERENCES ministry_files(id),

    CONSTRAINT fk_workflow_assignments_document
        FOREIGN KEY (document_id)
        REFERENCES documents(id),

    CONSTRAINT fk_workflow_assignments_from_office
        FOREIGN KEY (from_office_id)
        REFERENCES offices(id),

    CONSTRAINT fk_workflow_assignments_to_office
        FOREIGN KEY (to_office_id)
        REFERENCES offices(id),

    CONSTRAINT fk_workflow_assignments_from_assignee
        FOREIGN KEY (from_assignee_id)
        REFERENCES users(id),

    CONSTRAINT fk_workflow_assignments_to_assignee
        FOREIGN KEY (to_assignee_id)
        REFERENCES users(id),

    CONSTRAINT fk_workflow_assignments_assigned_by
        FOREIGN KEY (assigned_by)
        REFERENCES users(id),

    CONSTRAINT fk_workflow_assignments_received_by
        FOREIGN KEY (received_by)
        REFERENCES users(id)
);

CREATE INDEX IF NOT EXISTS idx_workflow_assignments_matter_id
ON workflow_assignments(matter_id);

CREATE INDEX IF NOT EXISTS idx_workflow_assignments_file_id
ON workflow_assignments(file_id);

CREATE INDEX IF NOT EXISTS idx_workflow_assignments_document_id
ON workflow_assignments(document_id);

CREATE INDEX IF NOT EXISTS idx_workflow_assignments_to_office_id
ON workflow_assignments(to_office_id);

CREATE INDEX IF NOT EXISTS idx_workflow_assignments_status
ON workflow_assignments(status);