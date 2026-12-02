CREATE TABLE IF NOT EXISTS workflow_actions (
    id UUID PRIMARY KEY DEFAULT gen_random_uuid(),

    matter_id UUID,

    file_id UUID,

    document_id UUID,

    assigned_by UUID NOT NULL,

    assigned_to UUID,

    action TEXT NOT NULL,

    status TEXT NOT NULL DEFAULT 'Pending',

    due_at TIMESTAMPTZ,

    completed_by UUID,

    completed_at TIMESTAMPTZ,

    completion_note TEXT,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    CONSTRAINT fk_workflow_actions_matter
        FOREIGN KEY (matter_id)
        REFERENCES matters(id),

    CONSTRAINT fk_workflow_actions_file
        FOREIGN KEY (file_id)
        REFERENCES ministry_files(id),

    CONSTRAINT fk_workflow_actions_document
        FOREIGN KEY (document_id)
        REFERENCES documents(id),

    CONSTRAINT fk_workflow_actions_assigned_by
        FOREIGN KEY (assigned_by)
        REFERENCES users(id),

    CONSTRAINT fk_workflow_actions_assigned_to
        FOREIGN KEY (assigned_to)
        REFERENCES users(id),

    CONSTRAINT fk_workflow_actions_completed_by
        FOREIGN KEY (completed_by)
        REFERENCES users(id)
);

CREATE INDEX IF NOT EXISTS idx_workflow_actions_matter_id
ON workflow_actions(matter_id);

CREATE INDEX IF NOT EXISTS idx_workflow_actions_file_id
ON workflow_actions(file_id);

CREATE INDEX IF NOT EXISTS idx_workflow_actions_document_id
ON workflow_actions(document_id);

CREATE INDEX IF NOT EXISTS idx_workflow_actions_assigned_to
ON workflow_actions(assigned_to);

CREATE INDEX IF NOT EXISTS idx_workflow_actions_status
ON workflow_actions(status);