CREATE TABLE IF NOT EXISTS workflow_comments (
    id UUID PRIMARY KEY DEFAULT gen_random_uuid(),

    matter_id UUID,

    file_id UUID,

    document_id UUID,

    workflow_event_id UUID,

    workflow_assignment_id UUID,

    workflow_action_id UUID,

    comment TEXT NOT NULL,

    created_by UUID NOT NULL,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    CONSTRAINT fk_workflow_comments_matter
        FOREIGN KEY (matter_id)
        REFERENCES matters(id),

    CONSTRAINT fk_workflow_comments_file
        FOREIGN KEY (file_id)
        REFERENCES ministry_files(id),

    CONSTRAINT fk_workflow_comments_document
        FOREIGN KEY (document_id)
        REFERENCES documents(id),

    CONSTRAINT fk_workflow_comments_event
        FOREIGN KEY (workflow_event_id)
        REFERENCES workflow_events(id),

    CONSTRAINT fk_workflow_comments_assignment
        FOREIGN KEY (workflow_assignment_id)
        REFERENCES workflow_assignments(id),

    CONSTRAINT fk_workflow_comments_action
        FOREIGN KEY (workflow_action_id)
        REFERENCES workflow_actions(id),

    CONSTRAINT fk_workflow_comments_created_by
        FOREIGN KEY (created_by)
        REFERENCES users(id)
);

CREATE INDEX IF NOT EXISTS idx_workflow_comments_matter_id
ON workflow_comments(matter_id);

CREATE INDEX IF NOT EXISTS idx_workflow_comments_file_id
ON workflow_comments(file_id);

CREATE INDEX IF NOT EXISTS idx_workflow_comments_document_id
ON workflow_comments(document_id);

CREATE INDEX IF NOT EXISTS idx_workflow_comments_event_id
ON workflow_comments(workflow_event_id);

CREATE INDEX IF NOT EXISTS idx_workflow_comments_assignment_id
ON workflow_comments(workflow_assignment_id);

CREATE INDEX IF NOT EXISTS idx_workflow_comments_action_id
ON workflow_comments(workflow_action_id);

CREATE INDEX IF NOT EXISTS idx_workflow_comments_created_by
ON workflow_comments(created_by);