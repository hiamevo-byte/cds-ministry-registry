ALTER TABLE workflow_events
ADD COLUMN matter_id UUID;

ALTER TABLE workflow_events
ADD CONSTRAINT fk_workflow_events_matter
FOREIGN KEY (matter_id)
REFERENCES matters(id);

CREATE INDEX IF NOT EXISTS idx_workflow_events_matter_id
ON workflow_events(matter_id);