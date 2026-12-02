-- Account administration for authorized ministry officers.
-- Separate from system-wide role and permission management.

INSERT INTO permissions (name, description, is_active)
VALUES (
  'manage_office_users',
  'Manage authorized ministry user accounts within permitted administrative boundaries.',
  TRUE
)
ON CONFLICT (name) DO NOTHING;

-- Separate audit history for user-account administration.
-- Do not mix account-management events with document workflow history.
CREATE TABLE IF NOT EXISTS user_account_audit (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  actor_user_id UUID NOT NULL REFERENCES users(id),
  actor_office_id UUID REFERENCES offices(id),
  actor_role_id UUID REFERENCES roles(id),
  target_user_id UUID REFERENCES users(id),
  action TEXT NOT NULL,
  details JSONB NOT NULL DEFAULT '{}'::jsonb,
  occurred_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_user_account_audit_occurred_at
  ON user_account_audit (occurred_at DESC);

CREATE INDEX IF NOT EXISTS idx_user_account_audit_target_user
  ON user_account_audit (target_user_id);
