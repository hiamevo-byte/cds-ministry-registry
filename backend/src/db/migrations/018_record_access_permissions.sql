
-- 018_record_access_permissions.sql
-- Dedicated permissions for temporary record access.
-- Record-level and office-level scope must still be enforced by the API.

INSERT INTO permissions (name, description, is_active)
VALUES
  (
    'request_record_access',
    'Request time-limited access to ministry records or office workflow.',
    TRUE
  ),
  (
    'approve_record_access',
    'Approve or decline record access requests within authorized office scope.',
    TRUE
  ),
  (
    'revoke_record_access',
    'Revoke record access grants within authorized office scope.',
    TRUE
  ),
  (
    'view_record_access_audit',
    'View the audit history of record access requests and grants.',
    TRUE
  )
ON CONFLICT (name) DO NOTHING;

-- Requesting access requires an existing file-view capability.
INSERT INTO role_permissions (role_id, permission_id)
SELECT DISTINCT rp.role_id, p_new.id
FROM role_permissions rp
JOIN permissions p_existing
  ON p_existing.id = rp.permission_id
JOIN permissions p_new
  ON p_new.name = 'request_record_access'
WHERE p_existing.name = 'view_files'
ON CONFLICT DO NOTHING;

-- Approval and revocation are available only to roles that already
-- have workflow-routing authority. The API must additionally enforce
-- the responsible office and prohibit self-approval.
INSERT INTO role_permissions (role_id, permission_id)
SELECT DISTINCT rp.role_id, p_new.id
FROM role_permissions rp
JOIN permissions p_existing
  ON p_existing.id = rp.permission_id
JOIN permissions p_new
  ON p_new.name IN (
    'approve_record_access',
    'revoke_record_access'
  )
WHERE p_existing.name = 'route_document'
ON CONFLICT DO NOTHING;

-- Audit access follows existing workflow-history visibility.
INSERT INTO role_permissions (role_id, permission_id)
SELECT DISTINCT rp.role_id, p_new.id
FROM role_permissions rp
JOIN permissions p_existing
  ON p_existing.id = rp.permission_id
JOIN permissions p_new
  ON p_new.name = 'view_record_access_audit'
WHERE p_existing.name = 'view_workflow_history'
ON CONFLICT DO NOTHING;
