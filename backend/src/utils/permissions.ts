import { pool } from '../db/pool'

export async function hasPermission(
  roleId: string,
  permissionName: string
): Promise<boolean> {
  const result = await pool.query(
    `
    SELECT 1
    FROM role_permissions rp
    INNER JOIN permissions p
      ON p.id = rp.permission_id
    INNER JOIN roles r
      ON r.id = rp.role_id
    WHERE rp.role_id = $1
      AND p.name = $2
      AND p.is_active = TRUE
      AND r.is_active = TRUE
    LIMIT 1
    `,
    [roleId, permissionName]
  )

  return result.rows.length > 0
}