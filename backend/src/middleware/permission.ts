import { Response, NextFunction } from 'express'
import {
  AuthenticatedRequest,
} from './auth'
import { pool } from '../db/pool'

export function requirePermission(
  permissionName: string
) {
  return async (
    req: AuthenticatedRequest,
    res: Response,
    next: NextFunction
  ) => {
    try {
      if (!req.user) {
        return res.status(401).json({
          error: 'Authentication required.',
        })
      }

      const result = await pool.query(
        `
        SELECT 1
        FROM role_permissions rp
        INNER JOIN roles r
          ON r.id = rp.role_id
        INNER JOIN permissions p
          ON p.id = rp.permission_id
        WHERE r.id = $1
          AND r.is_active = TRUE
          AND p.name = $2
          AND p.is_active = TRUE
        LIMIT 1
        `,
        [
          req.user.roleId,
          permissionName,
        ]
      )

      if (result.rows.length === 0) {
        return res.status(403).json({
          error: 'You do not have permission to perform this action.',
        })
      }

      return next()
    } catch (error) {
      console.error(
        'Permission check failed:',
        error
      )

      return res.status(500).json({
        error: 'Permission check failed.',
      })
    }
  }
}