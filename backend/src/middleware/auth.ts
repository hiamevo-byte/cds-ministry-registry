import { NextFunction, Request, Response } from 'express'
import { pool } from '../db/pool'
import { hashSessionToken } from '../utils/session'

export interface AuthenticatedUser {
  id: string
  fullName: string
  username: string
  officeId: string
  officeName: string
  roleId: string
  roleName: string
}

export interface AuthenticatedRequest
  extends Request {
  user?: AuthenticatedUser
}

export async function requireAuth(
  req: AuthenticatedRequest,
  res: Response,
  next: NextFunction
) {
  try {
    const authorization =
      req.headers.authorization

    if (
      !authorization ||
      !authorization.startsWith('Bearer ')
    ) {
      return res.status(401).json({
        error: 'Authentication required.',
      })
    }

    const sessionToken =
      authorization.slice(7).trim()

    if (!sessionToken) {
      return res.status(401).json({
        error: 'Authentication required.',
      })
    }

    const tokenHash =
      hashSessionToken(sessionToken)

    const result = await pool.query(
      `
      SELECT
        s.id AS session_id,
        u.id,
        u.full_name,
        u.username,
        u.office_id,
        u.role_id,
        o.name AS office_name,
        r.name AS role_name
      FROM sessions s
      INNER JOIN users u
        ON u.id = s.user_id
      INNER JOIN offices o
        ON o.id = u.office_id
      INNER JOIN roles r
        ON r.id = u.role_id
      WHERE s.token_hash = $1
        AND s.expires_at > NOW()
        AND u.is_active = TRUE
        AND o.is_active = TRUE
        AND r.is_active = TRUE
      LIMIT 1
      `,
      [tokenHash]
    )

    if (result.rows.length === 0) {
      return res.status(401).json({
        error: 'Invalid or expired session.',
      })
    }

    const session = result.rows[0]

    await pool.query(
      `
      UPDATE sessions
      SET last_used_at = NOW()
      WHERE id = $1
      `,
      [session.session_id]
    )

    req.user = {
      id: session.id,
      fullName: session.full_name,
      username: session.username,
      officeId: session.office_id,
      officeName: session.office_name,
      roleId: session.role_id,
      roleName: session.role_name,
    }

    return next()
  } catch (error) {
    console.error(
      'Authentication middleware failed:',
      error
    )

    return res.status(500).json({
      error: 'Authentication check failed.',
    })
  }
}