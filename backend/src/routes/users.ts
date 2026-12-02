
import { Router } from 'express'
import { pool } from '../db/pool'
import {
  requireAuth,
  AuthenticatedRequest,
} from '../middleware/auth'
import { requirePermission } from '../middleware/permission'
import { hashPassword } from '../utils/password'

const router = Router()

const accountAdminPermission = 'manage_office_users'

const assignableRoleNames = new Set([
  "Permanent Secretary's Office Officer",
  "Commissioner's Office Officer",
  'Department Officer',
  'Director',
  'Finance Officer',
  'Information Officer',
  'Secretary',
  'Auditor',
  'Viewer',
])

router.get(
  '/',
  requireAuth,
  requirePermission(accountAdminPermission),
  async (_req, res) => {
    try {
      const result = await pool.query(`
        SELECT
          u.id,
          u.full_name,
          u.username,
          u.email,
          u.is_active,
          u.created_at,
          u.last_login_at,
          u.office_id,
          o.name AS office_name,
          u.role_id,
          r.name AS role_name
        FROM users u
        INNER JOIN offices o ON o.id = u.office_id
        INNER JOIN roles r ON r.id = u.role_id
        ORDER BY o.name, u.full_name
      `)

      return res.json({ users: result.rows })
    } catch (error) {
      console.error('Failed to list users:', error)

      return res.status(500).json({
        error: 'Failed to retrieve user accounts.',
      })
    }
  }
)

router.post(
  '/',
  requireAuth,
  requirePermission(accountAdminPermission),
  async (req: AuthenticatedRequest, res) => {
    const {
      fullName,
      username,
      email,
      password,
      officeId,
      roleId,
    } = req.body ?? {}

    if (
      typeof fullName !== 'string' ||
      !fullName.trim() ||
      typeof username !== 'string' ||
      !/^[a-zA-Z0-9._-]{3,50}$/.test(username) ||
      typeof password !== 'string' ||
      password.length < 12 ||
      typeof officeId !== 'string' ||
      typeof roleId !== 'string'
    ) {
      return res.status(400).json({
        error:
          'Provide a full name, a valid username, a password of at least 12 characters, an office ID, and a role ID.',
      })
    }

    if (
      email !== undefined &&
      email !== null &&
      (typeof email !== 'string' ||
        !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))
    ) {
      return res.status(400).json({
        error: 'Provide a valid email address or leave it empty.',
      })
    }

    const normalizedEmail =
      typeof email === 'string' && email.trim()
        ? email.trim().toLowerCase()
        : null

    const normalizedUsername = username.trim()
    const normalizedFullName = fullName.trim()

    const client = await pool.connect()
    let transactionStarted = false

    try {
      await client.query('BEGIN')
      transactionStarted = true

      const roleResult = await client.query(
        `
        SELECT id, name
        FROM roles
        WHERE id = $1
          AND is_active = TRUE
        FOR SHARE
        `,
        [roleId]
      )

      if (roleResult.rows.length === 0) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(400).json({
          error: 'The selected role does not exist or is inactive.',
        })
      }

      if (!assignableRoleNames.has(roleResult.rows[0].name)) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(403).json({
            error: 'You are not authorized to assign this role.',
        })
        }

      const officeResult = await client.query(
        `
        SELECT id
        FROM offices
        WHERE id = $1
          AND is_active = TRUE
        FOR SHARE
        `,
        [officeId]
      )

      if (officeResult.rows.length === 0) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(400).json({
          error: 'The selected office does not exist or is inactive.',
        })
      }

      const passwordHash = await hashPassword(password)

      const userResult = await client.query(
        `
        INSERT INTO users (
          full_name,
          username,
          email,
          password_hash,
          office_id,
          role_id
        )
        VALUES ($1, $2, $3, $4, $5, $6)
        RETURNING
          id,
          full_name,
          username,
          email,
          is_active,
          created_at,
          office_id,
          role_id
        `,
        [
          normalizedFullName,
          normalizedUsername,
          normalizedEmail,
          passwordHash,
          officeId,
          roleId,
        ]
      )

      const createdUser = userResult.rows[0]

      await client.query(
        `
        INSERT INTO user_account_audit (
          actor_user_id,
          actor_office_id,
          actor_role_id,
          target_user_id,
          action,
          details
        )
        VALUES ($1, $2, $3, $4, $5, $6::jsonb)
        `,
        [
          req.user!.id,
          req.user!.officeId,
          req.user!.roleId,
          createdUser.id,
          'user_created',
          JSON.stringify({
            username: createdUser.username,
            officeId: createdUser.office_id,
            roleId: createdUser.role_id,
          }),
        ]
      )

      await client.query('COMMIT')
      transactionStarted = false

      return res.status(201).json({
        message: 'User account created successfully.',
        user: createdUser,
      })
    } catch (error) {
      if (transactionStarted) {
        await client.query('ROLLBACK')
      }

      const dbError = error as {
        code?: string
        constraint?: string
      }

      if (
        dbError.code === '23505' &&
        dbError.constraint === 'users_username_key'
      ) {
        return res.status(409).json({
          error: 'That username is already in use.',
        })
      }

      if (
        dbError.code === '23505' &&
        dbError.constraint === 'users_email_key'
      ) {
        return res.status(409).json({
          error: 'That email address is already in use.',
        })
      }

      console.error('Failed to create user account:', error)

      return res.status(500).json({
        error: 'Failed to create user account.',
      })
    } finally {
      client.release()
    }
  }
)

router.get(
  '/options',
  requireAuth,
  requirePermission(accountAdminPermission),
  async (_req, res) => {
    try {
      const [officesResult, rolesResult] = await Promise.all([
        pool.query(`
          SELECT id, name, office_type
          FROM offices
          WHERE is_active = TRUE
          ORDER BY name
        `),
        pool.query(
          `
          SELECT id, name
          FROM roles
          WHERE is_active = TRUE
            AND name = ANY($1::text[])
          ORDER BY name
          `,
          [[...assignableRoleNames]]
        ),
      ])

      return res.json({
        offices: officesResult.rows,
        roles: rolesResult.rows,
      })
    } catch (error) {
      console.error('Failed to load user account options:', error)

      return res.status(500).json({
        error: 'Failed to retrieve user account options.',
      })
    }
  }
)


export default router
