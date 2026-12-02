import express from 'express'
import { pool } from '../db/pool'
import {
  verifyPassword,
} from '../utils/password'
import {
  generateSessionToken,
  hashSessionToken,
} from '../utils/session'

const router = express.Router()

router.post('/login', async (req, res) => {
  try {
    const { username, password } = req.body

    if (
      typeof username !== 'string' ||
      typeof password !== 'string' ||
      !username.trim() ||
      !password
    ) {
      return res.status(400).json({
        error: 'Username and password are required.',
      })
    }

    const result = await pool.query(
      `
      SELECT
        u.id,
        u.full_name,
        u.username,
        u.password_hash,
        u.office_id,
        u.role_id,
        o.name AS office_name,
        r.name AS role_name
      FROM users u
      INNER JOIN offices o
        ON o.id = u.office_id
      INNER JOIN roles r
        ON r.id = u.role_id
      WHERE u.username = $1
        AND u.is_active = TRUE
        AND o.is_active = TRUE
        AND r.is_active = TRUE
      LIMIT 1
      `,
      [username.trim()]
    )

    if (result.rows.length === 0) {
      return res.status(401).json({
        error: 'Invalid username or password.',
      })
    }

    const user = result.rows[0]

    if (!user.password_hash) {
      return res.status(401).json({
        error: 'Invalid username or password.',
      })
    }

    const passwordValid = await verifyPassword(
      password,
      user.password_hash
    )

    if (!passwordValid) {
      return res.status(401).json({
        error: 'Invalid username or password.',
      })
    }

    const sessionToken = generateSessionToken()
    const tokenHash = hashSessionToken(sessionToken)

    const expiresAt = new Date(
      Date.now() + 8 * 60 * 60 * 1000
    )

    await pool.query(
      `
      INSERT INTO sessions (
        user_id,
        token_hash,
        expires_at
      )
      VALUES ($1, $2, $3)
      `,
      [
        user.id,
        tokenHash,
        expiresAt,
      ]
    )

    await pool.query(
      `
      UPDATE users
      SET last_login_at = NOW()
      WHERE id = $1
      `,
      [user.id]
    )

    return res.json({
      sessionToken,
      user: {
        id: user.id,
        fullName: user.full_name,
        username: user.username,
        officeId: user.office_id,
        officeName: user.office_name,
        roleId: user.role_id,
        roleName: user.role_name,
      },
      expiresAt,
    })
  } catch (error) {
    console.error('Login failed:', error)

    return res.status(500).json({
      error: 'Login failed.',
    })
  }
})

export default router