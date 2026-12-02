import express from 'express'
import cors from 'cors'
import { pool } from './db/pool'
import registryRouter from './routes/registry'
import authRouter from './routes/auth'
import usersRouter from './routes/users'
import {
  requireAuth,
  AuthenticatedRequest,
} from './middleware/auth'
import {
  requirePermission,
} from './middleware/permission'
import accessRequestsRouter from './routes/accessRequests'

const app = express()
const port = 4000

app.use(cors())
app.use(express.json())

app.use('/api/registry', registryRouter)
app.use('/api/auth', authRouter)
app.use('/api/users', usersRouter)
app.use('/api/access-requests', accessRequestsRouter)

app.get('/api/health', async (_req, res) => {
  try {
    const result = await pool.query('SELECT NOW() AS current_time')

    res.json({
      status: 'ok',
      database: 'connected',
      time: result.rows[0].current_time,
    })
  } catch (error) {
    console.error('Database connection failed:', error)

    res.status(500).json({
      status: 'error',
      database: 'disconnected',
    })
  }
})

app.get(
  '/api/auth/me',
  requireAuth,
  (req: AuthenticatedRequest, res) => {
    res.json({
      user: req.user,
    })
  }
)

app.get(
  '/api/auth/test-register-mail',
  requireAuth,
  requirePermission('register_mail'),
  (_req, res) => {
    res.json({
      authorized: true,
      permission: 'register_mail',
    })
  }
)

app.listen(port, () => {
  console.log(`CDS backend running on http://localhost:${port}`)
})