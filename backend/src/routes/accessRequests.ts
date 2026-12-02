
import { Router, Response } from 'express'
import { pool } from '../db/pool'
import {
  requireAuth,
  AuthenticatedRequest,
} from '../middleware/auth'
import { requirePermission } from '../middleware/permission'

const router = Router()

type TargetType =
  | 'document'
  | 'file'
  | 'matter'
  | 'selected_records'
  | 'office_workflow'

const allowedActions = new Set([
  'view',
  'download',
  'view_workflow_history',
])

function fail(
  res: Response,
  status: number,
  error: string
) {
  return res.status(status).json({ error })
}

async function getTargetOffice(
  client: { query: typeof pool.query },
  targetType: TargetType,
  body: Record<string, any>
): Promise<string | null> {
  if (targetType === 'office_workflow') {
    const result = await client.query(
      `SELECT id FROM offices
       WHERE id = $1::uuid AND is_active = TRUE`,
      [body.targetOfficeId]
    )
    return result.rows[0]?.id ?? null
  }

  if (targetType === 'document') {
    const result = await client.query(
      `SELECT COALESCE(
          (
            SELECT wa.to_office_id
            FROM workflow_assignments wa
            WHERE wa.document_id = d.id
              AND wa.status = 'Received'
            ORDER BY wa.received_at DESC NULLS LAST,
                     wa.assigned_at DESC
            LIMIT 1
          ),
          mf.current_office_id,
          mf.initial_office_id
        ) AS office_id
       FROM documents d
       LEFT JOIN ministry_files mf ON mf.id = d.file_id
       WHERE d.id = $1::uuid`,
      [body.targetDocumentId]
    )
    return result.rows[0]?.office_id ?? null
  }

  if (targetType === 'file') {
    const result = await client.query(
      `SELECT COALESCE(current_office_id, initial_office_id) AS office_id
       FROM ministry_files
       WHERE id = $1::uuid`,
      [body.targetFileId]
    )
    return result.rows[0]?.office_id ?? null
  }

  if (targetType === 'matter') {
    const result = await client.query(
      `SELECT COALESCE(
          (
            SELECT wa.to_office_id
            FROM workflow_assignments wa
            WHERE wa.matter_id = m.id
              AND wa.status = 'Received'
            ORDER BY wa.received_at DESC NULLS LAST,
                     wa.assigned_at DESC
            LIMIT 1
          ),
          m.origin_office_id
        ) AS office_id
       FROM matters m
       WHERE m.id = $1::uuid`,
      [body.targetMatterId]
    )
    return result.rows[0]?.office_id ?? null
  }

  if (targetType === 'selected_records') {
    const records = body.selectedRecords
    if (!Array.isArray(records) || records.length === 0) {
      return null
    }

    const offices = new Set<string>()

    for (const record of records) {
      if (
        !record ||
        typeof record.id !== 'string' ||
        !['document', 'file', 'matter'].includes(record.type)
      ) {
        return null
      }

      const officeId = await getTargetOffice(client, record.type, {
        targetDocumentId: record.type === 'document' ? record.id : undefined,
        targetFileId: record.type === 'file' ? record.id : undefined,
        targetMatterId: record.type === 'matter' ? record.id : undefined,
      })

      if (!officeId) return null
      offices.add(officeId)
    }

    // A single approval must not silently authorize records
    // owned by multiple offices.
    return offices.size === 1 ? [...offices][0] : null
  }

  return null
}

async function getRequestTargetOffice(
  client: { query: typeof pool.query },
  request: any
): Promise<string | null> {
  const body: Record<string, any> = {
    targetDocumentId: request.target_document_id,
    targetFileId: request.target_file_id,
    targetMatterId: request.target_matter_id,
    targetOfficeId: request.target_office_id,
    selectedRecords: request.selected_records,
  }

  return getTargetOffice(client, request.target_type, body)
}

// Submit a request.
router.post(
  '/',
  requireAuth,
  requirePermission('request_record_access'),
  async (req: AuthenticatedRequest, res: Response) => {
    const user = req.user!
    const body = req.body ?? {}

    const targetType = body.targetType as TargetType
    const purpose =
      typeof body.purpose === 'string' ? body.purpose.trim() : ''

    const requestedActions = body.requestedActions ?? ['view']
    const startAt = body.startAt ? new Date(body.startAt) : new Date()
    const endAt = new Date(body.endAt)

    if (
      ![
        'document',
        'file',
        'matter',
        'selected_records',
        'office_workflow',
      ].includes(targetType)
    ) {
      return fail(res, 400, 'Invalid access-request target type.')
    }

    if (purpose.length < 5 || purpose.length > 2000) {
      return fail(res, 400, 'Provide a purpose between 5 and 2000 characters.')
    }

    if (
      !Array.isArray(requestedActions) ||
      requestedActions.length === 0 ||
      requestedActions.some(
        (action: unknown) =>
          typeof action !== 'string' || !allowedActions.has(action)
      )
    ) {
      return fail(res, 400, 'One or more requested actions are not allowed.')
    }

    if (
      Number.isNaN(startAt.getTime()) ||
      Number.isNaN(endAt.getTime()) ||
      endAt <= startAt ||
      endAt <= new Date()
    ) {
      return fail(res, 400, 'The requested expiry must be in the future.')
    }

    const client = await pool.connect()

    try {
      await client.query('BEGIN')

      const targetOfficeId = await getTargetOffice(
        client,
        targetType,
        body
      )

      if (!targetOfficeId) {
        await client.query('ROLLBACK')
        return fail(
          res,
          400,
          'The target record is missing, has no identifiable responsible office, or spans multiple offices.'
        )
      }

      if (targetOfficeId === user.officeId) {
        await client.query('ROLLBACK')
        return fail(
          res,
          400,
          'Your office already owns this scope; an access request is not appropriate.'
        )
      }

      const result = await client.query(
        `INSERT INTO record_access_requests (
          requester_user_id,
          requester_office_id,
          target_type,
          target_document_id,
          target_file_id,
          target_matter_id,
          target_office_id,
          selected_records,
          purpose,
          requested_actions,
          requested_start_at,
          requested_end_at
        )
        VALUES (
          $1, $2, $3, $4, $5, $6, $7,
          $8::jsonb, $9, $10::jsonb, $11, $12
        )
        RETURNING *`,
        [
          user.id,
          user.officeId,
          targetType,
          targetType === 'document' ? body.targetDocumentId : null,
          targetType === 'file' ? body.targetFileId : null,
          targetType === 'matter' ? body.targetMatterId : null,
          targetType === 'office_workflow' ? body.targetOfficeId : null,
          JSON.stringify(
            targetType === 'selected_records'
              ? body.selectedRecords
              : []
          ),
          purpose,
          JSON.stringify(requestedActions),
          startAt,
          endAt,
        ]
      )

      const request = result.rows[0]

      await client.query(
        `INSERT INTO record_access_audit (
          request_id, actor_user_id, actor_office_id, action, details
        )
        VALUES ($1, $2, $3, 'requested', $4::jsonb)`,
        [
          request.id,
          user.id,
          user.officeId,
          JSON.stringify({
            targetType,
            targetOfficeId,
            purpose,
            requestedActions,
            requestedStartAt: startAt.toISOString(),
            requestedEndAt: endAt.toISOString(),
          }),
        ]
      )

      await client.query('COMMIT')
      return res.status(201).json({ request })
    } catch (error: any) {
      await client.query('ROLLBACK')
      console.error('Create access request failed:', error)

      if (error.code === '22P02') {
        return fail(res, 400, 'One or more record IDs are invalid.')
      }

      return fail(res, 500, 'Could not create access request.')
    } finally {
      client.release()
    }
  }
)

// List requests submitted by this office or awaiting a decision
// from the office responsible for the target.
router.get(
  '/',
  requireAuth,
  requirePermission('request_record_access'),
  async (req: AuthenticatedRequest, res: Response) => {
    const user = req.user!

    try {
      const result = await pool.query(
        `SELECT r.*,
          requester.name AS requester_office_name,
          decider.name AS decision_office_name
         FROM record_access_requests r
         JOIN offices requester ON requester.id = r.requester_office_id
         LEFT JOIN offices decider ON decider.id = r.decided_by_office_id
         WHERE r.requester_office_id = $1
            OR (
              r.status = 'pending'
              AND (
                r.target_office_id = $1
                OR EXISTS (
                  SELECT 1 FROM documents d
                  LEFT JOIN ministry_files mf ON mf.id = d.file_id
                  WHERE d.id = r.target_document_id
                    AND COALESCE(
                      (
                        SELECT wa.to_office_id
                        FROM workflow_assignments wa
                        WHERE wa.document_id = d.id
                          AND wa.status = 'Received'
                        ORDER BY wa.received_at DESC NULLS LAST,
                                 wa.assigned_at DESC
                        LIMIT 1
                      ),
                      mf.current_office_id,
                      mf.initial_office_id
                    ) = $1
                )
                OR EXISTS (
                  SELECT 1 FROM ministry_files mf
                  WHERE mf.id = r.target_file_id
                    AND COALESCE(
                      mf.current_office_id, mf.initial_office_id
                    ) = $1
                )
                OR EXISTS (
                  SELECT 1 FROM matters m
                  WHERE m.id = r.target_matter_id
                    AND COALESCE(
                      (
                        SELECT wa.to_office_id
                        FROM workflow_assignments wa
                        WHERE wa.matter_id = m.id
                          AND wa.status = 'Received'
                        ORDER BY wa.received_at DESC NULLS LAST,
                                 wa.assigned_at DESC
                        LIMIT 1
                      ),
                      m.origin_office_id
                    ) = $1
                )
              )
            )
         ORDER BY r.created_at DESC
         LIMIT 200`,
        [user.officeId]
      )

      return res.json({ requests: result.rows })
    } catch (error) {
      console.error('List access requests failed:', error)
      return fail(res, 500, 'Could not list access requests.')
    }
  }
)

// Approve a pending request and create a time-limited grant.
router.post(
  '/:id/approve',
  requireAuth,
  requirePermission('approve_record_access'),
  async (req: AuthenticatedRequest, res: Response) => {
    const user = req.user!
    const client = await pool.connect()

    try {
      await client.query('BEGIN')

      const found = await client.query(
        `SELECT * FROM record_access_requests
         WHERE id = $1::uuid
         FOR UPDATE`,
        [req.params.id]
      )

      if (!found.rows.length) {
        await client.query('ROLLBACK')
        return fail(res, 404, 'Access request not found.')
      }

      const request = found.rows[0]

      if (request.status !== 'pending') {
        await client.query('ROLLBACK')
        return fail(res, 409, 'This request is no longer pending.')
      }

      if (request.requester_user_id === user.id) {
        await client.query('ROLLBACK')
        return fail(res, 403, 'You cannot approve your own request.')
      }

      const targetOfficeId = await getRequestTargetOffice(client, request)

      if (!targetOfficeId || targetOfficeId !== user.officeId) {
        await client.query('ROLLBACK')
        return fail(
          res,
          403,
          'Only an authorized officer in the responsible office may decide this request.'
        )
      }

      const actions = req.body?.approvedActions ?? request.requested_actions

      if (
        !Array.isArray(actions) ||
        actions.length === 0 ||
        actions.some(
          (action: unknown) =>
            typeof action !== 'string' ||
            !allowedActions.has(action) ||
            !request.requested_actions.includes(action)
        )
      ) {
        await client.query('ROLLBACK')
        return fail(
          res,
          400,
          'Approved actions must be a non-empty subset of the requested actions.'
        )
      }

      const startsAt = new Date(request.requested_start_at)
      const expiresAt = new Date(request.requested_end_at)

      if (expiresAt <= new Date()) {
        await client.query(
          `UPDATE record_access_requests
           SET status = 'expired', updated_at = NOW()
           WHERE id = $1`,
          [request.id]
        )

        await client.query(
          `INSERT INTO record_access_audit (
            request_id, actor_user_id, actor_office_id, action
          ) VALUES ($1, $2, $3, 'expired')`,
          [request.id, user.id, user.officeId]
        )

        await client.query('COMMIT')
        return fail(res, 409, 'The requested access period has expired.')
      }

      const grant = await client.query(
        `INSERT INTO record_access_grants (
          request_id, grantee_office_id, approved_actions,
          starts_at, expires_at, granted_by_user_id
        )
        VALUES ($1, $2, $3::jsonb, $4, $5, $6)
        RETURNING *`,
        [
          request.id,
          request.requester_office_id,
          JSON.stringify(actions),
          startsAt > new Date() ? startsAt : new Date(),
          expiresAt,
          user.id,
        ]
      )

      await client.query(
        `UPDATE record_access_requests
         SET status = 'approved',
             decided_by_user_id = $2,
             decided_by_office_id = $3,
             decision_note = $4,
             decided_at = NOW(),
             updated_at = NOW()
         WHERE id = $1`,
        [
          request.id,
          user.id,
          user.officeId,
          typeof req.body?.decisionNote === 'string'
            ? req.body.decisionNote.trim()
            : null,
        ]
      )

      await client.query(
        `INSERT INTO record_access_audit (
          request_id, grant_id, actor_user_id, actor_office_id,
          action, details
        )
        VALUES ($1, $2, $3, $4, 'approved', $5::jsonb)`,
        [
          request.id,
          grant.rows[0].id,
          user.id,
          user.officeId,
          JSON.stringify({ approvedActions: actions }),
        ]
      )

      await client.query('COMMIT')
      return res.json({
        message: 'Access request approved.',
        grant: grant.rows[0],
      })
    } catch (error: any) {
      await client.query('ROLLBACK')
      console.error('Approve access request failed:', error)

      if (error.code === '22P02') {
        return fail(res, 400, 'Invalid access request ID.')
      }

      return fail(res, 500, 'Could not approve access request.')
    } finally {
      client.release()
    }
  }
)

// Decline a pending request.
router.post(
  '/:id/decline',
  requireAuth,
  requirePermission('approve_record_access'),
  async (req: AuthenticatedRequest, res: Response) => {
    const user = req.user!
    const note =
      typeof req.body?.decisionNote === 'string'
        ? req.body.decisionNote.trim()
        : ''

    if (!note) {
      return fail(res, 400, 'A reason is required when declining a request.')
    }

    const client = await pool.connect()

    try {
      await client.query('BEGIN')

      const found = await client.query(
        `SELECT * FROM record_access_requests
         WHERE id = $1::uuid FOR UPDATE`,
        [req.params.id]
      )

      if (!found.rows.length) {
        await client.query('ROLLBACK')
        return fail(res, 404, 'Access request not found.')
      }

      const request = found.rows[0]

      if (request.status !== 'pending') {
        await client.query('ROLLBACK')
        return fail(res, 409, 'This request is no longer pending.')
      }

      const targetOfficeId = await getRequestTargetOffice(client, request)

      if (
        request.requester_user_id === user.id ||
        !targetOfficeId ||
        targetOfficeId !== user.officeId
      ) {
        await client.query('ROLLBACK')
        return fail(res, 403, 'You cannot decide this request.')
      }

      await client.query(
        `UPDATE record_access_requests
         SET status = 'declined',
             decided_by_user_id = $2,
             decided_by_office_id = $3,
             decision_note = $4,
             decided_at = NOW(),
             updated_at = NOW()
         WHERE id = $1`,
        [request.id, user.id, user.officeId, note]
      )

      await client.query(
        `INSERT INTO record_access_audit (
          request_id, actor_user_id, actor_office_id, action, details
        )
        VALUES ($1, $2, $3, 'declined', $4::jsonb)`,
        [request.id, user.id, user.officeId, JSON.stringify({ note })]
      )

      await client.query('COMMIT')
      return res.json({ message: 'Access request declined.' })
    } catch (error: any) {
      await client.query('ROLLBACK')
      console.error('Decline access request failed:', error)

      if (error.code === '22P02') {
        return fail(res, 400, 'Invalid access request ID.')
      }

      return fail(res, 500, 'Could not decline access request.')
    } finally {
      client.release()
    }
  }
)

// Revoke a grant before its scheduled expiry.
router.post(
  '/:id/revoke',
  requireAuth,
  requirePermission('revoke_record_access'),
  async (req: AuthenticatedRequest, res: Response) => {
    const user = req.user!
    const note =
      typeof req.body?.reason === 'string'
        ? req.body.reason.trim()
        : ''

    if (!note) {
      return fail(res, 400, 'A reason is required to revoke access.')
    }

    const client = await pool.connect()

    try {
      await client.query('BEGIN')

      const found = await client.query(
        `SELECT g.*, r.status AS request_status,
                r.id AS access_request_id,
                r.target_type, r.target_document_id,
                r.target_file_id, r.target_matter_id,
                r.target_office_id, r.selected_records
         FROM record_access_grants g
         JOIN record_access_requests r ON r.id = g.request_id
         WHERE r.id = $1::uuid
         FOR UPDATE OF g, r`,
        [req.params.id]
      )

      if (!found.rows.length) {
        await client.query('ROLLBACK')
        return fail(res, 404, 'Access grant not found.')
      }

      const grant = found.rows[0]
      const targetOfficeId = await getRequestTargetOffice(client, {
        ...grant,
        selected_records: grant.selected_records,
      })

      if (!targetOfficeId || targetOfficeId !== user.officeId) {
        await client.query('ROLLBACK')
        return fail(res, 403, 'Only the responsible office may revoke this grant.')
      }

      if (grant.revoked_at) {
        await client.query('ROLLBACK')
        return fail(res, 409, 'This grant has already been revoked.')
      }

      await client.query(
        `UPDATE record_access_grants
         SET revoked_by_user_id = $2,
             revoked_at = NOW(),
             revocation_note = $3
         WHERE id = $1`,
        [grant.id, user.id, note]
      )

      await client.query(
        `UPDATE record_access_requests
         SET status = 'revoked', updated_at = NOW()
         WHERE id = $1`,
        [grant.access_request_id]
      )

      await client.query(
        `INSERT INTO record_access_audit (
          request_id, grant_id, actor_user_id, actor_office_id,
          action, details
        )
        VALUES ($1, $2, $3, $4, 'revoked', $5::jsonb)`,
        [
          grant.access_request_id,
          grant.id,
          user.id,
          user.officeId,
          JSON.stringify({ reason: note }),
        ]
      )

      await client.query('COMMIT')
      return res.json({ message: 'Access grant revoked.' })
    } catch (error: any) {
      await client.query('ROLLBACK')
      console.error('Revoke access grant failed:', error)

      if (error.code === '22P02') {
        return fail(res, 400, 'Invalid access request ID.')
      }

      return fail(res, 500, 'Could not revoke access grant.')
    } finally {
      client.release()
    }
  }
)

// Access audit history for either participating office.
router.get(
  '/:id/audit',
  requireAuth,
  requirePermission('view_record_access_audit'),
  async (req: AuthenticatedRequest, res: Response) => {
    const user = req.user!

    try {
      const accessRequest = await pool.query(
        `SELECT r.* FROM record_access_requests r
         WHERE r.id = $1::uuid
           AND (
             r.requester_office_id = $2
             OR r.target_office_id = $2
             OR EXISTS (
               SELECT 1 FROM documents d
               LEFT JOIN ministry_files mf ON mf.id = d.file_id
               WHERE d.id = r.target_document_id
                 AND COALESCE(
                   (
                     SELECT wa.to_office_id
                     FROM workflow_assignments wa
                     WHERE wa.document_id = d.id
                       AND wa.status = 'Received'
                     ORDER BY wa.received_at DESC NULLS LAST,
                              wa.assigned_at DESC
                     LIMIT 1
                   ),
                   mf.current_office_id,
                   mf.initial_office_id
                 ) = $2
             )
             OR EXISTS (
               SELECT 1 FROM ministry_files mf
               WHERE mf.id = r.target_file_id
                 AND COALESCE(
                   mf.current_office_id, mf.initial_office_id
                 ) = $2
             )
             OR EXISTS (
               SELECT 1 FROM matters m
               WHERE m.id = r.target_matter_id
                 AND COALESCE(
                   (
                     SELECT wa.to_office_id
                     FROM workflow_assignments wa
                     WHERE wa.matter_id = m.id
                       AND wa.status = 'Received'
                     ORDER BY wa.received_at DESC NULLS LAST,
                              wa.assigned_at DESC
                     LIMIT 1
                   ),
                   m.origin_office_id
                 ) = $2
             )
           )
         LIMIT 1`,
        [req.params.id, user.officeId]
      )

      if (!accessRequest.rows.length) {
        return fail(res, 404, 'Access request not found.')
      }

      const result = await pool.query(
        `SELECT * FROM record_access_audit
         WHERE request_id = $1
         ORDER BY occurred_at ASC`,
        [req.params.id]
      )

      return res.json({ audit: result.rows })
    } catch (error: any) {
      console.error('Access audit retrieval failed:', error)

      if (error.code === '22P02') {
        return fail(res, 400, 'Invalid access request ID.')
      }

      return fail(res, 500, 'Could not retrieve access audit.')
    }
  }
)

export default router
