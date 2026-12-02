
import { pool } from '../db/pool'
import type { AuthenticatedUser } from '../middleware/auth'

/**
 * Checks whether a user may access an individual document.
 *
 * Current policy:
 * - The Permanent Secretary's Office has temporary access to legacy
 *   records for review and reconciliation.
 * - Other offices need explicit document-level workflow authorization.
 * - Ministry File office labels and file association alone do not grant
 *   document access.
 * - A pending transfer does not count as a completed receipt.
 */
export async function canAccessDocument(
  user: AuthenticatedUser,
  documentId: string
): Promise<boolean> {
  const result = await pool.query(
    `
    SELECT EXISTS (
      SELECT 1
      FROM documents d
      WHERE d.id = $1::uuid
        AND (
          -- Temporary legacy-record review access.
          $2::uuid = (
            SELECT o.id
            FROM offices o
            WHERE LOWER(o.name) = LOWER('Office of the Permanent Secretary')
              AND o.is_active = TRUE
            LIMIT 1
          )

          OR

          -- Explicit document-level workflow authorization.
          EXISTS (
            SELECT 1
            FROM workflow_assignments wa
            WHERE wa.document_id = d.id
              AND wa.to_office_id = $2::uuid
              AND wa.status = 'Received'
          )
        )
    ) AS allowed
    `,
    [documentId, user.officeId]
  )

  return result.rows[0]?.allowed === true
}
