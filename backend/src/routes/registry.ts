import { Router } from 'express'
import { randomUUID, createHash } from 'crypto'
import { pool } from '../db/pool'
import { documentUpload } from '../config/upload'
import fs from 'fs'
import path from 'path'
import {
  requireAuth,
  AuthenticatedRequest,
} from '../middleware/auth'
import {
  requirePermission,
} from '../middleware/permission'
import { hasPermission } from '../utils/permissions'
import { documentStoragePath } from '../config/storage'


const router = Router()

router.get(
  '/files',
  requireAuth,
  requirePermission('view_files'),
  async (req: AuthenticatedRequest, res) => {
    try {
      const result = await pool.query(
        `
        SELECT
          mf.id,
          mf.file_reference,
          mf.file_name,
          mf.subject,
          mf.initial_office,
          mf.initial_unit,
          mf.current_office,
          mf.current_unit,
          mf.current_assignee,
          mf.created_at,
          mf.updated_at,
          COUNT(d.id)::int AS document_count
        FROM ministry_files mf
        LEFT JOIN documents d
          ON d.file_id = mf.id
        WHERE
          mf.current_office_id = $1
          OR EXISTS (
            SELECT 1
            FROM record_access_grants g
            JOIN record_access_requests r
              ON r.id = g.request_id
            WHERE
              g.grantee_office_id = $1
              AND g.revoked_at IS NULL
              AND g.starts_at <= NOW()
              AND g.expires_at > NOW()
              AND r.status = 'approved'
              AND g.approved_actions @> '["view"]'::jsonb
              AND (
                (
                  r.target_type = 'file'
                  AND r.target_file_id = mf.id
                )
                OR (
                  r.target_type = 'matter'
                  AND r.target_matter_id = mf.matter_id
                  AND mf.matter_id IS NOT NULL
                )
                OR (
                  r.target_type = 'selected_records'
                  AND EXISTS (
                    SELECT 1
                    FROM jsonb_array_elements(
                      r.selected_records
                    ) AS sr
                    WHERE
                      sr->>'type' = 'file'
                      AND sr->>'id' = mf.id::text
                  )
                )
              )
          )
        GROUP BY mf.id
        ORDER BY mf.created_at DESC
        `,
        [req.user!.officeId]
      )

      return res.json(result.rows)
    } catch (error) {
      console.error('Failed to load Ministry files:', error)

      return res.status(500).json({
        error: 'Failed to load Ministry files.',
      })
    }
  })

router.get(
  '/documents',
  requireAuth,
  requirePermission('view_documents'),
  async (req: AuthenticatedRequest, res) => {
    try {
      const result = await pool.query(
        `
        SELECT
          d.id,
          d.document_id,
          d.file_id,
          d.file_name,
          d.document_type,
          d.subject,
          d.sender_reference,
          d.received_date,
          d.created_at,
          d.verified_at,
          d.verified,
          d.storage_key,
          d.storage_name,
          d.mime_type,
          d.file_size,
          o.name AS organization_name,
          mf.file_reference,
          mf.file_name AS ministry_file_name
        FROM documents d
        LEFT JOIN organizations o
          ON o.id = d.organization_id
        INNER JOIN ministry_files mf
          ON mf.id = d.file_id
        WHERE
          mf.current_office_id = $1
          OR EXISTS (
            SELECT 1
            FROM record_access_grants g
            JOIN record_access_requests r
              ON r.id = g.request_id
            WHERE
              g.grantee_office_id = $1
              AND g.revoked_at IS NULL
              AND g.starts_at <= NOW()
              AND g.expires_at > NOW()
              AND r.status = 'approved'
              AND g.approved_actions @> '["view"]'::jsonb
              AND (
                (r.target_type = 'document'
                  AND r.target_document_id = d.id)
                OR (r.target_type = 'file'
                  AND r.target_file_id = mf.id)
                OR (r.target_type = 'matter'
                  AND r.target_matter_id = d.matter_id
                  AND d.matter_id IS NOT NULL)
                OR (
                  r.target_type = 'selected_records'
                  AND EXISTS (
                    SELECT 1
                    FROM jsonb_array_elements(
                      r.selected_records
                    ) AS sr
                    WHERE
                      (sr->>'type' = 'document'
                        AND sr->>'id' = d.id::text)
                      OR (sr->>'type' = 'file'
                        AND sr->>'id' = mf.id::text)
                      OR (sr->>'type' = 'matter'
                        AND d.matter_id IS NOT NULL
                        AND sr->>'id' = d.matter_id::text)
                  )
                )
              )
          )
        ORDER BY d.created_at DESC
        `,
        [req.user!.officeId]
      )

      return res.json(result.rows)
    } catch (error) {
      console.error('Failed to load Ministry documents:', error)

      return res.status(500).json({
        error: 'Failed to load Ministry documents.',
      })
    }
  })

router.post(
  '/documents/:documentId/route',
  requireAuth,
  requirePermission('route_document'),
  async (req: AuthenticatedRequest, res) => {
    const { documentId } = req.params
    const { destinationOfficeId, destinationAssigneeId, note } =
      req.body

    if (
      typeof destinationOfficeId !== 'string' ||
      !destinationOfficeId.trim()
    ) {
      return res.status(400).json({
        error: 'Destination office is required.',
      })
    }

    if (
      destinationAssigneeId !== undefined &&
      destinationAssigneeId !== null &&
      (
        typeof destinationAssigneeId !== 'string' ||
        !destinationAssigneeId.trim()
      )
    ) {
      return res.status(400).json({
        error: 'Destination assignee must be a valid user ID.',
      })
    }

    if (
      note !== undefined &&
      note !== null &&
      typeof note !== 'string'
    ) {
      return res.status(400).json({
        error: 'Routing note must be text.',
      })
    }

    const client = await pool.connect()
    let transactionStarted = false

    try {
      await client.query('BEGIN')
      transactionStarted = true

      // Lock the document while its routing state is checked.
      const documentResult = await client.query(
        `
        SELECT
          d.id,
          d.document_id,
          d.file_id,
          d.matter_id,
          d.verified,
          mf.current_office,
          mf.current_office_id
        FROM documents d
        LEFT JOIN ministry_files mf
          ON mf.id = d.file_id
        WHERE d.document_id = $1
        FOR UPDATE OF d
        `,
        [documentId]
      )

      if (documentResult.rows.length === 0) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(404).json({
          error: 'Document not found.',
        })
      }

      const document = documentResult.rows[0]

      if (!document.verified) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(409).json({
          error: 'Document must be verified before routing.',
        })
      }

      // Do not create another assignment while receipt is pending.
      const pendingResult = await client.query(
        `
        SELECT id
        FROM workflow_assignments
        WHERE document_id = $1
          AND status = 'Awaiting Receipt'
        LIMIT 1
        `,
        [document.id]
      )

      if (pendingResult.rows.length > 0) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(409).json({
          error: 'Document is already awaiting receipt.',
        })
      }

      // Resolve the document's current office from its latest
      // completed assignment, or from its Ministry File when
      // no previous assignment exists.
      const assignmentResult = await client.query(
        `
        SELECT
          wa.to_office_id,
          wa.status
        FROM workflow_assignments wa
        WHERE wa.document_id = $1
        ORDER BY wa.assigned_at DESC, wa.id DESC
        LIMIT 1
        `,
        [document.id]
      )

      let sourceOfficeId: string | null = null

      if (assignmentResult.rows.length > 0) {
        const latestAssignment = assignmentResult.rows[0]

        if (latestAssignment.status !== 'Received') {
          await client.query('ROLLBACK')
          transactionStarted = false

          return res.status(409).json({
            error:
              'The document has no completed receipt for its latest routing.',
          })
        }

        sourceOfficeId = latestAssignment.to_office_id
      } else {
        sourceOfficeId = document.current_office_id
      }

      // Resolve only known legacy labels. Unknown labels are not guessed.
      if (!sourceOfficeId && document.current_office) {
        const legacyOffice = String(
          document.current_office
        ).trim().toLowerCase()

        const legacyAliases: Record<string, string> = {
          registry: 'Registry',
          commissioner: 'Office of the Honourable Commissioner',
          'permanent-secretary':
            'Office of the Permanent Secretary',
        }

        const officeName =
          legacyAliases[legacyOffice] ?? null

        if (officeName) {
          const legacyOfficeResult = await client.query(
            `
            SELECT id
            FROM offices
            WHERE LOWER(name) = LOWER($1)
              AND is_active = TRUE
            LIMIT 1
            `,
            [officeName]
          )

          if (legacyOfficeResult.rows.length > 0) {
            sourceOfficeId = legacyOfficeResult.rows[0].id
          }
        }
      }

      if (!sourceOfficeId) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(409).json({
          error:
            'The document current office cannot be resolved. Resolve its office location before routing.',
        })
      }

      if (sourceOfficeId !== req.user!.officeId) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(403).json({
          error:
            'You can route this document only from your own office.',
        })
      }

      const sourceOfficeResult = await client.query(
        `
        SELECT id, name
        FROM offices
        WHERE id = $1
          AND is_active = TRUE
        LIMIT 1
        `,
        [sourceOfficeId]
      )

      if (sourceOfficeResult.rows.length === 0) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(409).json({
          error: 'The current office is inactive or unavailable.',
        })
      }

      const destinationResult = await client.query(
        `
        SELECT id, name
        FROM offices
        WHERE id = $1
          AND is_active = TRUE
        LIMIT 1
        `,
        [destinationOfficeId.trim()]
      )

      if (destinationResult.rows.length === 0) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(400).json({
          error: 'Destination office not found or inactive.',
        })
      }

      const sourceOffice = sourceOfficeResult.rows[0]
      const destinationOffice = destinationResult.rows[0]

      if (sourceOffice.id === destinationOffice.id) {
        await client.query('ROLLBACK')
        transactionStarted = false

        return res.status(400).json({
          error: 'Destination must differ from the current office.',
        })
      }

      let resolvedAssigneeId: string | null = null

      if (destinationAssigneeId) {
        const assigneeResult = await client.query(
          `
          SELECT id
          FROM users
          WHERE id = $1
            AND office_id = $2
            AND is_active = TRUE
          LIMIT 1
          `,
          [
            destinationAssigneeId.trim(),
            destinationOffice.id,
          ]
        )

        if (assigneeResult.rows.length === 0) {
          await client.query('ROLLBACK')
          transactionStarted = false

          return res.status(400).json({
            error:
              'Destination assignee is not an active user in the destination office.',
          })
        }

        resolvedAssigneeId = assigneeResult.rows[0].id
      }

      const assignmentId = randomUUID()
      const routedAt = new Date()
      const routingNote =
        typeof note === 'string' && note.trim()
          ? note.trim()
          : null

      await client.query(
        `
        INSERT INTO workflow_assignments (
          id,
          matter_id,
          file_id,
          document_id,
          from_office_id,
          to_office_id,
          from_assignee_id,
          to_assignee_id,
          status,
          assigned_by,
          assigned_at,
          note
        )
        VALUES (
          $1, $2, $3, $4, $5, $6, $7, $8,
          'Awaiting Receipt', $7, $9, $10
        )
        `,
        [
          assignmentId,
          document.matter_id,
          document.file_id,
          document.id,
          sourceOffice.id,
          destinationOffice.id,
          req.user!.id,
          resolvedAssigneeId,
          routedAt,
          routingNote,
        ]
      )

      await client.query(
        `
        INSERT INTO workflow_events (
          id,
          matter_id,
          file_id,
          document_id,
          action,
          from_office,
          from_unit,
          to_office,
          to_unit,
          performed_by,
          occurred_at,
          note
        )
        VALUES (
          $1, $2, $3, $4, 'Forward',
          $5, NULL, $6, NULL, $7, $8, $9
        )
        `,
        [
          randomUUID(),
          document.matter_id,
          document.file_id,
          document.id,
          sourceOffice.name,
          destinationOffice.name,
          req.user!.id,
          routedAt,
          routingNote,
        ]
      )

      await client.query('COMMIT')
      transactionStarted = false

      return res.status(201).json({
        message: 'Document routed successfully; receipt is pending.',
        assignment: {
          id: assignmentId,
          documentId: document.document_id,
          fromOffice: sourceOffice.name,
          toOffice: destinationOffice.name,
          toAssigneeId: resolvedAssigneeId,
          status: 'Awaiting Receipt',
          assignedAt: routedAt,
          note: routingNote,
        },
      })
    } catch (error) {
      if (transactionStarted) {
        await client.query('ROLLBACK')
      }

      console.error('Document routing failed:', error)

      return res.status(500).json({
        error: 'Failed to route document.',
      })
    } finally {
      client.release()
    }
  }
)

router.post(
  '/documents/:documentId/verify',
  requireAuth,
  requirePermission('verify_document'),
  async (req: AuthenticatedRequest, res) => {
    const { documentId } = req.params

    const client = await pool.connect()

    try {
      await client.query('BEGIN')

      const existingDocument = await client.query(
        `
        SELECT
          id,
          document_id,
          file_id,
          matter_id,
          verified,
          verified_at,
          verified_by
        FROM documents
        WHERE document_id = $1
        LIMIT 1
        `,
        [documentId]
      )

      if (existingDocument.rows.length === 0) {
        await client.query('ROLLBACK')

        return res.status(404).json({
          error: 'Document not found.',
        })
      }

      const document = existingDocument.rows[0]

      if (document.verified) {
        await client.query('ROLLBACK')

        return res.status(409).json({
          error: 'Document has already been verified.',
          document: {
            documentId: document.document_id,
            verified: document.verified,
            verifiedAt: document.verified_at,
            verifiedBy: document.verified_by,
          },
        })
      }

      const verifiedAt = new Date()

      const updateResult = await client.query(
        `
        UPDATE documents
        SET
          verified = TRUE,
          verified_at = $1,
          verified_by = $2
        WHERE document_id = $3
        RETURNING
          id,
          document_id,
          verified,
          verified_at,
          verified_by
        `,
        [
          verifiedAt,
          req.user!.id,
          documentId,
        ]
      )

      await client.query(
        `
        INSERT INTO workflow_events (
          id,
          matter_id,
          file_id,
          document_id,
          action,
          from_office,
          from_unit,
          to_office,
          to_unit,
          performed_by,
          occurred_at,
          note
        )
        VALUES (
          $1,
          $2,
          $3,
          $4,
          'Verify',
          NULL,
          NULL,
          NULL,
          NULL,
          $5,
          $6,
          $7
        )
        `,
        [
          randomUUID(),
          document.matter_id,
          document.file_id,
          document.id,
          req.user!.id,
          verifiedAt,
          'Document verified by authorized officer.',
        ]
      )

      await client.query('COMMIT')

      return res.status(200).json({
        message: 'Document verified successfully.',
        document: updateResult.rows[0],
      })
    } catch (error) {
      await client.query('ROLLBACK')

      console.error(
        'Document verification failed:',
        error
      )

      return res.status(500).json({
        error: 'Failed to verify document.',
      })
    } finally {
      client.release()
    }
  }
)

router.get(
  '/documents/:documentId/file',
  requireAuth,
  requirePermission('view_documents'),
  async (req: AuthenticatedRequest, res) => {
    const { documentId } = req.params

    try {      
      const result = await pool.query(
        `
        SELECT
          d.id,
          d.file_id,
          d.matter_id,
          d.storage_key,
          d.storage_name,
          d.mime_type,
          (
            mf.current_office_id = $2
            OR EXISTS (
              SELECT 1
              FROM record_access_grants g
              JOIN record_access_requests r
                ON r.id = g.request_id
              WHERE
                g.grantee_office_id = $2
                AND g.revoked_at IS NULL
                AND g.starts_at <= NOW()
                AND g.expires_at > NOW()
                AND r.status = 'approved'
                AND g.approved_actions @> '["download"]'::jsonb
                AND (
                  (r.target_type = 'document'
                    AND r.target_document_id = d.id)
                  OR (r.target_type = 'file'
                    AND r.target_file_id = d.file_id)
                  OR (r.target_type = 'matter'
                    AND r.target_matter_id = d.matter_id
                    AND d.matter_id IS NOT NULL)
                  OR (
                    r.target_type = 'selected_records'
                    AND EXISTS (
                      SELECT 1
                      FROM jsonb_array_elements(
                        r.selected_records
                      ) AS sr
                      WHERE
                        (sr->>'type' = 'document'
                          AND sr->>'id' = d.id::text)
                        OR (sr->>'type' = 'file'
                          AND sr->>'id' = d.file_id::text)
                        OR (sr->>'type' = 'matter'
                          AND d.matter_id IS NOT NULL
                          AND sr->>'id' = d.matter_id::text)
                    )
                  )
                )
            )
          ) AS can_download
        FROM documents d
        LEFT JOIN ministry_files mf ON mf.id = d.file_id
        WHERE d.document_id = $1
        LIMIT 1
        `,
        [documentId, req.user!.officeId]
      )

      if (result.rows.length === 0) {
        return res.status(404).json({
          error: 'Document not found.',
        })
      }

      const document = result.rows[0]

      if (!document.can_download) {
        return res.status(403).json({
          error: 'You do not have permission to download this document.',
        })
      }

      if (
        typeof document.storage_key !== 'string' ||
        !document.storage_key.trim()
      ) {
        return res.status(404).json({
          error: 'Document file is not available.',
        })
      }

      const storageRoot = path.resolve(documentStoragePath)
      const filePath = path.resolve(
        storageRoot,
        document.storage_key
      )
      const relativePath = path.relative(
        storageRoot,
        filePath
      )

      // Reject absolute paths and paths escaping the storage root.
      if (
        path.isAbsolute(document.storage_key) ||
        relativePath === '..' ||
        relativePath.startsWith(`..${path.sep}`) ||
        path.isAbsolute(relativePath)
      ) {
        console.warn(
          'Rejected document storage path outside storage root:',
          documentId
        )

        return res.status(400).json({
          error: 'Invalid document storage path.',
        })
      }

      // Resolve symbolic links too, so a link cannot escape the storage root.
      const realStorageRoot = await fs.promises.realpath(
        storageRoot
      )
      const realFilePath = await fs.promises.realpath(
        filePath
      )
      const realRelativePath = path.relative(
        realStorageRoot,
        realFilePath
      )

      if (
        realRelativePath === '..' ||
        realRelativePath.startsWith(`..${path.sep}`) ||
        path.isAbsolute(realRelativePath)
      ) {
        console.warn(
          'Rejected document resolved path outside storage root:',
          documentId
        )

        return res.status(400).json({
          error: 'Invalid document storage path.',
        })
      }

      const fileStat = await fs.promises.stat(realFilePath)

      if (!fileStat.isFile()) {
        return res.status(404).json({
          error: 'Stored document file not found.',
        })
      }

      // Use a safe fallback if the original filename is absent or invalid.
      const originalName =
        typeof document.storage_name === 'string'
          ? path.basename(
              document.storage_name.replace(/\\/g, '/')
            )
          : ''

      const safeFilename =
        originalName
          .replace(/[\r\n"]/g, '_')
          .trim() || 'document'

      res.setHeader(
        'Content-Type',
        document.mime_type || 'application/octet-stream'
      )

      res.setHeader(
        'X-Content-Type-Options',
        'nosniff'
      )

      res.setHeader(
        'Content-Disposition',
        `inline; filename="${safeFilename}"`
      )

      return res.sendFile(realFilePath)
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code

      if (code === 'ENOENT' || code === 'ENOTDIR') {
        return res.status(404).json({
          error: 'Stored document file not found.',
        })
      }

      console.error(
        'Failed to retrieve stored document:',
        error
      )

      return res.status(500).json({
        error: 'Failed to retrieve document.',
      })
    }
  }
)

router.post(
  '/files',
  requireAuth,
  requirePermission('register_document'),
  documentUpload.single('document'),
  async (req: AuthenticatedRequest, res) => {
  const {
    fileReference,
    fileName,
    documentOrganization,
    subject,
    initialOffice,
    initialUnit,
    documentFileName,
    documentType,
    documentSubject,
    senderReference,
    registrationType,
    receivedDate,
    performedBy,
  } = req.body

  if (!req.file) {
    return res.status(400).json({
      error: 'Document file is required.',
    })
  }

  const storageKey = `documents/${req.file.filename}`
  const storageName = req.file.filename
  const mimeType = req.file.mimetype
  const fileSize = req.file.size
  const fileHash = createHash('sha256')
  .update(fs.readFileSync(req.file.path))
  .digest('hex')

  if (
    !fileReference ||
    !fileName ||
    !documentOrganization ||
    !subject ||
    !documentFileName ||
    !documentType ||
    !documentSubject ||
    !receivedDate
  ) {
    return res.status(400).json({
      error: 'Required Registry fields are missing.',
    })
  }

  const normalizedRegistrationType =
    registrationType === 'Mail'
      ? 'Mail'
      : 'Sender Reference'

  if (normalizedRegistrationType === 'Mail') {
    const allowed = await hasPermission(
      req.user!.roleId,
      'register_mail'
    )

    if (!allowed) {
      return res.status(403).json({
        error:
          'You do not have permission to register Mail.',
      })
    }
  }

  if (
    normalizedRegistrationType === 'Sender Reference' &&
    !senderReference?.trim()
  ) {
    return res.status(400).json({
      error:
        'Sender reference is required when registration type is Sender Reference.',
    })
  }

  const client = await pool.connect()

  try {
    await client.query('BEGIN')

    const duplicateDocument = await client.query(
      `
      SELECT
        document_id,
        file_id,
        file_name,
        subject
      FROM documents
      WHERE file_hash = $1
      LIMIT 1
      `,
      [fileHash]
    )

    if (duplicateDocument.rows.length > 0) {
      const existingDocument = duplicateDocument.rows[0]

      throw new Error(
        `DUPLICATE_DOCUMENT:${existingDocument.document_id}:${existingDocument.file_name}`
      )
    }

    const organizationId = randomUUID()
    const fileId = randomUUID()
    const documentRecordId = randomUUID()
    const documentId = `DOC-${randomUUID().slice(0, 8).toUpperCase()}`

    let ministryMailId: string | null = null

    if (normalizedRegistrationType === 'Mail') {
      const mailSequenceResult = await client.query(
        `SELECT nextval('ministry_mail_id_seq') AS sequence_number`
      )

      const sequenceNumber =
        Number(mailSequenceResult.rows[0].sequence_number)

      ministryMailId = `MYD-MAIL-${String(
        sequenceNumber
      ).padStart(6, '0')}`
    }

    const now = new Date()

    const existingOrganization = await client.query(
      `
      SELECT id
      FROM organizations
      WHERE LOWER(name) = LOWER($1)
      LIMIT 1
      `,
      [documentOrganization.trim()]
    )

    let resolvedOrganizationId: string

    if (existingOrganization.rows.length > 0) {
      resolvedOrganizationId = existingOrganization.rows[0].id
    } else {
      await client.query(
        `
        INSERT INTO organizations (
          id,
          name,
          organization_type
        )
        VALUES ($1, $2, $3)
        `,
        [
          organizationId,
          documentOrganization.trim(),
          'External Organization',
        ]
      )

      resolvedOrganizationId = organizationId
    }
 
    await client.query(
      `
      INSERT INTO ministry_files (
        id,
        file_reference,
        file_name,
        organization_id,
        subject,
        initial_office,
        initial_office_id,
        initial_unit,
        current_office,
        current_office_id,
        current_unit,
        current_assignee,
        created_at,
        updated_at
      )
      VALUES (
        $1, $2, $3, $4, $5,
        NULL, NULL, NULL,
        NULL, NULL, NULL, '',
        $6, $6
      )
      `,
      [
        fileId,
        fileReference.trim(),
        fileName.trim(),
        null,
        subject.trim(),
        now,
      ]
    )

    await client.query(
      `
      INSERT INTO documents (
        id,
        document_id,
        file_id,
        file_name,
        document_type,
        subject,
        organization_id,
        sender_reference,
        registration_type,
        ministry_mail_id,
        received_date,
        created_at,
        verified_at,
        verified,
        storage_key,
        storage_name,
        mime_type,
        file_size,
        file_hash
      )
      VALUES (
        $1,
        $2,
        $3,
        $4,
        $5,
        $6,
        $7,
        $8,
        $9,
        $10,
        $11,
        $12,
        NULL,
        FALSE,
        $13,
        $14,
        $15,
        $16,
        $17
      )
      `,
      [
        documentRecordId,
        documentId,
        fileId,
        documentFileName.trim(),
        documentType,
        documentSubject.trim(),
        resolvedOrganizationId,
        senderReference?.trim() || null,
        normalizedRegistrationType,
        ministryMailId,
        receivedDate,
        now,
        storageKey,
        storageName,
        mimeType,
        fileSize,
        fileHash,
      ]
    )

    await client.query('COMMIT')

    return res.status(201).json({
      message: 'Ministry file created successfully.',
      file: {
        id: fileId,
        fileReference,
        fileName,
        subject,
      },
      document: {
        id: documentRecordId,
        documentId,
        fileId,
        registrationType: normalizedRegistrationType,
        ministryMailId,
      },
    })
  } catch (error) {
    await client.query('ROLLBACK')

    if (req.file) {
      const uploadedFilePath = path.resolve(req.file.path)

      try {
        if (fs.existsSync(uploadedFilePath)) {
          fs.unlinkSync(uploadedFilePath)
        }
      } catch (cleanupError) {
        console.error(
          'Failed to remove uploaded file after transaction failure:',
          cleanupError
        )
      }
    }

    console.error('Registry file creation failed:', error)

    return res.status(500).json({
      error: 'Failed to create Ministry file.',
    })
  } finally {
    client.release()
  }
    }
  )

  router.post(
    '/files/:fileId/documents',
    requireAuth,
    requirePermission('register_document'),
    documentUpload.single('document'),
    async (req: AuthenticatedRequest, res) => {
      const { fileId } = req.params

      const {
        documentFileName,
        documentType,
        documentSubject,
        documentOrganization,
        senderReference,
        registrationType,
        receivedDate,
        performedBy,
      } = req.body

      if (!req.file) {
        return res.status(400).json({
          error: 'Document file is required.',
        })
      }

      if (
        !documentFileName ||
        !documentType ||
        !documentSubject ||
        !documentOrganization ||
        !receivedDate
      ) {
        return res.status(400).json({
          error: 'Required document fields are missing.',
        })
      }

      const normalizedRegistrationType =
        registrationType === 'Mail'
          ? 'Mail'
          : 'Sender Reference'

      if (normalizedRegistrationType === 'Mail') {
        const allowed = await hasPermission(
          req.user!.roleId,
          'register_mail'
        )

        if (!allowed) {
          return res.status(403).json({
            error:
              'You do not have permission to register Mail.',
          })
        }
      }

      if (
        normalizedRegistrationType === 'Sender Reference' &&
        !senderReference?.trim()
      ) {
        return res.status(400).json({
          error:
            'Sender reference is required when registration type is Sender Reference.',
        })
      }

      const storageKey = `documents/${req.file.filename}`
      const fileHash = createHash('sha256')
        .update(fs.readFileSync(req.file.path))
        .digest('hex')
      const storageName = req.file.filename
      const mimeType = req.file.mimetype
      const fileSize = req.file.size

      const client = await pool.connect()

      try {
        const duplicateDocument = await client.query(
          `
          SELECT
            document_id,
            file_id,
            file_name,
            subject
          FROM documents
          WHERE file_hash = $1
          LIMIT 1
          `,
          [fileHash]
        )

        if (duplicateDocument.rows.length > 0) {
          const existingDocument = duplicateDocument.rows[0]

          throw new Error(
            `DUPLICATE_DOCUMENT:${existingDocument.document_id}:${existingDocument.file_name}`
          )
        }

        const fileResult = await client.query(
          `
          SELECT
            id
          FROM ministry_files
          WHERE id = $1
          LIMIT 1
          `,
          [fileId]
        )

        if (fileResult.rows.length === 0) {
          throw new Error('Ministry file not found.')
        }

        const existingOrganization = await client.query(
          `
          SELECT id
          FROM organizations
          WHERE LOWER(name) = LOWER($1)
          LIMIT 1
          `,
          [documentOrganization.trim()]
        )

        let resolvedOrganizationId: string

        if (existingOrganization.rows.length > 0) {
          resolvedOrganizationId = existingOrganization.rows[0].id
        } else {
          const newOrganizationId = randomUUID()

          const newOrganization = await client.query(
            `
            INSERT INTO organizations (
              id,
              name,
              organization_type
            )
            VALUES ($1, $2, $3)
            RETURNING id
            `,
            [
              newOrganizationId,
              documentOrganization.trim(),
              'External Organization',
            ]
          )

          resolvedOrganizationId = newOrganization.rows[0].id
        }

        const documentRecordId = randomUUID()
        const documentId = `DOC-${randomUUID()
          .slice(0, 8)
          .toUpperCase()}`

        let ministryMailId: string | null = null

        if (normalizedRegistrationType === 'Mail') {
          const mailSequenceResult = await client.query(
            `SELECT nextval('ministry_mail_id_seq') AS sequence_number`
          )

          const sequenceNumber =
            Number(mailSequenceResult.rows[0].sequence_number)

          ministryMailId = `MYD-MAIL-${String(
            sequenceNumber
          ).padStart(6, '0')}`
        }

        const now = new Date()

        await client.query(
          `
          INSERT INTO documents (
            id,
            document_id,
            file_id,
            file_name,
            document_type,
            subject,
            organization_id,
            sender_reference,
            received_date,
            created_at,
            verified_at,
            verified,
            storage_key,
            storage_name,
            mime_type,
            file_size,
            file_hash,
            registration_type,
            ministry_mail_id
          )
          VALUES (
            $1,
            $2,
            $3,
            $4,
            $5,
            $6,
            $7,
            $8,
            $9,
            $10,
            NULL,
            FALSE,
            $11,
            $12,
            $13,
            $14,
            $15,
            $16,
            $17
          )
          `,
          [
            documentRecordId,
            documentId,
            fileId,
            documentFileName.trim(),
            documentType,
            documentSubject.trim(),
            resolvedOrganizationId,
            senderReference?.trim() || null,
            receivedDate,
            now,
            storageKey,
            storageName,
            mimeType,
            fileSize,
            fileHash,
            normalizedRegistrationType,
            ministryMailId,
          ]
        )

        await client.query(
          `
          UPDATE ministry_files
          SET
            updated_at = $1
          WHERE id = $2
          `,
          [now, fileId]
        )

        await client.query('COMMIT')

        return res.status(201).json({
          message:
            'Document added to Ministry file successfully.',
          document: {
            id: documentRecordId,
            documentId,
            fileId,
            registrationType: normalizedRegistrationType,
            ministryMailId,
          },
        })
      } catch (error) {
        await client.query('ROLLBACK')

        if (req.file) {
          const uploadedFilePath = path.resolve(req.file.path)

          try {
            if (fs.existsSync(uploadedFilePath)) {
              fs.unlinkSync(uploadedFilePath)
            }
          } catch (cleanupError) {
            console.error(
              'Failed to remove uploaded file after transaction failure:',
              cleanupError
            )
          }
        }

        if (
          error instanceof Error &&
          error.message.startsWith('DUPLICATE_DOCUMENT:')
        ) {
          const [, documentId, fileName] =
            error.message.split(':')

          return res.status(409).json({
            error: 'Duplicate document detected.',
            existingDocumentId: documentId,
            existingFileName: fileName,
          })
        }

        console.error(
          'Adding document to existing Ministry file failed:',
          error
        )

        return res.status(500).json({
          error:
            error instanceof Error
              ? error.message
              : 'Failed to add document to Ministry file.',
        })
      } finally {
        client.release()
      }
    }
  )

  export default router