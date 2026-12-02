
import { pool } from './pool'

async function main() {
  const client = await pool.connect()
  let transactionStarted = false

  try {
    await client.query('BEGIN')
    transactionStarted = true

    const updateResult = await client.query(`
      UPDATE ministry_files
      SET
        initial_office_id = CASE
          WHEN LOWER(TRIM(initial_office)) = 'permanent-secretary'
            THEN '7efe20a3-570e-44c4-8933-5ca9ad6f954b'::uuid
          WHEN LOWER(TRIM(initial_office)) = 'commissioner'
            THEN '8428e71d-231d-4f91-8245-75154a89e0eb'::uuid
          WHEN LOWER(TRIM(initial_office)) = 'registry'
            THEN '801d9824-fb77-43bb-9051-07847cc8a8c2'::uuid
          ELSE initial_office_id
        END,
        current_office_id = CASE
          WHEN LOWER(TRIM(current_office)) = 'permanent-secretary'
            THEN '7efe20a3-570e-44c4-8933-5ca9ad6f954b'::uuid
          WHEN LOWER(TRIM(current_office)) = 'commissioner'
            THEN '8428e71d-231d-4f91-8245-75154a89e0eb'::uuid
          WHEN LOWER(TRIM(current_office)) = 'registry'
            THEN '801d9824-fb77-43bb-9051-07847cc8a8c2'::uuid
          ELSE current_office_id
        END
      WHERE
        (
          LOWER(TRIM(COALESCE(initial_office, ''))) IN (
            'permanent-secretary', 'commissioner', 'registry'
          )
          AND initial_office_id IS NULL
        )
        OR
        (
          LOWER(TRIM(COALESCE(current_office, ''))) IN (
            'permanent-secretary', 'commissioner', 'registry'
          )
          AND current_office_id IS NULL
        )
    `)

    console.log('Rows updated:', updateResult.rowCount)

    const preview = await client.query(`
      SELECT
        file_reference,
        file_name,
        initial_office_id,
        current_office_id
      FROM ministry_files
      WHERE file_reference IN ('MYD001', 'MYD002', 'MYD008', 'MYD009')
      ORDER BY file_reference
    `)

    console.table(preview.rows)

    const expected = [
      {
        file_reference: 'MYD001',
        office_id: '8428e71d-231d-4f91-8245-75154a89e0eb',
      },
      {
        file_reference: 'MYD002',
        office_id: '7efe20a3-570e-44c4-8933-5ca9ad6f954b',
      },
      {
        file_reference: 'MYD008',
        office_id: '801d9824-fb77-43bb-9051-07847cc8a8c2',
      },
      {
        file_reference: 'MYD009',
        office_id: '801d9824-fb77-43bb-9051-07847cc8a8c2',
      },
    ]

    const rows = new Map(
      preview.rows.map((row) => [row.file_reference, row])
    )

    const valid = expected.every((item) => {
      const row = rows.get(item.file_reference)

      return (
        row &&
        row.initial_office_id === item.office_id &&
        row.current_office_id === item.office_id
      )
    })

    if (!valid || preview.rows.length !== expected.length) {
      throw new Error(
        'Verification failed. The transaction will be rolled back.'
      )
    }

    await client.query('COMMIT')
    transactionStarted = false

    console.log('SUCCESS: Legacy office mappings verified and committed.')
  } catch (error) {
    console.error('Reconciliation failed:', error)

    if (transactionStarted) {
      try {
        await client.query('ROLLBACK')
        transactionStarted = false
        console.log('Transaction rolled back. No changes were committed.')
      } catch (rollbackError) {
        console.error(
          'CRITICAL: Rollback failed. Check the database state.',
          rollbackError
        )
      }
    }

    process.exitCode = 1
  } finally {
    client.release()
    await pool.end()
  }
}

void main()
