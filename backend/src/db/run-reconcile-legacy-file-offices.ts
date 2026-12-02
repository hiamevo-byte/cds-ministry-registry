
import { readFileSync } from 'fs'
import { pool } from './pool'

async function main() {
  const client = await pool.connect()

  try {
    const sql = readFileSync(
      'src/db/reconcile-legacy-file-offices.sql',
      'utf8'
    )

    await client.query('BEGIN')

    // Execute the UPDATE portion separately so we can inspect its row count.
    const updateSql = sql
      .replace(/^BEGIN;\s*/i, '')
      .replace(/SELECT[\s\S]*?FROM ministry_files[\s\S]*?;\s*/i, '')
      .replace(/ROLLBACK;\s*$/i, '')
      .trim()

    const updateResult = await client.query(updateSql)

    console.log('Rows updated inside dry-run transaction:', updateResult.rowCount)

    const preview = await client.query(`
      SELECT
        file_reference,
        file_name,
        initial_office,
        initial_office_id,
        current_office,
        current_office_id
      FROM ministry_files
      WHERE file_reference IN ('MYD001', 'MYD002', 'MYD008', 'MYD009')
      ORDER BY file_reference
    `)

    console.table(preview.rows)
  } catch (error) {
    console.error('Legacy office reconciliation dry run failed:', error)
    process.exitCode = 1
  } finally {
    try {
      await client.query('ROLLBACK')
      console.log('Dry-run transaction rolled back.')
    } catch (rollbackError) {
      console.error('Rollback failed:', rollbackError)
      process.exitCode = 1
    }

    client.release()
    await pool.end()
  }
}

void main()
