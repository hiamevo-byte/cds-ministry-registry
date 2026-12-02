import fs from 'fs'
import path from 'path'
import { pool } from './pool'

async function runMigrations() {
  const client = await pool.connect()

  try {
    await client.query(`
      CREATE TABLE IF NOT EXISTS schema_migrations (
        version TEXT PRIMARY KEY,
        applied_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      )
    `)

    const migrationsDir = path.join(__dirname, 'migrations')

    const files = fs
      .readdirSync(migrationsDir)
      .filter((file) => file.endsWith('.sql'))
      .sort()

    for (const file of files) {
      const version = file.replace('.sql', '')

      const result = await client.query(
        `
        SELECT version
        FROM schema_migrations
        WHERE version = $1
        `,
        [version]
      )

      if (result.rows.length > 0) {
        console.log(`Skipping ${file} — already applied.`)
        continue
      }

      const filePath = path.join(migrationsDir, file)
      const sql = fs.readFileSync(filePath, 'utf8')

      console.log(`Applying ${file}...`)

      await client.query('BEGIN')

      try {
        await client.query(sql)

        await client.query(
          `
          INSERT INTO schema_migrations (version)
          VALUES ($1)
          `,
          [version]
        )

        await client.query('COMMIT')

        console.log(`Applied ${file} successfully.`)
      } catch (error) {
        await client.query('ROLLBACK')
        throw error
      }
    }

    console.log('Migration process completed.')
  } catch (error) {
    console.error('Migration failed:', error)
    process.exitCode = 1
  } finally {
    client.release()
    await pool.end()
  }
}

runMigrations()