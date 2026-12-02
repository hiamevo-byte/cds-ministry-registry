import fs from 'fs'
import path from 'path'
import dotenv from 'dotenv'
import { Pool } from 'pg'

dotenv.config()

const pool = new Pool({
  host: process.env.DB_HOST,
  port: Number(process.env.DB_PORT),
  database: process.env.DB_NAME,
  user: process.env.DB_USER,
  password: process.env.DB_PASSWORD,
})

async function runSchema() {
  const schemaPath = path.join(__dirname, 'schema.sql')
  const schema = fs.readFileSync(schemaPath, 'utf8')

  try {
    await pool.query(schema)

    console.log('CDS database schema created successfully.')
  } catch (error) {
    console.error('Failed to create CDS database schema:', error)
    process.exitCode = 1
  } finally {
    await pool.end()
  }
}

runSchema()