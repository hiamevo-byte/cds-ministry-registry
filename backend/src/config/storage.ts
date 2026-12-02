import path from 'path'
import fs from 'fs'

export const documentStoragePath = path.resolve(
  process.cwd(),
  'storage',
  'documents'
)

export function ensureDocumentStorage() {
  fs.mkdirSync(documentStoragePath, {
    recursive: true,
  })
}