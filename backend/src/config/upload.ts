import multer from 'multer'
import { documentStoragePath, ensureDocumentStorage } from './storage'

ensureDocumentStorage()

const storage = multer.diskStorage({
  destination: (_req, _file, cb) => {
    cb(null, documentStoragePath)
  },

  filename: (_req, file, cb) => {
    const extension = file.originalname.includes('.')
      ? file.originalname.slice(
          file.originalname.lastIndexOf('.')
        )
      : ''

    cb(null, `${Date.now()}-${Math.round(Math.random() * 1e9)}${extension}`)
  },
})

export const documentUpload = multer({
  storage,
  limits: {
    fileSize: 25 * 1024 * 1024,
  },
})