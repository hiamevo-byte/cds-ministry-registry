import { useEffect, useRef, useState } from 'react'
import { login } from './auth/api'
import {
  clearSessionToken,
  getAuthHeaders,
  getSessionToken,
} from './auth/session'
import { renderAsync } from 'docx-preview'
import './App.css'
import FilingCompletionPage from './FilingCompletionPage'


interface MinistryFile {
  id: string
  fileName: string
  fileReference: string
  subject: string
  initialOffice?: string
  initialUnit?: string
  currentOffice?: string
  currentUnit?: string
  currentAssignee: string
  createdAt: string
  updatedAt: string
  documentIds: string[]
}

interface MinistryFileRecord {
  id: string
  file_reference: string
  file_name: string
  subject: string
  initial_office: string
  initial_unit: string | null
  current_office: string
  current_unit: string | null
  current_assignee: string
  created_at: string
  updated_at: string
  document_count: number
}

interface DocumentRecord {
  id: string
  documentId: string
  fileId: string
  fileName: string
  documentType: string
  subject: string
  organization: string
  senderReference: string
  registrationType: 'Sender Reference' | 'Mail'
  receivedDate: string
  createdAt: string
  verified: boolean
  verifiedAt: string | null
}

interface MinistryDocumentRecord {
  id: string
  document_id: string
  file_id: string
  file_name: string
  document_type: string
  subject: string
  sender_reference: string | null
  received_date: string
  created_at: string
  verified_at: string | null
  verified: boolean
  storage_key: string | null
  storage_name: string | null
  mime_type: string | null
  file_size: number | null
  organization_name: string | null
  file_reference: string
  ministry_file_name: string
}

type Page =
  | 'Dashboard'
  | 'Registry'
  | 'New Intake'
  | 'Document Verification'
  | 'File Selection'
  | 'File to Ministry'
  | 'Filing Completion'
  | 'Create Ministry File'
  | 'Ministerial Records'
  | 'All Ministry Files'
  | 'All Ministry Documents'
  | 'Ministry File Detail'
  | 'Document Detail'
  | 'Documents'
  | 'My Work'
  | 'Department Records'
  | 'Organizations'
  | 'Search'
  | 'Reports'
  | 'Administration'
  | 'User Management'

type IntakeData = {
  source: string
  documentType: string
  subject: string
  senderReference: string
  registrationType: 'Sender Reference' | 'Mail'
  receivedDate: string
  file: File | null
}

const navigation: {
  section: string
  items: { label: Page; icon: string }[]
}[] = [
  {
    section: 'MAIN',
    items: [{ label: 'Dashboard', icon: '▦' }],
  },
  {
    section: 'WORK',
    items: [
      { label: 'Registry', icon: '▤' },
      { label: 'Ministerial Records', icon: '□' },
      { label: 'Documents', icon: '▧' },
      { label: 'My Work', icon: '✓' },
      { label: 'Department Records', icon: '≡' },
    ],
  },
  {
    section: 'DIRECTORY',
    items: [{ label: 'Organizations', icon: '♧' }],
  },
  {
    section: 'INSIGHTS',
    items: [
      { label: 'Search', icon: '⌕' },
      { label: 'Reports', icon: '▥' },
    ],
  },
  {
    section: 'SYSTEM',
    items: [
      { label: 'Administration', icon: '⚙' },
      { label: 'User Management', icon: '♙' },
    ],
  },
]

function FileSelectionPage({
  data,
  files,
  onBack,
  onCreateNewFile,
  onFileSelected,
}: {
  data: IntakeData
  files: MinistryFileRecord[]
  onBack: () => void
  onCreateNewFile: () => void
  onFileSelected: (fileId: string) => void
}) {
  const [searchTerm, setSearchTerm] = useState('')

  const filteredFiles = files.filter((file) => {
    const search = searchTerm.trim().toLowerCase()

    if (!search) {
      return true
    }

    return (
      file.file_reference.toLowerCase().includes(search) ||
      file.file_name.toLowerCase().includes(search) ||
      file.subject.toLowerCase().includes(search)
    )
  })

  return (
    <main className="page-content">
      <div className="page-header">
        <div>
          <span className="eyebrow">
            REGISTRY / FILE SELECTION
          </span>

          <h1>File the Verified Document</h1>

          <p>
            Select an existing Ministry file for this document or
            create a new file.
          </p>
        </div>
      </div>

      <section className="file-selection-card">
        <div className="file-selection-confirmed">
          <div className="selected-file-icon">✓</div>

          <div>
            <strong>Document Verified</strong>

            <p>
              Registry verification has been completed. The document
              is ready to be filed.
            </p>
          </div>
        </div>

        <div className="review-section">
          <div className="review-section-heading">
            <div>
              <h2>Verified Document</h2>

              <p>
                Confirm the document you are about to file.
              </p>
            </div>
          </div>

          <div className="review-field">
            <span>Source / Organization</span>
            <strong>{data.source || 'Not provided'}</strong>
          </div>

          <div className="review-field">
            <span>Document Type</span>
            <strong>{data.documentType || 'Not provided'}</strong>
          </div>

          <div className="review-field">
            <span>Subject / Title</span>
            <strong>{data.subject || 'Not provided'}</strong>
          </div>

          <div className="review-field">
            <span>Original / Sender Reference</span>
            <strong>
              {data.senderReference ||
                'No sender reference provided'}
            </strong>
          </div>

          <div className="review-field">
            <span>Received Date</span>
            <strong>{data.receivedDate || 'Not provided'}</strong>
          </div>
        </div>

        <div className="file-selection-divider">
          <span>FILE DESTINATION</span>
        </div>

        <div className="file-selection-search">
          <div className="review-section-heading">
            <div>
              <h2>Find Existing Ministry File</h2>

              <p>
                Search for a file that this document belongs to.
              </p>
            </div>
          </div>

          <input
            type="text"
            value={searchTerm}
            onChange={(event) => setSearchTerm(event.target.value)}
            placeholder="Search by file reference, file name, subject or organization"
          />

          {filteredFiles.length === 0 ? (
            <div className="file-selection-empty">
              <strong>
                {files.length === 0
                  ? 'No existing files available'
                  : 'No matching files found'}
              </strong>

              <p>
                {files.length === 0
                  ? 'Create a new Ministry file for this document.'
                  : 'Try a different search term or create a new Ministry file.'}
              </p>
            </div>
          ) : (
            <div className="file-selection-list">
              {filteredFiles.map((file) => (
                <button
                  key={file.id}
                  type="button"
                  className="file-selection-item"
                  onClick={() => onFileSelected(file.id)}
                >
                  <div className="file-selection-item-main">
                    <strong>{file.file_reference}</strong>

                    <span>{file.file_name}</span>

                    <p>{file.subject}</p>
                  </div>

                  <div className="file-selection-item-meta">

                    <span>
                      {file.current_office}
                      {file.current_unit
                        ? ` · ${file.current_unit}`
                        : ''}
                    </span>

                    <span>{file.document_count} document(s)</span>
                  </div>
                </button>
              ))}
            </div>
          )}
        </div>

        <div className="file-selection-new">
          <div>
            <h2>Create New Ministry File</h2>

            <p>
              Use this when the document begins a new Ministry
              matter.
            </p>
          </div>

          <button
            type="button"
            className="secondary-button"
            onClick={onCreateNewFile}
          >
            Create New File
          </button>
        </div>

        <div className="workflow-actions">
          <button
            className="secondary-button"
            type="button"
            onClick={onBack}
          >
            Back to Verification
          </button>
        </div>
      </section>
    </main>
  )
}

function CreateMinistryFilePage({
  data,
  onBack,
  onCreateFile,
}: {
  data: IntakeData
  onBack: () => void
  onCreateFile: (
    file: MinistryFile,
    document: DocumentRecord
  ) => void
}) {
  const [fileName, setFileName] = useState(data.subject)
  const [subject, setSubject] = useState(data.subject)
  const [fileReference, setFileReference] = useState('')
  const [errors, setErrors] = useState<Record<string, string>>({})

  const validateAndCreate = () => {
    const newErrors: Record<string, string> = {}

    if (!fileName.trim()) {
      newErrors.fileName = 'File Name is required.'
    }

    if (!subject.trim()) {
      newErrors.subject = 'Subject / Matter is required.'
    }

    if (!fileReference.trim()) {
      newErrors.fileReference = 'Ministry File Reference is required.'
    }

    if (Object.keys(newErrors).length > 0) {
      setErrors(newErrors)
      return
    }

    setErrors({})
    
    const now = new Date().toISOString()

    const fileId = crypto.randomUUID()
    const documentId = crypto.randomUUID()
   
    const ministryFile: MinistryFile = {
      id: fileId,
      fileName: fileName.trim(),
      fileReference: fileReference.trim(),
      subject: subject.trim(),
      currentAssignee: '',
      createdAt: now,
      updatedAt: now,
      documentIds: [documentId],
    }

    const documentRecord: DocumentRecord = {
      id: documentId,
      documentId: `DOC-${crypto.randomUUID().slice(0, 8).toUpperCase()}`,
      fileId,
      fileName: data.file?.name || 'Unknown document',
      documentType: data.documentType,
      subject: data.subject,
      organization: data.source,
      senderReference: data.senderReference,
      registrationType: data.registrationType,
      receivedDate: data.receivedDate,
      createdAt: now,
      verified: false,
      verifiedAt: null,
    }

    onCreateFile(
      ministryFile,
      documentRecord
    )
      }

  return (
    <main className="page-content">
      <div className="page-header">
        <div>
          <span className="eyebrow">REGISTRY / CREATE FILE</span>

          <h1>Create New Ministry File</h1>

          <p>
            Create a Ministry-owned file for this verified document.
          </p>
        </div>
      </div>

      <section className="file-creation-card">
        <div className="file-creation-intro">
          <div className="selected-file-icon">✓</div>

          <div>
            <strong>Verified Document</strong>

            <p>
              This document has been verified and is ready to be
              placed into a new Ministry file.
            </p>
          </div>
        </div>

        <div className="review-section">
          <div className="review-section-heading">
            <div>
              <h2>File Information</h2>

              <p>
                Enter the information needed to establish the new
                Ministry file.
              </p>
            </div>
          </div>

          <div className="form-grid">
            <div className="form-field">
              <label htmlFor="file-name">
                File Name
              </label>

              <input
                id="file-name"
                type="text"
                value={fileName}
                onChange={(event) => setFileName(event.target.value)}
                placeholder="Enter a clear name for the Ministry file"
              />

              {errors.fileName && (
                <small className="field-error">{errors.fileName}</small>
              )}
            </div>

            <div className="form-field">
              <label htmlFor="file-subject">
                Subject / Matter
              </label>

              <input
                id="file-subject"
                type="text"
                value={subject}
                onChange={(event) => setSubject(event.target.value)}
                placeholder="Describe the matter"
              />

              {errors.subject && (
                <small className="field-error">{errors.subject}</small>
              )}
            </div>

            <div className="form-field">
              <label htmlFor="file-reference">
                Ministry File Reference
              </label>

              <input
                id="file-reference"
                type="text"
                value={fileReference}
                onChange={(event) => setFileReference(event.target.value)}
                placeholder="Enter the official Ministry file reference"
              />

              {errors.fileReference && (
                <small className="field-error">{errors.fileReference}</small>
              )}

            </div>
          </div>
        </div>

        <div className="review-section">
          <div className="review-section-heading">
            <div>
              <h2>Initial Destination</h2>

              <p>
                Select the first office to receive this matter.
              </p>
            </div>
          </div>
        </div>

        <div className="file-reference-notice">
          <strong>Reference handling</strong>

          <p>
            The Ministry File Reference is an official Ministry
            identifier and must follow the Ministry's established
            filing convention. The system will not invent or
            substitute a numbering format.
          </p>
        </div>

        <div className="workflow-actions">
          <button
            className="secondary-button"
            type="button"
            onClick={onBack}
          >
            Back to File Selection
          </button>

          <button
            className="primary-button"
            type="button"
            onClick={validateAndCreate}
          >
            Create Ministry File
          </button>
        </div>
      </section>
    </main>
  )
}

function MinisterialRecordsPage({
  files,
  documents,
  onViewAllFiles,
  onViewFile,
  onViewDocument,
  onViewAllDocuments,
}: {
  files: MinistryFileRecord[]
  documents: MinistryDocumentRecord[]
  onViewAllFiles: () => void
  onViewFile: (fileId: string) => void
  onViewDocument: (documentId: string) => void
  onViewAllDocuments: () => void
}) {
  const recentFiles = files.slice(0, 4)
  const recentDocuments = documents.slice(0, 4)

  const verifiedDocuments = documents.filter(
    (document) => document.verified
  ).length

  const activeFiles = files.length

  return (
    <main className="page-content">
      <div className="page-header records-page-header">
        <div>
          <span className="eyebrow">MINISTERIAL RECORDS</span>
          <h1>Ministry Records</h1>
          <p>
            Manage and view all Ministry files and documents in one place.
          </p>
        </div>
      </div>

      <section className="records-summary-grid">
        <div className="records-summary-card records-summary-files">
          <div className="records-summary-icon">▣</div>
          <div>
            <strong>{files.length}</strong>
            <span>Ministry Files</span>
            <small>{activeFiles} active</small>
          </div>
        </div>

        <div className="records-summary-card records-summary-documents">
          <div className="records-summary-icon">▤</div>
          <div>
            <strong>{documents.length}</strong>
            <span>Documents</span>
            <small>{verifiedDocuments} verified</small>
          </div>
        </div>

        <div className="records-summary-card records-summary-verified">
          <div className="records-summary-icon">✓</div>
          <div>
            <strong>{verifiedDocuments}</strong>
            <span>Verified</span>
            <small>Registered documents</small>
          </div>
        </div>
      </section>

      <section className="records-panels-grid">
        <article className="records-panel">
          <div className="records-panel-header">
            <div className="records-panel-title">
              <div className="records-panel-icon records-panel-icon-files">
                ▣
              </div>

              <div>
                <span className="eyebrow">FILES</span>
                <h2>Recent Files</h2>
                <p>Ministry files created or updated most recently.</p>
              </div>
            </div>

            <button
              type="button"
              className="records-view-button"
              onClick={onViewAllFiles}
            >
              View All Files →
            </button>
          </div>

          {recentFiles.length === 0 ? (
            <div className="records-empty-state">
              <strong>No Ministry files yet</strong>
              <p>
                Files created through Registry intake will appear here.
              </p>
            </div>
          ) : (
            <div className="records-list">
              {recentFiles.map((file) => (
                <article
                  className="records-file-row records-clickable-row"
                  key={file.id}
                  onClick={() => onViewFile(file.id)}
                >
                  <div className="records-file-icon">▣</div>

                  <div className="records-file-main">
                    <strong>{file.file_reference}</strong>
                    <h3>{file.file_name}</h3>
                    <p>{file.subject}</p>
                  </div>

                  <div className="records-file-meta">
                    <span>
                      {file.document_count} document
                      {file.document_count === 1 ? '' : 's'}
                    </span>
      
                    <time>
                      {new Date(file.updated_at).toLocaleDateString()}
                    </time>
                  </div>
                </article>
              ))}
            </div>
          )}

          <button
            type="button"
            className="records-panel-footer-button"
            onClick={onViewAllFiles}
          >
            View All Ministry Files →
          </button>
        </article>

        <article className="records-panel">
          <div className="records-panel-header">
            <div className="records-panel-title">
              <div className="records-panel-icon records-panel-icon-documents">
                ▤
              </div>

              <div>
                <span className="eyebrow">DOCUMENTS</span>
                <h2>Recent Documents</h2>
                <p>
                  Documents most recently registered in Ministry records.
                </p>
              </div>
            </div>

            <button
              type="button"
              className="records-view-button"
              onClick={onViewAllDocuments}
            >
              View All Documents →
            </button>
          </div>

          {recentDocuments.length === 0 ? (
            <div className="records-empty-state">
              <strong>No documents yet</strong>
              <p>
                Documents registered through Registry intake will appear here.
              </p>
            </div>
          ) : (
            <div className="records-list">
              {recentDocuments.map((document) => (
                <article
                  className="records-document-row records-clickable-row"
                  key={document.id}
                  onClick={() => onViewDocument(document.id)}
                >
                  <div className="document-thumbnail document-thumbnail-placeholder">
                    <span>
                      {document.document_type === 'PDF'
                        ? 'PDF'
                        : document.file_name
                            .split('.')
                            .pop()
                            ?.toUpperCase() || 'DOC'}
                    </span>
                  </div>

                  <div className="records-document-main">
                    <strong>{document.file_name}</strong>

                    <span>{document.document_id}</span>

                    <p>
                      {document.organization_name || 'No organization'} ·{' '}
                      {document.subject}
                    </p>

                    <div className="document-badges">
                      <span className="document-type-badge">
                        {document.document_type}
                      </span>

                      <span
                        className={
                          document.verified
                            ? 'document-verified-badge'
                            : 'document-unverified-badge'
                        }
                      >
                        {document.verified ? 'Verified' : 'Unverified'}
                      </span>
                    </div>
                  </div>

                  <time className="records-document-date">
                    {new Date(
                      document.received_date
                    ).toLocaleDateString()}
                  </time>
                </article>
              ))}
            </div>
          )}

          <button
            type="button"
            className="records-panel-footer-button"
            onClick={onViewAllDocuments}
          >
            View All Ministry Documents →
          </button>
        </article>
      </section>

      <section className="records-quick-actions">
        <div className="records-quick-actions-heading">
          <div className="records-quick-icon">ϟ</div>

          <div>
            <h2>Quick Actions</h2>
            <p>Common tasks for managing Ministry records.</p>
          </div>
        </div>

        <div className="records-actions-grid">
          <button
            type="button"
            className="records-action-card"
            onClick={onViewAllFiles}
          >
            <span className="records-action-icon">▣</span>
            <span>
              <strong>View All Files</strong>
              <small>Browse Ministry files</small>
            </span>
            <b>→</b>
          </button>

          <button type="button" className="records-action-card">
            <span className="records-action-icon">▤</span>
            <span>
              <strong>View All Documents</strong>
              <small>Browse all documents</small>
            </span>
            <b>→</b>
          </button>

          <button
            type="button"
            className="records-action-card"
            onClick={() => {}}
          >
            <span className="records-action-icon">＋</span>
            <span>
              <strong>Register New Document</strong>
              <small>Add document to Registry</small>
            </span>
            <b>→</b>
          </button>

          <button type="button" className="records-action-card">
            <span className="records-action-icon">⌕</span>
            <span>
              <strong>Search Records</strong>
              <small>Find files and documents</small>
            </span>
            <b>→</b>
          </button>
        </div>
      </section>
    </main>
  )
}

function AllMinistryFilesPage({
  files,
  onBack,
  onViewFile,
}: {
  files: MinistryFileRecord[]
  onBack: () => void
  onViewFile: (fileId: string) => void
}) {
  const [searchTerm, setSearchTerm] = useState('')

  const filteredFiles = files.filter((file) => {
    const search = searchTerm.trim().toLowerCase()

    if (!search) return true

    return (
      file.file_reference.toLowerCase().includes(search) ||
      file.file_name.toLowerCase().includes(search) ||
      file.subject.toLowerCase().includes(search) ||
      file.current_office.toLowerCase().includes(search)
    )
  })

  return (
    <main className="page-content">
      <div className="documents-page-header">
        <div className="documents-breadcrumb">
          <span>Home</span>
          <span>›</span>
          <span>Ministerial Records</span>
          <span>›</span>
          <strong>Documents</strong>
        </div>

        <div className="documents-header-main">
          <div>
            <span className="eyebrow">MINISTRY RECORDS</span>

            <h1>All Ministry Documents</h1>

            <p>
              Official register of documents held within Ministry records.
            </p>
          </div>

          <div className="documents-header-actions">
            <button
              type="button"
              className="secondary-button"
              onClick={onBack}
            >
              ← Ministry Records
            </button>

            <button
              type="button"
              className="primary-button"
            >
              + Register Document
            </button>
          </div>
        </div>
      </div>

      <section className="all-records-toolbar">
        <div>
          <strong>{filteredFiles.length}</strong>
          <span>
            {filteredFiles.length === 1 ? ' Ministry file' : ' Ministry files'}
          </span>
        </div>

        <div className="all-records-search">
          <input
            type="text"
            value={searchTerm}
            onChange={(event) => setSearchTerm(event.target.value)}
            placeholder="Search by file reference, name, subject, organization..."
          />
        </div>
      </section>

      <section className="all-files-card">
        <div className="all-files-header">
          <div>
            <span className="eyebrow">FILE REGISTER</span>
            <h2>Ministry Files</h2>
          </div>

          <span className="all-files-count">
            {filteredFiles.length} result
            {filteredFiles.length === 1 ? '' : 's'}
          </span>
        </div>

        {filteredFiles.length === 0 ? (
          <div className="records-empty-state">
            <strong>No Ministry files found</strong>
            <p>
              Try a different search term or register a new Ministry file
              through Registry.
            </p>
          </div>
        ) : (
          <div className="all-files-table-wrapper">
            <table className="all-files-table">
              <thead>
                <tr>
                  <th>File Reference</th>
                  <th>File Name</th>
                  <th>Current Location</th>
                  <th>Documents</th>
                  <th>Updated</th>
                </tr>
              </thead>

              <tbody>
                {filteredFiles.map((file) => (
                  <tr
                    key={file.id}
                    onClick={() => onViewFile(file.id)}
                    className="all-files-clickable-row"
                  >
                    <td>
                      <strong>{file.file_reference}</strong>
                    </td>

                    <td>
                      <div className="all-files-name">
                        <strong>{file.file_name}</strong>
                        <span>{file.subject}</span>
                      </div>
                    </td>

                    <td>
                      <div className="all-files-location">
                        <strong>{file.current_office}</strong>
                        {file.current_unit && (
                          <span>{file.current_unit}</span>
                        )}
                      </div>
                    </td>

                    <td>
                      {file.document_count}
                    </td>

                    <td>
                      {new Date(file.updated_at).toLocaleDateString()}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </main>
  )
}

function AllMinistryDocumentsPage({
  documents,
  onBack,
  onViewDocument,
  onOpenFile,
}: {
  documents: MinistryDocumentRecord[]
  onBack: () => void
  onViewDocument: (documentId: string) => void
  onOpenFile: (fileId: string) => void
}) {
  const [searchTerm, setSearchTerm] = useState('')

  const [currentPage, setCurrentPage] = useState(1)
  const [pageSize, setPageSize] = useState(10)

  const [openActionDocumentId, setOpenActionDocumentId] =
    useState<string | null>(null)

  const totalDocuments = documents.length

  const verifiedDocuments = documents.filter(
    (document) => document.verified
  ).length

  const pendingDocuments = documents.filter(
    (document) => !document.verified
  ).length

  const documentTypes = new Set(
    documents.map((document) => document.document_type)
  ).size

  const filteredDocuments = documents.filter((document) => {
    const search = searchTerm.trim().toLowerCase()

    if (!search) return true

    return (
      document.document_id.toLowerCase().includes(search) ||
      document.file_name.toLowerCase().includes(search) ||
      document.subject.toLowerCase().includes(search) ||
      (document.organization_name || '').toLowerCase().includes(search) ||
      (document.sender_reference || '').toLowerCase().includes(search) ||
      document.file_reference.toLowerCase().includes(search)
    )
  })

  const totalPages = Math.max(
    1,
    Math.ceil(filteredDocuments.length / pageSize)
  )

  const paginatedDocuments = filteredDocuments.slice(
    (currentPage - 1) * pageSize,
    currentPage * pageSize
  )

  return (
    <main className="page-content">
      <div className="documents-page-header">
        <div className="documents-breadcrumb">
          <span>Home</span>
          <span>›</span>
          <span>Ministerial Records</span>
          <span>›</span>
          <strong>Documents</strong>
        </div>

        <div className="documents-header-main">
          <div>
            <span className="eyebrow">MINISTRY RECORDS</span>

            <h1>All Ministry Documents</h1>

            <p>
              Registered documents held within Ministry records.
            </p>
          </div>

          <div className="documents-header-actions">
            <button
              type="button"
              className="secondary-button"
              onClick={onBack}
            >
              ← Ministry Records
            </button>

            <button
              type="button"
              className="primary-button"
            >
              + Register Document
            </button>
          </div>
        </div>
      </div>

      <section className="documents-summary-grid">
        <div className="documents-summary-card">
          <div className="documents-summary-icon documents-summary-icon-files">
            ▤
          </div>

          <div>
            <strong>{totalDocuments}</strong>
            <span>Total Documents</span>
            <small>Registered in Ministry records</small>
          </div>
        </div>

        <div className="documents-summary-card">
          <div className="documents-summary-icon documents-summary-icon-verified">
            ✓
          </div>

          <div>
            <strong>{verifiedDocuments}</strong>
            <span>Verified</span>
            <small>Documents cleared for records</small>
          </div>
        </div>

        <div className="documents-summary-card">
          <div className="documents-summary-icon documents-summary-icon-pending">
            ◷
          </div>

          <div>
            <strong>{pendingDocuments}</strong>
            <span>Pending Verification</span>
            <small>Documents requiring verification</small>
          </div>
        </div>

        <div className="documents-summary-card">
          <div className="documents-summary-icon documents-summary-icon-types">
            #
          </div>

          <div>
            <strong>{documentTypes}</strong>
            <span>Document Types</span>
            <small>Types represented in records</small>
          </div>
        </div>
      </section>

      <section className="all-documents-card">
        <div className="documents-register-toolbar">
          <div className="documents-register-heading">
            <div>
              <span className="eyebrow">DOCUMENT REGISTER</span>
              <h2>Search & Filter</h2>
              <p>
                Find documents by their identity, subject, organization, or file.
              </p>
            </div>
          </div>

          <div className="documents-search-row">
            <div className="documents-search-box">
              <span className="documents-search-icon">⌕</span>

              <input
                type="text"
                value={searchTerm}
                onChange={(event) => setSearchTerm(event.target.value)}
                placeholder="Search by document ID, title, subject, organization, or file reference..."
              />
            </div>

            <button
              type="button"
              className="secondary-button"
            >
              Export
            </button>
          </div>

          <div className="documents-filter-row">
            <select defaultValue="">
              <option value="">All Document Types</option>
              <option value="PDF">PDF</option>
              <option value="DOCX">DOCX</option>
              <option value="Official Letter">Official Letter</option>
            </select>

            <select defaultValue="">
              <option value="">All Statuses</option>
              <option value="verified">Verified</option>
              <option value="pending">Pending</option>
            </select>

            <select defaultValue="">
              <option value="">All Organizations</option>
              {Array.from(
                new Set(
                  documents
                    .map((document) => document.organization_name)
                    .filter(Boolean)
                )
              ).map((organization) => (
                <option key={organization} value={organization || ''}>
                  {organization}
                </option>
              ))}
            </select>

            <input
              type="date"
              aria-label="Filter by received date"
            />

            <button
              type="button"
              className="text-button"
              onClick={() => setSearchTerm('')}
            >
              Clear Filters
            </button>
          </div>
        </div>

        <div className="documents-register-header">
          <div className="documents-register-title">
            <div className="documents-register-title-icon">
              ▣
            </div>

            <div>
              <strong>Documents Register</strong>
              <span>
                {filteredDocuments.length === 0
                  ? 'Showing 0 documents'
                  : `Showing ${
                      (currentPage - 1) * pageSize + 1
                    }–${Math.min(
                      currentPage * pageSize,
                      filteredDocuments.length
                    )} of ${filteredDocuments.length} documents`}
              </span>
            </div>
          </div>

          <div className="documents-register-view-controls">
            <button
              type="button"
              className="documents-view-toggle active"
            >
              ▦ Table
            </button>

            <button
              type="button"
              className="documents-view-toggle"
            >
              ▦ Grid
            </button>
          </div>
        </div>

        {filteredDocuments.length === 0 ? (
          <div className="records-empty-state">
            <strong>No documents found</strong>
            <p>
              No Ministry documents match your search.
            </p>
          </div>
        ) : (
          <div className="documents-register-table">
            <div className="documents-register-table-header">
              <div className="documents-register-checkbox-cell">
                <input
                  type="checkbox"
                  aria-label="Select all documents"
                />
              </div>

              <div>Document</div>
              <div>Type</div>
              <div>Organization</div>
              <div>Ministry File</div>
              <div>Received</div>
              <div>Status</div>
              <div>Actions</div>
            </div>

            {paginatedDocuments.map((document) => (
              <article
                key={document.id}
                className="documents-register-table-row records-clickable-row"
                onClick={() => onViewDocument(document.id)}
              >
                <div className="documents-register-checkbox-cell">
                  <input
                    type="checkbox"
                    aria-label={`Select ${document.file_name}`}
                    onClick={(event) => event.stopPropagation()}
                  />
                </div>

                <div className="documents-register-document">
                  <div className="document-thumbnail document-thumbnail-placeholder">
                    <span>
                      {document.document_type === 'PDF'
                        ? 'PDF'
                        : document.file_name
                            .split('.')
                            .pop()
                            ?.toUpperCase() || 'DOC'}
                    </span>
                  </div>

                  <div>
                    <strong>{document.file_name}</strong>
                    <span>{document.document_id}</span>
                    <small>{document.subject}</small>
                  </div>
                </div>

                <div className="documents-register-cell">
                  <strong>{document.document_type}</strong>
                </div>

                <div className="documents-register-cell">
                  <strong>
                    {document.organization_name || 'No organization'}
                  </strong>
                </div>

                <div className="documents-register-cell">
                  <strong>{document.file_reference}</strong>
                </div>

                <div className="documents-register-cell">
                  <strong>
                    {new Date(
                      document.received_date
                    ).toLocaleDateString()}
                  </strong>
                </div>

                <div className="documents-register-status">
                  <span
                    className={
                      document.verified
                        ? 'document-verified-badge'
                        : 'document-pending-badge'
                    }
                  >
                    {document.verified ? 'Verified' : 'Pending'}
                  </span>
                </div>

                <div className="documents-register-actions">
                  <button
                    type="button"
                    className="documents-register-more"
                    aria-label={`Actions for ${document.file_name}`}
                    onClick={(event) => {
                      event.stopPropagation()
                      setOpenActionDocumentId((currentId) =>
                        currentId === document.id ? null : document.id
                      )
                    }}
                  >
                    •••
                  </button>

                  {openActionDocumentId === document.id && (
                    <div
                      className="documents-register-action-menu"
                      onClick={(event) => event.stopPropagation()}
                    >
                      <button
                        type="button"
                        onClick={() => {
                          setOpenActionDocumentId(null)
                          onViewDocument(document.id)
                        }}
                      >
                        View Document
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          setOpenActionDocumentId(null)
                          onOpenFile(document.file_id)
                        }}
                      >
                        Open Ministry File
                      </button>
                    </div>
                  )}

                </div>
              </article>
            ))}
          </div>
        )}

        <div className="documents-register-footer">
          <div className="documents-page-size">
            <span>Show</span>

            <select
              value={pageSize}
              onChange={(event) => {
                setPageSize(Number(event.target.value))
                setCurrentPage(1)
              }}
            >
              <option value={10}>10</option>
              <option value={25}>25</option>
              <option value={50}>50</option>
            </select>

            <span>per page</span>
          </div>

          <div className="documents-pagination">
            <button
              type="button"
              disabled={currentPage === 1}
              onClick={() =>
                setCurrentPage((page) => Math.max(1, page - 1))
              }
            >
              ‹
            </button>

            {Array.from(
              { length: totalPages },
              (_, index) => index + 1
            )
              .slice(0, 5)
              .map((page) => (
                <button
                  type="button"
                  key={page}
                  onClick={() => setCurrentPage(page)}
                  style={
                    page === currentPage
                      ? {
                          display: 'inline-flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          width: '30px',
                          height: '30px',
                          padding: 0,
                          border: '1px solid #2563eb',
                          borderRadius: '5px',
                          background: '#2563eb',
                          color: '#ffffff',
                          fontSize: '10px',
                          fontWeight: 600,
                          opacity: 1,
                          visibility: 'visible',
                        }
                      : undefined
                  }
                >
                  {page}
                </button>
              ))}

            <button
              type="button"
              disabled={currentPage === totalPages}
              onClick={() =>
                setCurrentPage((page) =>
                  Math.min(totalPages, page + 1)
                )
              }
            >
              ›
            </button>
          </div>
        </div>
      </section>
    </main>
  )
}

function MinistryFileDetailPage({
  file,
  documents,
  onBack,
  onViewDocument,
}: {
  file: MinistryFileRecord | null
  documents: MinistryDocumentRecord[]
  onBack: () => void
  onViewDocument: (documentId: string) => void
}) {
  if (!file) {
    return (
      <main className="page-content">
        <div className="records-empty-state">
          <strong>Ministry file not found</strong>
          <p>The selected Ministry file could not be loaded.</p>
          <button
            type="button"
            className="secondary-button"
            onClick={onBack}
          >
            ← All Ministry Files
          </button>
        </div>
      </main>
    )
  }

  const fileDocuments = documents.filter(
    (document) => document.file_id === file.id
  )

  return (
    <main className="page-content">
      <div className="page-header">
        <div>
          <span className="eyebrow">MINISTRY FILE</span>
          <h1>{file.file_name}</h1>
          <p>{file.file_reference}</p>
        </div>

        <button
          type="button"
          className="secondary-button"
          onClick={onBack}
        >
          ← All Ministry Files
        </button>
      </div>

      <section className="file-detail-card">
        <div className="file-detail-header">
          <div>
            <span className="eyebrow">FILE INFORMATION</span>
            <h2>{file.file_name}</h2>
          </div>
        </div>

        <div className="file-detail-grid">
          <div>
            <span>Ministry File Reference</span>
            <strong>{file.file_reference}</strong>
          </div>

          <div>
            <span>Subject / Matter</span>
            <strong>{file.subject}</strong>
          </div>

          <div>
            <span>Current Location</span>
            <strong>{file.current_office}</strong>
          </div>

          <div>
            <span>Current Unit</span>
            <strong>{file.current_unit || '—'}</strong>
          </div>

          <div>
            <span>Current Assignee</span>
            <strong>{file.current_assignee || 'Unassigned'}</strong>
          </div>

          <div>
            <span>Created</span>
            <strong>
              {new Date(file.created_at).toLocaleString()}
            </strong>
          </div>

          <div>
            <span>Last Updated</span>
            <strong>
              {new Date(file.updated_at).toLocaleString()}
            </strong>
          </div>
        </div>
      </section>

      <section className="file-detail-card file-detail-documents">
        <div className="file-detail-section-header">
          <div>
            <span className="eyebrow">DOCUMENTS IN THIS FILE</span>
            <h2>Documents</h2>
          </div>

          <span className="file-detail-count">
            {fileDocuments.length}{' '}
            {fileDocuments.length === 1 ? 'document' : 'documents'}
          </span>
        </div>

        {fileDocuments.length === 0 ? (
          <div className="records-empty-state">
            <strong>No documents found</strong>
            <p>
              No registered documents are currently associated with this
              Ministry file.
            </p>
          </div>
        ) : (
          <div className="file-detail-document-list">
            {fileDocuments.map((document) => (
              <div
                className="file-detail-document-row file-detail-document-clickable"
                key={document.id}
                onClick={() => {
                  console.log('DOCUMENT ROW CLICKED:', document.id)
                  onViewDocument(document.id)
                }}
              >
                <div className="file-detail-document-icon">
                  {document.file_name
                    .split('.')
                    .pop()
                    ?.toUpperCase() || 'FILE'}
                </div>

                <div className="file-detail-document-main">
                  <strong>{document.file_name}</strong>

                  <span>
                    {document.document_id}
                    {' · '}
                    {document.document_type}
                  </span>

                  <span>{document.subject}</span>
                </div>

                <div className="file-detail-document-meta">
                  <span>Received</span>

                  <strong>
                    {new Date(
                      document.received_date
                    ).toLocaleDateString()}
                  </strong>
                </div>

                <div className="file-detail-document-status">
                  <span
                    className={
                      document.verified
                        ? 'document-verified-badge'
                        : 'document-pending-badge'
                    }
                  >
                    {document.verified ? 'Verified' : 'Pending'}
                  </span>
                </div>
              </div>
            ))}
          </div>
        )}
      </section>
    </main>
  )
}


function DocumentDetailPage({
  document,
  file,
  onBack,
  onVerify,
}: {
  document: MinistryDocumentRecord | null
  file: MinistryFileRecord | null
  onBack: () => void
  onVerify: (documentId: string) => Promise<void>
}) {
  const [isVerifying, setIsVerifying] = useState(false)
  const [verificationMessage, setVerificationMessage] = useState('')
  const [verificationError, setVerificationError] = useState(false)

  if (!document) {
    return (
      <main className="page-content">
        <div className="records-empty-state">
          <strong>Document not found</strong>
          <p>
            The selected document could not be loaded from Ministry records.
          </p>

          <button
            type="button"
            className="secondary-button"
            onClick={onBack}
          >
            ← Ministry File
          </button>
        </div>
      </main>
    )
  }

  return (
    <main className="page-content">
      <div className="page-header">
        <div>
          <span className="eyebrow">DOCUMENT</span>
          <h1>{document.file_name}</h1>
          <p>{document.document_id}</p>
        </div>

        <button
          type="button"
          className="secondary-button"
          onClick={onBack}
        >
          ← Ministry File
        </button>
      </div>

      <section className="document-detail-card">
        <div className="document-detail-header">
          <div>
            <span className="eyebrow">DOCUMENT INFORMATION</span>
            <h2>{document.file_name}</h2>
          </div>

          <span
            className={
              document.verified
                ? 'document-verified-badge'
                : 'document-pending-badge'
            }
          >
            {document.verified ? 'Verified' : 'Pending'}
          </span>
        </div>

        <div className="document-detail-grid">
          <div>
            <span>Document ID</span>
            <strong>{document.document_id}</strong>
          </div>

          <div>
            <span>Document Type</span>
            <strong>{document.document_type}</strong>
          </div>

          <div>
            <span>Document Title / File Name</span>
            <strong>{document.file_name}</strong>
          </div>

          <div>
            <span>Subject / Title</span>
            <strong>{document.subject}</strong>
          </div>

          <div>
            <span>Organization</span>
            <strong>
              {document.organization_name || 'No organization'}
            </strong>
          </div>

          <div>
            <span>Sender Reference</span>
            <strong>
              {document.sender_reference || 'Not provided'}
            </strong>
          </div>

          <div>
            <span>Received Date</span>
            <strong>
              {new Date(
                document.received_date
              ).toLocaleDateString()}
            </strong>
          </div>

          <div>
            <span>Created</span>
            <strong>
              {new Date(
                document.created_at
              ).toLocaleString()}
            </strong>
          </div>

          <div>
            <span>Verified</span>
            <strong>
              {document.verified_at
                ? new Date(
                    document.verified_at
                  ).toLocaleString()
                : 'Not verified'}
            </strong>
          </div>
        </div>
      </section>

      <section className="document-detail-card document-detail-file">
        <div className="document-detail-section-header">
          <div>
            <span className="eyebrow">MINISTRY FILE</span>
            <h2>
              {document.ministry_file_name}
            </h2>
          </div>
        </div>

        <div className="document-detail-file-grid">
          <div>
            <span>Ministry File Reference</span>
            <strong>{document.file_reference}</strong>
          </div>

          <div>
            <span>Current Location</span>
            <strong>
              {file?.current_office || 'Not available'}
            </strong>
          </div>

          <div>
            <span>Current Unit</span>
            <strong>
              {file?.current_unit || '—'}
            </strong>
          </div>
        </div>
      </section>

      <section className="document-detail-card">
        <div className="document-detail-section-header">
          <div>
            <span className="eyebrow">DOCUMENT ACTIONS</span>
            <h2>Available Actions</h2>
          </div>
        </div>

        <div className="document-detail-actions">
          {!document.verified_at && (
            <button
              type="button"
              className="secondary-button"
              disabled={isVerifying}
              onClick={async () => {
                setIsVerifying(true)
                setVerificationMessage('')
                setVerificationError(false)

                try {
                  await onVerify(document.document_id)
                  setVerificationMessage(
                    'Document verified successfully.'
                  )
                } catch (error) {
                  setVerificationError(true)
                  setVerificationMessage(
                    error instanceof Error
                      ? error.message
                      : 'Document verification failed.'
                  )
                } finally {
                  setIsVerifying(false)
                }
              }}
            >
              {isVerifying ? 'Verifying…' : 'Verify Document'}
            </button>
          )}

          <button
            type="button"
            className="secondary-button"
            onClick={() => {
              window.open(
                `http://localhost:4000/api/registry/documents/${document.document_id}/file`,
                '_blank',
                'noopener,noreferrer'
              )
            }}
          >
            View Document
          </button>

          <button
            type="button"
            className="secondary-button"
            onClick={onBack}
          >
            Open Ministry File
          </button>
        </div>

        {verificationMessage && (
          <p
            role="status"
            style={{
              color: verificationError ? '#b42318' : '#177245',
              marginTop: '12px',
            }}
          >
            {verificationMessage}
          </p>
        )}

        <p className="document-detail-note">
          Document viewing will be connected to Ministry document
          storage when file storage is implemented.
        </p>
      </section>
    </main>
  )
}

function LoginPage({
  onLogin,
}: {
  onLogin: (
    username: string,
    password: string
  ) => Promise<void>
}) {
  const [username, setUsername] = useState('')
  const [password, setPassword] = useState('')
  const [error, setError] = useState('')
  const [submitting, setSubmitting] = useState(false)

  const handleSubmit = async (
    event: import('react').FormEvent<HTMLFormElement>
  ) => {
    event.preventDefault()

    setError('')
    setSubmitting(true)

    try {
      await onLogin(username, password)
    } catch (error) {
      setError(
        error instanceof Error
          ? error.message
          : 'Login failed.'
      )
    } finally {
      setSubmitting(false)
    }
  }

  return (
    <main className="login-page">
      <div className="login-card">
        <div className="login-header">
          <p className="eyebrow">MYD DIGITAL SYSTEM</p>

          <h1>Sign in</h1>

          <p>
            Sign in with your Ministry account to continue.
          </p>
        </div>

        <form onSubmit={handleSubmit}>
          <label className="form-field">
            <span>Username</span>
            <input
              type="text"
              value={username}
              onChange={(event) =>
                setUsername(event.target.value)
              }
              autoComplete="username"
              required
            />
          </label>

          <label className="form-field">
            <span>Password</span>
            <input
              type="password"
              value={password}
              onChange={(event) =>
                setPassword(event.target.value)
              }
              autoComplete="current-password"
              required
            />
          </label>

          {error && (
            <div className="login-error">
              {error}
            </div>
          )}

          <button
            type="submit"
            disabled={submitting}
          >
            {submitting ? 'Signing in...' : 'Sign in'}
          </button>
        </form>
      </div>
    </main>
  )
}

function App() {
  const [authUser, setAuthUser] =
    useState<import('./auth/api').AuthUser | null>(null)

  const [authLoading, setAuthLoading] =
    useState(true)

  const [mobileMenuOpen, setMobileMenuOpen] = useState(false)

  useEffect(() => {
    const validateSession = async () => {
      const token = getSessionToken()

      if (!token) {
        setAuthLoading(false)
        return
      }

      try {
        const response = await fetch(
          'http://localhost:4000/api/auth/me',
          {
            headers: {
              Authorization: `Bearer ${token}`,
            },
          }
        )

        if (!response.ok) {
          clearSessionToken()
          setAuthUser(null)
          return
        }

        const data = await response.json()

        setAuthUser(data.user)
      } catch (error) {
        console.error(
          'Failed to validate authentication session:',
          error
        )

        clearSessionToken()
        setAuthUser(null)
      } finally {
        setAuthLoading(false)
      }
    }

    validateSession()
  }, [])

  const [currentPage, setCurrentPage] =
    useState<Page>('Dashboard')
  useEffect(() => {
    console.log('Current page:', currentPage)
  }, [currentPage])
  
  const [files, setFiles] = useState<MinistryFileRecord[]>([])
  const [documents, setDocuments] = useState<MinistryDocumentRecord[]>([])
  const [selectedFileId, setSelectedFileId] = useState<string | null>(null)
  const [selectedDocumentId, setSelectedDocumentId] =
    useState<string | null>(null)
  const [selectedMinistryMailId, setSelectedMinistryMailId] =
    useState<string | null>(null)
  
  const [intakeData, setIntakeData] =
    useState<IntakeData>({
      source: '',
      documentType: '',
      subject: '',
      senderReference: '',
      registrationType: 'Sender Reference',
      receivedDate: '',
      file: null,
    })

  useEffect(() => {
    const loadFiles = async () => {
      try {       
        const response = await fetch(
          'http://localhost:4000/api/registry/files',
          {
            headers: getAuthHeaders(),
          }
        )

        if (!response.ok) {
          throw new Error('Failed to load Ministry files.')
        }

        const data: MinistryFileRecord[] = await response.json()
        console.log('Registry files received by React:', data.length, data)
        setFiles(data)
      } catch (error) {
        console.error('Failed to load Ministry files:', error)
      }
    }

    const loadDocuments = async () => {
      try {        
        const response = await fetch(
          'http://localhost:4000/api/registry/documents',
          {
            headers: getAuthHeaders(),
          }
        )

        if (!response.ok) {
          throw new Error('Failed to load Ministry documents.')
        }

        const data: MinistryDocumentRecord[] = await response.json()
        console.log('Registry documents received by React:', data.length, data)
        setDocuments(data)
      } catch (error) {
        console.error('Failed to load Ministry documents:', error)
      }
    }

    loadFiles()
    loadDocuments()
  }, [])

  
  const handleVerifyDocument = async (documentId: string) => {
    const response = await fetch(
      `http://localhost:4000/api/registry/documents/${documentId}/verify`,
      {
        method: 'POST',
        headers: {
          ...getAuthHeaders(),
        },
      }
    )

    const result = await response.json().catch(() => null)

    if (!response.ok) {
      throw new Error(
        result?.message ||
          result?.error ||
          'Document verification failed.'
      )
    }

    const documentsResponse = await fetch(
      'http://localhost:4000/api/registry/documents'
    )

    if (!documentsResponse.ok) {
      throw new Error(
        'Verification succeeded, but the document list could not be refreshed. Reopen the document to check its status.'
      )
    }

    const documentsData: MinistryDocumentRecord[] =
      await documentsResponse.json()

    setDocuments(documentsData)
  }


  const handleCreateFile = async (
    file: MinistryFile,
    document: DocumentRecord
  ) => {
    try {
      const formData = new FormData()

      formData.append('fileReference', file.fileReference)
      formData.append('fileName', file.fileName)
      formData.append('subject', file.subject)

      formData.append('documentFileName', document.fileName)
      formData.append('documentType', document.documentType)
      formData.append('documentSubject', document.subject)

      console.log(
        'DOCUMENT ORGANIZATION BEING SUBMITTED:',
        document.organization
      )

      formData.append('documentOrganization', document.organization)
      formData.append(
        'senderReference',
        document.senderReference || ''
      )

      formData.append(
        'registrationType',
        document.registrationType
      )

      formData.append('receivedDate', document.receivedDate)
      formData.append(
        'performedBy',
        'Current Registry Officer'
      )

      if (!intakeData.file) {
        throw new Error('Document file is required.')
      }

      formData.append('document', intakeData.file)

      const response = await fetch(
        'http://localhost:4000/api/registry/files',
        {
          method: 'POST',
          headers: {
            ...getAuthHeaders(),
          },
          body: formData,
        }
      )

      if (!response.ok) {
        const errorData = await response.json().catch(() => null)

        throw new Error(
          errorData?.error ||
            'Failed to create Ministry file.'
        )
      }

      const result = await response.json()

      console.log('Registry record created:', result)

      const ministryMailId =
        result.document?.ministryMailId || null

      setSelectedMinistryMailId(ministryMailId)

      if (result.document?.id) {
        setSelectedDocumentId(result.document.id)
      }

      if (result.file?.id) {
        setSelectedFileId(result.file.id)
      }

      // Refresh Ministry files
      const filesResponse = await fetch(
        'http://localhost:4000/api/registry/files'
      )

      if (filesResponse.ok) {
        const filesData: MinistryFileRecord[] =
          await filesResponse.json()

        setFiles(filesData)
      }

      // Refresh Ministry documents
      const documentsResponse = await fetch(
        'http://localhost:4000/api/registry/documents'
      )

      if (documentsResponse.ok) {
        const documentsData: MinistryDocumentRecord[] =
          await documentsResponse.json()

        setDocuments(documentsData)
      }

    setCurrentPage('Filing Completion')
    } catch (error) {
      console.error('Registry submission failed:', error)

      window.alert(
        error instanceof Error
          ? error.message
          : 'Failed to create Ministry file.'
      )
    }
  }

  const handleAddDocumentToFile = async (
    fileId: string
  ) => {
    try {
      if (!intakeData.file) {
        throw new Error('Document file is required.')
      }

      const formData = new FormData()

      formData.append(
        'documentFileName',
        intakeData.file.name
      )

      formData.append(
        'documentType',
        intakeData.documentType
      )

      formData.append(
        'documentSubject',
        intakeData.subject
      )

      formData.append(
        'documentOrganization',
        intakeData.source
      )

      formData.append(
        'senderReference',
        intakeData.senderReference
      )

      formData.append(
        'registrationType',
        intakeData.registrationType
      )

      formData.append(
        'receivedDate',
        intakeData.receivedDate
      )

      formData.append(
        'performedBy',
        'Current Registry Officer'
      )

      formData.append(
        'document',
        intakeData.file
      )

      const response = await fetch(
        `http://localhost:4000/api/registry/files/${fileId}/documents`,
        {
          method: 'POST',
          headers: {
            ...getAuthHeaders(),
          },
          body: formData,
        }
      )

      if (!response.ok) {
        const errorData = await response.json().catch(() => null)

        throw new Error(
          errorData?.error ||
            'Failed to add document to Ministry file.'
        )
      }

      const result = await response.json()

      console.log(
        'Document added to existing Ministry file:',
        result
      )

      const ministryMailId =
        result.document?.ministryMailId || null

      setSelectedMinistryMailId(ministryMailId)

      if (result.document?.id) {
        setSelectedDocumentId(result.document.id)
      }

      if (result.document?.fileId) {
        setSelectedFileId(result.document.fileId)
      }

      // Refresh Ministry files
      const filesResponse = await fetch(
        'http://localhost:4000/api/registry/files'
      )

      if (filesResponse.ok) {
        const filesData: MinistryFileRecord[] =
          await filesResponse.json()

        setFiles(filesData)
      }

      // Refresh Ministry documents
      const documentsResponse = await fetch(
        'http://localhost:4000/api/registry/documents'
      )

      if (documentsResponse.ok) {
        const documentsData: MinistryDocumentRecord[] =
          await documentsResponse.json()

        setDocuments(documentsData)
      }

      setCurrentPage('Filing Completion')
      } catch (error) {
        console.error(
          'Adding document to existing Ministry file failed:',
          error
        )

      window.alert(
        error instanceof Error
          ? error.message
          : 'Failed to add document to Ministry file.'
      )
    }
  }

  const resetIntake = () => {
    setIntakeData({
      source: '',
      documentType: '',
      subject: '',
      senderReference: '',
      registrationType: 'Sender Reference',
      receivedDate: '',
      file: null,
    })

    setSelectedDocumentId(null)
    setSelectedFileId(null)
  }

  const renderPage = () => {
    switch (currentPage) {
      case 'Registry':
        return (
          <RegistryPage
            onNewIntake={() => setCurrentPage('New Intake')}
          />
        )

      case 'New Intake':
        return (
          <NewIntakePage
            data={intakeData}
            onChange={setIntakeData}
            onCancel={() => setCurrentPage('Registry')}
            onContinue={() => setCurrentPage('Document Verification')}
          />
        )

      case 'Document Verification':
        return (
          <DocumentVerificationPage
            data={intakeData}
            onBack={() => setCurrentPage('New Intake')}
            onConfirm={() => setCurrentPage('File Selection')}
          />
        )

      case 'File Selection':
        return (
          <FileSelectionPage
            data={intakeData}
            files={files}
            onBack={() => setCurrentPage('Document Verification')}
            onCreateNewFile={() => setCurrentPage('Create Ministry File')}
            onFileSelected={handleAddDocumentToFile}
          />
        )

      case 'Create Ministry File':
        return (
          <CreateMinistryFilePage
            data={intakeData}
            onBack={() => setCurrentPage('File Selection')}
            onCreateFile={handleCreateFile}
          />
        )

      case 'Ministerial Records':
        return (
          <MinisterialRecordsPage
            files={files}
            documents={documents}
            onViewAllFiles={() => setCurrentPage('All Ministry Files')}
            onViewFile={(fileId) => {
              setSelectedFileId(fileId)
              setCurrentPage('Ministry File Detail')
            }}
            onViewDocument={(documentId) => {
              setSelectedDocumentId(documentId)
              setCurrentPage('Document Detail')
            }}
            onViewAllDocuments={() => setCurrentPage('All Ministry Documents')}
          />
        )

      case 'All Ministry Files':
        return (
          <AllMinistryFilesPage
            files={files}
            onBack={() => setCurrentPage('Ministerial Records')}
            onViewFile={(fileId) => {
              setSelectedFileId(fileId)
              setCurrentPage('Ministry File Detail')
            }}
          />
        )

      case 'All Ministry Documents':
        return (
          <AllMinistryDocumentsPage
            documents={documents}
            onBack={() => setCurrentPage('Ministerial Records')}
            onViewDocument={(documentId) => {
              setSelectedDocumentId(documentId)
              setCurrentPage('Document Detail')
            }}
            onOpenFile={(fileId) => {
              setSelectedFileId(fileId)
              setCurrentPage('Ministry File Detail')
            }}
          />
        )

      case 'Ministry File Detail':
        return (
          <MinistryFileDetailPage
            file={files.find((item) => item.id === selectedFileId) || null}
            documents={documents}
            onBack={() => setCurrentPage('All Ministry Files')}
            onViewDocument={(documentId) => {
              setSelectedDocumentId(documentId)
              setCurrentPage('Document Detail')
            }}
          />
        )

      case 'Filing Completion':
        return (
          <FilingCompletionPage
            documentId={selectedDocumentId}
            fileId={selectedFileId}
            ministryMailId={selectedMinistryMailId}
            onBack={() => setCurrentPage('File to Ministry')}
            onViewDocument={(documentId) => {
              window.open(
                `http://localhost:4000/api/registry/documents/${documentId}/file`,
                '_blank',
                'noopener,noreferrer'
              )
            }}
            onOpenMinistryFile={() => {
              setCurrentPage('Ministry File Detail')
            }}
            onViewAllDocuments={() => {
              setCurrentPage('All Ministry Documents')
            }}
            onFileAnother={() => {
              resetIntake()
              setCurrentPage('Registry')
            }}
          />
        )

      case 'Document Detail':
        return (
          <DocumentDetailPage
            document={
              documents.find(
                (item) => item.id === selectedDocumentId
              ) || null
            }
            file={
              files.find(
                (item) =>
                  item.id ===
                  documents.find(
                    (item) => item.id === selectedDocumentId
                  )?.file_id
              ) || null
            }
            onBack={() => setCurrentPage('Ministry File Detail')}
            onVerify={handleVerifyDocument}
          />
        )
     
      case 'Dashboard':
        return (
          <DashboardPage
            onNewIntake={() => setCurrentPage('New Intake')}
            documents={documents}
          />
        )

      case 'User Management':
        return <UserManagementPage />

      default:
        return <PlaceholderPage title={currentPage} />
    }
  }

  if (authLoading) {
    return (
      <div className="auth-loading">
        <p>Loading Ministry Digital System...</p>
      </div>
    )
  }

  if (!authUser) {
    return (
      <LoginPage
        onLogin={async (username, password) => {
          const result = await login(username, password)

          setAuthUser(result.user)
        }}
      />
    )
  }

  return (
    <div className="app-shell">
      <aside className={`sidebar ${mobileMenuOpen ? 'mobile-open' : ''}`}>
        <button
          className="mobile-sidebar-close"
          type="button"
          aria-label="Close navigation"
          onClick={() => setMobileMenuOpen(false)}
        >
          ×
        </button>  
        
        <div className="brand">
          <img
            className="brand-logo"
            src="/ekiti-state-logo-cropped.png"
            alt="Ekiti State Government logo"
          />

          <div>
            <div className="brand-name">MYD Digital System</div>
            <div className="brand-subtitle">
              Ministry of Youth Development
            </div>
          </div>
        </div>

        <nav className="sidebar-nav" aria-label="Main navigation">          
          {navigation
            .map((group) => ({
              ...group,
              items: group.items.filter(
                (item) =>
                  item.label !== 'User Management' ||
                  authUser?.roleName === "Permanent Secretary's Office Officer"
              ),
            }))
            .filter((group) => group.items.length > 0)
            .map((group) => (

            <div className="nav-group" key={group.section}>
              <div className="nav-section-label">{group.section}</div>

              {group.items.map((item) => (
                <button
                  className={`nav-item ${
                    currentPage === item.label ? 'active' : ''
                  }`}
                  key={item.label}
                  type="button"
                  onClick={() => setCurrentPage(item.label)}
                >
                  <span className="nav-icon" aria-hidden="true">
                    {item.icon}
                  </span>

                  <span>{item.label}</span>
                </button>
              ))}
            </div>
          ))}
        </nav>

        <div className="sidebar-footer">
          <div className="system-status">
            <span className="status-dot" />
            <span>System operational</span>
          </div>
        </div>
      </aside>

      <main className="main-area">

        <header className="topbar">
          <button
            className="mobile-menu-button"
            type="button"
            aria-label="Open navigation"
            onClick={() => setMobileMenuOpen(true)}
          >
            ☰
          </button>

          <div className="mobile-brand">
            <img
              src="/ekiti-state-logo-cropped.png"
              alt="Ekiti State Government logo"
            />
            <span>MYD Digital System</span>
          </div>

          <div className="topbar-search">
            <span aria-hidden="true">⌕</span>

            <input
              type="search"
              placeholder="Search files, documents, matters..."
              aria-label="Global search"
            />

            <kbd>Ctrl K</kbd>
          </div>

          <div className="topbar-actions">

          <button
            className="icon-button"
            type="button"
            aria-label="Notifications"
          >
            <svg
              className="topbar-icon"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.8"
              strokeLinecap="round"
              strokeLinejoin="round"
              aria-hidden="true"
            >
              <path d="M18 8a6 6 0 0 0-12 0c0 7-3 7-3 9h18c0-2-3-2-3-9" />
              <path d="M10 21h4" />
            </svg>

            <span className="notification-dot" />
          </button>

          <button
            className="icon-button"
            type="button"
            aria-label="Toggle theme"
          >
            <svg
              className="topbar-icon"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.8"
              strokeLinecap="round"
              strokeLinejoin="round"
              aria-hidden="true"
            >
              <circle cx="12" cy="12" r="4" />
              <path d="M12 2v2" />
              <path d="M12 20v2" />
              <path d="m4.93 4.93 1.41 1.41" />
              <path d="m17.66 17.66 1.41 1.41" />
              <path d="M2 12h2" />
              <path d="M20 12h2" />
              <path d="m6.34 17.66-1.41 1.41" />
              <path d="m19.07 4.93-1.41 1.41" />
            </svg>
          </button>
            <button className="user-menu" type="button">
              <span className="avatar">
                {(authUser?.fullName || authUser?.username || 'U')
                  .split(/\s+/)
                  .filter(Boolean)
                  .slice(0, 2)
                  .map((part) => part[0])
                  .join('')
                  .toUpperCase()}
              </span>

              <span className="user-details">
                <strong>{authUser?.fullName || authUser?.username || 'User'}</strong>
                <small>{authUser?.roleName || 'Authenticated User'}</small>
              </span>

              <span className="chevron">⌄</span>
            </button>
          </div>
        </header>

        <section className="content">{renderPage()}</section>
      </main>
    </div>
  )
}

function DashboardPage({
  onNewIntake,
  documents,
}: {
  onNewIntake: () => void
  documents: MinistryDocumentRecord[]
}) {
  const now = new Date()

  const incomingToday = documents.filter((document) => {
    const receivedDate = new Date(document.received_date)

    return (
      receivedDate.getFullYear() === now.getFullYear() &&
      receivedDate.getMonth() === now.getMonth() &&
      receivedDate.getDate() === now.getDate()
    )
  }).length

  const pendingVerification = documents.filter(
    (document) => !document.verified
  ).length

  const registeredThisMonth = documents.filter((document) => {
    const createdDate = new Date(document.created_at)

    return (
      createdDate.getFullYear() === now.getFullYear() &&
      createdDate.getMonth() === now.getMonth()
    )
  }).length

  const dashboardDate = now.toLocaleDateString('en-GB', {
    weekday: 'long',
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  })

  const dashboardTime = now.toLocaleTimeString('en-US', {
    hour: 'numeric',
    minute: '2-digit',
  })

  return (
    <>
      <div className="page-heading dashboard-heading">
        <div>
          <p className="eyebrow">WELCOME BACK,</p>

          <h1>Ministry Dashboard</h1>

          <p className="page-description">
            Overview of incoming documents, registrations and routing.
          </p>
        </div>

        <div className="dashboard-actions">
          <div className="dashboard-datetime">
            <span>{dashboardDate}</span>
            <strong>{dashboardTime}</strong>
          </div>

          <button className="primary-button" type="button" onClick={onNewIntake}>
            + New Intake
          </button>
        </div>
      </div>

      <div className="stats-grid">
        <StatCard
          label="Incoming Today"
          value={String(incomingToday)}
          meta="+6 from yesterday"
          icon="▣"
        />

        <StatCard
          label="Pending Verification"
          value={String(pendingVerification)}
          meta="Requires attention"
          icon="✓"
        />

        <StatCard
          label="Awaiting Receipt"
          value="5"
          meta="Currently in transit"
          icon="➤"
        />

        <StatCard
          label="Registered This Month"
          value={String(registeredThisMonth)}
          meta="Registered by Registry"
          icon="▤"
        />
      </div>

      <div className="dashboard-grid">
        <section className="panel">
          <div className="panel-header">
            <div className="panel-title-group">
              <div className="panel-icon" aria-hidden="true">
                ▤
              </div>

              <div>
                <h2>Recent Intake</h2>
                <p>Documents recently received by Registry.</p>
              </div>
            </div>

            <button className="text-button" type="button">
              View all →
            </button>
          </div>

          <div className="table-wrapper">
            <table>
              <thead>
                <tr>
                  <th>Document</th>
                  <th>Organization</th>
                  <th>Received</th>
                  <th>Status</th>
                </tr>
              </thead>

              <tbody>
                <TableRow
                  title="Funding Proposal"
                  id="DOC-2026-00482"
                  organization="Youth Enterprise Initiative"
                  time="08:42 AM"
                  status="Pending Review"
                  statusClass="pending"
                />

                <TableRow
                  title="Programme Report"
                  id="DOC-2026-00481"
                  organization="National Youth Council"
                  time="08:16 AM"
                  status="Assigned"
                  statusClass="assigned"
                />

                <TableRow
                  title="Official Invitation"
                  id="DOC-2026-00480"
                  organization="Federal Ministry of Education"
                  time="07:53 AM"
                  status="Received"
                  statusClass="received"
                />

                <TableRow
                  title="Request for Support"
                  id="DOC-2026-00479"
                  organization="State Youth Forum"
                  time="07:31 AM"
                  status="Pending Review"
                  statusClass="pending"
                />
              </tbody>
            </table>
          </div>
        </section>

        <ActivityPanel />
      </div>
    </>
  )
}

function RegistryPage({
  onNewIntake,
}: {
  onNewIntake: () => void
}) {
  return (
    <>
      <div className="page-heading">
        <div>
          <p className="eyebrow">WORK / REGISTRY</p>
          <h1>Registry</h1>

          <p className="page-description">
            Receive, register, verify and route Ministry documents.
          </p>
        </div>

        <button className="primary-button" type="button" onClick={onNewIntake}>
          + New Intake
        </button>
      </div>

      <div className="stats-grid">
        <StatCard
          label="Unprocessed Intake"
          value="12"
          meta="Requires review"
          icon="▣"
        />
        <StatCard
          label="Awaiting Verification"
          value="8"
          meta="In Registry"
          icon="✓"
        />
        <StatCard
          label="Awaiting Receipt"
          value="5"
          meta="In transit"
          icon="➤"
        />
        <StatCard
          label="Registered Today"
          value="18"
          meta="Completed registrations"
          icon="▤"
        />
      </div>

      <section className="panel">
        <div className="panel-header">
          <div>
            <h2>Registry Queue</h2>
            <p>Documents currently requiring Registry action.</p>
          </div>

          <button className="text-button" type="button">
            View records
          </button>
        </div>

        <div className="table-wrapper">
          <table>
            <thead>
              <tr>
                <th>Document</th>
                <th>Source</th>
                <th>Received</th>
                <th>Current Stage</th>
                <th>Action</th>
              </tr>
            </thead>

            <tbody>
              <tr>
                <td>
                  <strong>Funding Proposal</strong>
                  <small>DOC-2026-00482</small>
                </td>

                <td>Youth Enterprise Initiative</td>
                <td>Today, 08:42 AM</td>

                <td>
                  <span className="status-badge pending">
                    Verification
                  </span>
                </td>

                <td>
                  <button className="row-action" type="button">
                    Open
                  </button>
                </td>
              </tr>

              <tr>
                <td>
                  <strong>Programme Report</strong>
                  <small>DOC-2026-00481</small>
                </td>

                <td>National Youth Council</td>
                <td>Today, 08:16 AM</td>

                <td>
                  <span className="status-badge assigned">
                    Ready to Route
                  </span>
                </td>

                <td>
                  <button className="row-action" type="button">
                    Open
                  </button>
                </td>
              </tr>

              <tr>
                <td>
                  <strong>Official Invitation</strong>
                  <small>DOC-2026-00480</small>
                </td>

                <td>Federal Ministry of Education</td>
                <td>Today, 07:53 AM</td>

                <td>
                  <span className="status-badge received">
                    Registered
                  </span>
                </td>

                <td>
                  <button className="row-action" type="button">
                    Open
                  </button>
                </td>
              </tr>
            </tbody>
          </table>
        </div>
      </section>
    </>
  )
}

type ManagedUser = {
  id: string
  full_name: string
  username: string
  email: string | null
  is_active: boolean
  created_at: string
  last_login_at: string | null
  office_id: string
  office_name: string
  role_id: string
  role_name: string
}

type UserManagementOptions = {
  offices: {
    id: string
    name: string
    office_type: string
  }[]
  roles: {
    id: string
    name: string
  }[]
}

type CreateUserForm = {
  fullName: string
  username: string
  email: string
  password: string
  officeId: string
  roleId: string
}

function UserManagementPage() {
  const [users, setUsers] = useState<ManagedUser[]>([])
  const [loading, setLoading] = useState(true)
  const [error, setError] = useState('')

  const [options, setOptions] = useState<UserManagementOptions>({
    offices: [],
    roles: [],
  })
  const [optionsLoading, setOptionsLoading] = useState(true)
  const [creating, setCreating] = useState(false)
  const [success, setSuccess] = useState('')
  const [form, setForm] = useState<CreateUserForm>({
    fullName: '',
    username: '',
    email: '',
    password: '',
    officeId: '',
    roleId: '',
  })

  useEffect(() => {
    let cancelled = false

    async function loadUsers() {
      setLoading(true)
      setError('')

      try {
        const response = await fetch(
          'http://localhost:4000/api/users',
          { headers: getAuthHeaders() }
        )

        const data = await response.json().catch(() => null)

        if (!response.ok) {
          throw new Error(
            data?.error || 'Failed to load user accounts.'
          )
        }

        if (!cancelled) {
          setUsers(data.users ?? [])
        }
      } catch (err) {
        if (!cancelled) {
          setError(
            err instanceof Error
              ? err.message
              : 'Failed to load user accounts.'
          )
        }
      } finally {
        if (!cancelled) {
          setLoading(false)
        }
      }
    }

    void loadUsers()

    return () => {
      cancelled = true
    }
  }, [])

  useEffect(() => {
    let cancelled = false

    async function loadOptions() {
      setOptionsLoading(true)

      try {
        const response = await fetch(
          'http://localhost:4000/api/users/options',
          { headers: getAuthHeaders() }
        )

        const data = await response.json().catch(() => null)

        if (!response.ok) {
          throw new Error(
            data?.error || 'Failed to load office and role options.'
          )
        }

        if (!cancelled) {
          const loadedOptions: UserManagementOptions = {
            offices: data.offices ?? [],
            roles: data.roles ?? [],
          }

          setOptions(loadedOptions)
          setForm((current) => ({
            ...current,
            officeId: current.officeId || loadedOptions.offices[0]?.id || '',
            roleId: current.roleId || loadedOptions.roles[0]?.id || '',
          }))
        }
      } catch (err) {
        if (!cancelled) {
          setError(
            err instanceof Error
              ? err.message
              : 'Failed to load office and role options.'
          )
        }
      } finally {
        if (!cancelled) {
          setOptionsLoading(false)
        }
      }
    }

    void loadOptions()

    return () => {
      cancelled = true
    }
  }, [])

  async function handleCreateUser(
    event: React.FormEvent<HTMLFormElement>
  ) {
    event.preventDefault()
    setCreating(true)
    setError('')
    setSuccess('')

    try {
      const response = await fetch(
        'http://localhost:4000/api/users',
        {
          method: 'POST',
          headers: {
            ...getAuthHeaders(),
            'Content-Type': 'application/json',
          },
          body: JSON.stringify({
            ...form,
            email: form.email.trim() || null,
          }),
        }
      )

      const data = await response.json().catch(() => null)

      if (!response.ok) {
        throw new Error(
          data?.error || 'Failed to create the user account.'
        )
      }

      setSuccess(
        `Account created successfully for ${data.user.full_name}.`
      )

      setForm((current) => ({
        ...current,
        fullName: '',
        username: '',
        email: '',
        password: '',
      }))

      const usersResponse = await fetch(
        'http://localhost:4000/api/users',
        { headers: getAuthHeaders() }
      )

      const usersData = await usersResponse.json().catch(() => null)

      if (usersResponse.ok) {
        setUsers(usersData.users ?? [])
      }
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : 'Failed to create the user account.'
      )
    } finally {
      setCreating(false)
    }
  }

  return (
    <section className="page-section">
      <section className="panel">
        <div className="panel-header">
          <div>
            <h2>Create staff account</h2>
            <p>
              Create an individual account with an assigned office and system role.
            </p>
          </div>
        </div>

        <form onSubmit={handleCreateUser}>
          <div className="form-grid">
            <label className="form-field">
              <span>Full name</span>
              <input
                type="text"
                required
                value={form.fullName}
                onChange={(event) =>
                  setForm({ ...form, fullName: event.target.value })
                }
                placeholder="Enter staff member's full name"
              />
            </label>

            <label className="form-field">
              <span>Username / staff ID</span>
              <input
                type="text"
                required
                minLength={3}
                maxLength={50}
                pattern="[a-zA-Z0-9._-]+"
                value={form.username}
                onChange={(event) =>
                  setForm({ ...form, username: event.target.value })
                }
                placeholder="Enter username or staff ID"
              />
            </label>

            <label className="form-field">
              <span>Email address (optional)</span>              
              <input
                type="email"
                value={form.email}
                onChange={(event) =>
                  setForm({ ...form, email: event.target.value })
                }
                placeholder="staff@example.com"
              />
            </label>

            <label className="form-field">
              <span>Initial password</span>              
              <input
                type="password"
                required
                minLength={12}
                autoComplete="new-password"
                value={form.password}
                onChange={(event) =>
                  setForm({ ...form, password: event.target.value })
                }
                placeholder="At least 12 characters"
              />
            </label>

            <label className="form-field">
              <span>Office / department / unit</span>              
              <select
                required
                value={form.officeId}
                disabled={optionsLoading || options.offices.length === 0}
                onChange={(event) =>
                  setForm({ ...form, officeId: event.target.value })
                }
              >
                <option value="">Select an office</option>
                {options.offices.map((office) => (
                  <option key={office.id} value={office.id}>
                    {office.name} ({office.office_type})
                  </option>
                ))}
              </select>
            </label>

            <label className="form-field">
              <span>System role</span>
              <select
                required
                value={form.roleId}
                disabled={optionsLoading || options.roles.length === 0}
                onChange={(event) =>
                  setForm({ ...form, roleId: event.target.value })
                }
              >
                <option value="">Select a role</option>
                {options.roles.map((role) => (
                  <option key={role.id} value={role.id}>
                    {role.name}
                  </option>
                ))}
              </select>
            </label>
          </div>

          {optionsLoading && <p>Loading office and role options...</p>}

          {!optionsLoading &&
            (options.offices.length === 0 || options.roles.length === 0) && (
              <p role="alert">
                Office or role options are unavailable. Check the options-loading error before creating an account.
              </p>
            )}

          <div className="intake-actions">
            <button type="submit" disabled={creating || optionsLoading}>
              {creating ? 'Creating account...' : 'Create account'}
            </button>
          </div>
        </form>
      </section>

      {success && <p role="status">{success}</p>}
      {error && <p role="alert">{error}</p>}

      <div className="page-heading">
        <div>
          <p className="eyebrow">SYSTEM / ADMINISTRATION</p>
          <h1>User Management</h1>
          <p>Manage ministry staff accounts and their access.</p>
        </div>
      </div>

      <section className="panel">
        <div className="panel-header">
          <div>
            <h2>Ministry user accounts</h2>
            <p>Staff accounts registered in the digital system.</p>
          </div>
          <span>{users.length} accounts</span>
        </div>

        {loading && <p>Loading user accounts...</p>}

        {!loading && error && (
          <p role="alert">{error}</p>
        )}

        {!loading && !error && users.length === 0 && (
          <p>No user accounts were found.</p>
        )}

        {!loading && !error && users.length > 0 && (
          <div className="table-container">
            <table>
              <thead>
                <tr>
                  <th>Staff member</th>
                  <th>Username</th>
                  <th>Office</th>
                  <th>Role</th>
                  <th>Account</th>
                  <th>Last login</th>
                </tr>
              </thead>
              <tbody>
                {users.map((user) => (
                  <tr key={user.id}>
                    <td>{user.full_name}</td>
                    <td>{user.username}</td>
                    <td>{user.office_name}</td>
                    <td>{user.role_name}</td>
                    <td>{user.is_active ? 'Active' : 'Inactive'}</td>
                    <td>
                      {user.last_login_at
                        ? new Date(user.last_login_at).toLocaleString()
                        : 'Never'}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </section>
  )
}

function PlaceholderPage({ title }: { title: string }) {
  return (
    <div className="empty-state">
      <p className="eyebrow">MYD DIGITAL SYSTEM</p>
      <h1>{title}</h1>
      <p>
        This workspace will be implemented as part of the CDS UX build.
      </p>
    </div>
  )
}

function StatCard({
  label,
  value,
  meta,
  icon,
  onClick,
}: {
  label: string
  value: string
  meta: string
  icon: string
  onClick?: () => void
}) {
  return (
    <div className="stat-card">
      <div className="stat-card-top">
        <div className="stat-icon">
          {icon}
        </div>

        <span className="stat-label">{label}</span>

        <button
          className="stat-arrow"
          type="button"
          aria-label={`Open ${label}`}
          onClick={onClick}
        >
          →
        </button>
      </div>

      <strong className="stat-value">{value}</strong>

      <span className="stat-meta">{meta}</span>
    </div>
  )
}

function TableRow({
  title,
  id,
  organization,
  time,
  status,
  statusClass,
}: {
  title: string
  id: string
  organization: string
  time: string
  status: string
  statusClass: string
}) {
  return (
    <tr>
      <td>
        <div className="table-document">
          <div className="table-document-icon" aria-hidden="true">
            ▤
          </div>

          <div className="table-document-info">
            <strong>{title}</strong>
            <small>{id}</small>
          </div>
        </div>
      </td>

      <td>{organization}</td>
      <td>{time}</td>

      <td>
        <span className={`status-badge ${statusClass}`}>{status}</span>
      </td>
    </tr>
  )
}

function ActivityPanel() {
  return (
    <section className="panel activity-panel">
      <div className="panel-header">
        <div className="panel-title-group">
          <div className="panel-icon activity-icon" aria-hidden="true">
            ◷
          </div>

          <div>
            <h2>Recent Activity</h2>
            <p>Latest workflow movement.</p>
          </div>
        </div>
      </div>

      <div className="activity-list">
        <Activity
          title="Document received"
          description="Funding Proposal entered Registry."
          time="8 minutes ago"
          icon="document"
          iconClass="blue"
        />

        <Activity
          title="Document forwarded"
          description="Programme Report sent to Youth Development."
          time="24 minutes ago"
          icon="forward"
          iconClass="orange"
        />

        <Activity
          title="File created"
          description="New matter registered by Registry."
          time="41 minutes ago"
          icon="file"
          iconClass="green"
        />

        <Activity
          title="Document received"
          description="Official Invitation entered Registry."
          time="57 minutes ago"
          icon="document"
          iconClass="blue"
        />
      </div>
    </section>
  )
}

function Activity({
  title,
  description,
  time,
  icon,
  iconClass,
}: {
  title: string
  description: string
  time: string
  icon: 'document' | 'forward' | 'file'
  iconClass: 'blue' | 'orange' | 'green'
}) {
  return (
    <div className="activity-item">
      <span className="activity-marker" />

      <div className={`activity-icon ${iconClass}`}>
        {icon === 'document' && (
          <svg
            width="18"
            height="18"
            viewBox="0 0 24 24"
            fill="none"
            aria-hidden="true"
          >
            <path
              d="M6 3.5h8l4 4V20.5H6V3.5Z"
              stroke="currentColor"
              strokeWidth="1.8"
              strokeLinejoin="round"
            />
            <path
              d="M14 3.5v4h4M9 12h6M9 15.5h6"
              stroke="currentColor"
              strokeWidth="1.8"
              strokeLinecap="round"
            />
          </svg>
        )}

        {icon === 'forward' && (
          <svg
            width="18"
            height="18"
            viewBox="0 0 24 24"
            fill="none"
            aria-hidden="true"
          >
            <path
              d="M4 12h13"
              stroke="currentColor"
              strokeWidth="1.8"
              strokeLinecap="round"
            />
            <path
              d="m13 6 6 6-6 6"
              stroke="currentColor"
              strokeWidth="1.8"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        )}

        {icon === 'file' && (
          <svg
            width="18"
            height="18"
            viewBox="0 0 24 24"
            fill="none"
            aria-hidden="true"
          >
            <path
              d="M4 7h6l2 2h8v10H4V7Z"
              fill="currentColor"
            />
          </svg>
        )}
      </div>

      <div className="activity-content">
        <strong>{title}</strong>
        <p>{description}</p>
        <small>{time}</small>
      </div>
    </div>
  )
}

function NewIntakePage({
  data,
  onChange,
  onCancel,
  onContinue,
}: {
  data: IntakeData
  onChange: (data: IntakeData) => void
  onCancel: () => void
  onContinue: () => void
}) {

    const [errors, setErrors] = useState<Record<string, string>>({})
    const [isDragging, setIsDragging] = useState(false)

    useEffect(() => {
      const preventBrowserFileDrop = (event: DragEvent) => {
        event.preventDefault()
      }

      window.addEventListener('dragover', preventBrowserFileDrop)
      window.addEventListener('drop', preventBrowserFileDrop)

      return () => {
        window.removeEventListener('dragover', preventBrowserFileDrop)
        window.removeEventListener('drop', preventBrowserFileDrop)
      }
    }, [])

    const validateAndContinue = () => {
      const newErrors: Record<string, string> = {}

      if (!data.source.trim()) {
        newErrors.source = 'Source / Organization is required.'
      }

      if (!data.documentType) {
        newErrors.documentType = 'Document Type is required.'
      }

      if (!data.subject.trim()) {
        newErrors.subject = 'Subject / Title is required.'
      }

      if (!data.receivedDate) {
        newErrors.receivedDate = 'Received Date is required.'
      }

      if (!data.file) {
        newErrors.file = 'A document must be uploaded.'
      }

      if (Object.keys(newErrors).length > 0) {
        setErrors(newErrors)
        return
      }

      setErrors({})
      onContinue()
    }

  return (
    <>
      <div className="page-heading">
        <div>
          <p className="eyebrow">REGISTRY / NEW INTAKE</p>

          <h1>Receive Document</h1>

          <p className="page-description">
            Capture a new document before verification and registration.
          </p>
        </div>
      </div>

      <section className="intake-panel">
        <div className="intake-section">
          <h2>Document</h2>

          <p className="section-description">
            Upload or attach the document received by Registry.
          </p>

          {data.file ? (
            <div
              className={`upload-zone selected-file ${
                isDragging ? 'drag-active' : ''
              }`}
              onDragOver={(event) => {
                event.preventDefault()
                event.stopPropagation()
                setIsDragging(true)
              }}
              onDragEnter={(event) => {
                event.preventDefault()
                event.stopPropagation()
                setIsDragging(true)
              }}
              onDragLeave={(event) => {
                event.preventDefault()
                event.stopPropagation()
                setIsDragging(false)
              }}
              onDrop={(event) => {
                event.preventDefault()
                event.stopPropagation()
                setIsDragging(false)

                const file = event.dataTransfer.files?.[0] ?? null

                if (!file) return

                onChange({
                  ...data,
                  file,
                })
              }}
            >
              <div className="selected-file-icon">✓</div>

              <div className="selected-file-info">
                <strong>{data.file.name}</strong>

                <span>
                  {(data.file.size / 1024).toFixed(1)} KB
                </span>
              </div>

              <label
                htmlFor="document-upload"
                className="replace-file-button"
              >
                Replace
              </label>

              <input
                id="document-upload"
                type="file"
                hidden
                accept=".pdf,.doc,.docx,.jpg,.jpeg,.png"
                onChange={(event) => {
                  const file = event.target.files?.[0] ?? null

                  onChange({
                    ...data,
                    file,
                  })
                }}
              />
            </div>
          ) : (
            <div
              className={`upload-zone ${
                isDragging ? 'drag-active' : ''
              }`}
              onClick={() => {
                document.getElementById('document-upload')?.click()
              }}
              onDragEnter={(event) => {
                event.preventDefault()
                event.stopPropagation()

                if (event.dataTransfer.types.includes('Files')) {
                  setIsDragging(true)
                }
              }}
              onDragOver={(event) => {
                event.preventDefault()
                event.stopPropagation()

                if (event.dataTransfer.types.includes('Files')) {
                  event.dataTransfer.dropEffect = 'copy'
                  setIsDragging(true)
                }
              }}
              onDragLeave={(event) => {
                event.preventDefault()
                event.stopPropagation()

                setIsDragging(false)
              }}
              onDrop={(event) => {
                event.preventDefault()
                event.stopPropagation()

                setIsDragging(false)

                const file = event.dataTransfer.files?.[0] ?? null

                if (!file) return

                onChange({
                  ...data,
                  file,
                })
              }}
            >
              <input
                id="document-upload"
                type="file"
                hidden
                accept=".pdf,.doc,.docx,.jpg,.jpeg,.png"
                onChange={(event) => {
                  const file = event.target.files?.[0] ?? null

                  onChange({
                    ...data,
                    file,
                  })
                }}
              />

              <span className="upload-icon">↑</span>

              <strong>Upload document</strong>

              <span>
                Drag and drop a file here, or click to browse.
              </span>

              <small>PDF, DOCX, JPG or PNG</small>
            </div>
          )}

          {errors.file && (
            <small className="field-error">{errors.file}</small>
          )}
        </div>

        <div className="intake-section">
          <h2>Document Information</h2>

          <p className="section-description">
            Record the information available at intake.
          </p>

          <div className="form-grid">
            <label className="form-field">
              <span>Source / Organization</span>

              <input
                type="text"
                value={data.source}
                onChange={(event) =>
                  onChange({
                    ...data,
                    source: event.target.value,
                  })
                }
                placeholder="Enter organization name"
              />

              {errors.source && (
                <small className="field-error">{errors.source}</small>
              )}

            </label>

            <label className="form-field">
              <span>Document Type</span>

              <select
                value={data.documentType}
                onChange={(event) =>
                  onChange({
                    ...data,
                    documentType: event.target.value,
                  })
                }
              >
                <option value="" disabled>
                  Select document type
                </option>

                <option>Letter</option>
                <option>Memo</option>
                <option>Proposal</option>
                <option>Report</option>
                <option>Application</option>
                <option>Invitation</option>
                <option>Complaint</option>
                <option>Other</option>
              </select>

              {errors.documentType && (
                <small className="field-error">{errors.documentType}</small>
              )}
            </label>

            <label className="form-field full-width">
              <span>Subject / Title</span>

              <input
                type="text"
                value={data.subject}
                onChange={(event) =>
                  onChange({
                    ...data,
                    subject: event.target.value,
                  })
                }
                placeholder="Enter document subject or title"
              />

              {errors.subject && (
                <small className="field-error">{errors.subject}</small>
              )}
            </label>

            <div className="form-field full-width">
              <div
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  gap: '12px',
                }}
              >
                <div>
                  <span>Original / Sender Reference</span>
                  <small>Optional</small>
                </div>

                <button
                  type="button"
                  className="text-button"
                  onClick={() =>
                    onChange({
                      ...data,
                      registrationType:
                        data.registrationType === 'Mail'
                          ? 'Sender Reference'
                          : 'Mail',
                      senderReference:
                        data.registrationType === 'Mail'
                          ? data.senderReference
                          : '',
                    })
                  }
                >
                  {data.registrationType === 'Mail'
                    ? 'Use Sender Reference'
                    : 'Mark as Mail'}
                </button>
              </div>

              {data.registrationType === 'Mail' ? (
                <div
                  style={{
                    marginTop: '8px',
                    padding: '10px 12px',
                    border: '1px solid #dbe4f0',
                    borderRadius: '6px',
                    background: '#f8fafc',
                    fontSize: '12px',
                    color: '#64748b',
                  }}
                >
                  This document will be registered as Ministry Mail.
                  A Ministry Mail ID will be generated automatically when
                  the document is filed.
                </div>
              ) : (
                <>
                  <input
                    id="sender-reference"
                    type="text"
                    value={data.senderReference}
                    onChange={(event) =>
                      onChange({
                        ...data,
                        senderReference: event.target.value,
                      })
                    }
                    placeholder="Enter the reference exactly as received"
                  />

                  <small>
                    Enter the sender's original reference number.
                  </small>
                </>
              )}
            </div>

            <label className="form-field">
              <span>Received Date</span>

              <input
                type="date"
                value={data.receivedDate}
                onChange={(event) =>
                  onChange({
                    ...data,
                    receivedDate: event.target.value,
                  })
                }
              />

              {errors.receivedDate && (
                <small className="field-error">{errors.receivedDate}</small>
              )}
            </label>
          </div>
        </div>

        <div className="intake-actions">
          <button
            className="secondary-button"
            type="button"
            onClick={onCancel}
          >
            Cancel
          </button>

          <button
            className="primary-button"
            type="button"
            onClick={validateAndContinue}
          >
            Continue to Verification
          </button>
        </div>
      </section>
    </>
  )
}

function DocumentVerificationPage({
  data,
  onBack,
  onConfirm,
}: {
  data: IntakeData
  onBack: () => void
  onConfirm: () => void
}) {
  const [filePreviewUrl, setFilePreviewUrl] = useState<string | null>(null)
  const docxPreviewRef = useRef<HTMLDivElement | null>(null)
  const expandedDocxPreviewRef = useRef<HTMLDivElement | null>(null)
  const [zoom, setZoom] = useState(100)
  const [isViewerExpanded, setIsViewerExpanded] = useState(false)

  const handlePrint = async () => {
    if (!data.file) return

    const printWindow = window.open('', '_blank', 'width=1200,height=900')

    if (!printWindow) {
      alert('Unable to open the print window. Please allow pop-ups for this site.')
      return
    }

    const fileType = data.file.type

    if (fileType === 'application/pdf') {
      const url = URL.createObjectURL(data.file)

      printWindow.document.write(`
        <!DOCTYPE html>
        <html>
          <head>
            <title>${data.file.name}</title>
            <style>
              html,
              body {
                margin: 0;
                padding: 0;
                width: 100%;
                height: 100%;
                overflow: hidden;
              }

              iframe {
                width: 100%;
                height: 100%;
                border: 0;
              }
            </style>
          </head>
          <body>
            <iframe src="${url}"></iframe>
          </body>
        </html>
      `)

      printWindow.document.close()

      printWindow.addEventListener('load', () => {
        setTimeout(() => {
          printWindow.focus()
          printWindow.print()

          setTimeout(() => {
            URL.revokeObjectURL(url)
          }, 60000)
        }, 1000)
      })

      return
    }

    if (fileType.startsWith('image/')) {
      const url = URL.createObjectURL(data.file)

      printWindow.document.write(`
        <!DOCTYPE html>
        <html>
          <head>
            <title>${data.file.name}</title>
            <style>
              @page {
                margin: 0;
              }

              html,
              body {
                margin: 0;
                padding: 0;
                width: 100%;
                min-height: 100%;
              }

              body {
                display: flex;
                align-items: center;
                justify-content: center;
              }

              img {
                display: block;
                max-width: 100%;
                max-height: 100vh;
                width: auto;
                height: auto;
                object-fit: contain;
              }
            </style>
          </head>
          <body>
            <img src="${url}" alt="${data.file.name}" />
          </body>
        </html>
      `)

      printWindow.document.close()

      const image = printWindow.document.querySelector('img')

      if (image) {
        image.addEventListener('load', () => {
          setTimeout(() => {
            printWindow.focus()
            printWindow.print()

            setTimeout(() => {
              URL.revokeObjectURL(url)
            }, 60000)
          }, 300)
        })
      }

      return
    }

    if (
      fileType ===
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    ) {
      printWindow.document.write(`
        <!DOCTYPE html>
        <html>
          <head>
            <title>${data.file.name}</title>
            <style>
              @page {
                margin: 0;
              }

              html,
              body {
                margin: 0;
                padding: 0;
                background: white;
              }

              body {
                width: 100%;
              }

              .print-document {
                width: 100%;
              }

              .docx-wrapper {
                background: white !important;
                padding: 0 !important;
                margin: 0 !important;
              }

              .docx {
                margin: 0 auto !important;
                box-shadow: none !important;
              }

              @media print {
                .docx-wrapper {
                  background: white !important;
                }
              }
            </style>
          </head>

          <body>
            <div id="print-document" class="print-document"></div>
          </body>
        </html>
      `)

      printWindow.document.close()

      const container = printWindow.document.getElementById(
        'print-document'
      )

      if (!container) {
        printWindow.close()
        return
      }

      try {
        await renderAsync(
          data.file,
          container,
          printWindow.document.head,
          {
            className: 'docx',
            inWrapper: true,
            breakPages: true,
          }
        )

        setTimeout(() => {
          printWindow.focus()
          printWindow.print()

          setTimeout(() => {
            printWindow.close()
          }, 1000)
        }, 500)
      } catch (error) {
        console.error('DOCX print preparation failed:', error)

        printWindow.document.body.innerHTML = `
          <div style="
            padding: 40px;
            font-family: Arial, sans-serif;
          ">
            <strong>Unable to prepare this document for printing.</strong>
            <p>Please use Open to open the original document and print it from there.</p>
          </div>
        `
      }

      return
    }

    printWindow.document.write(`
      <!DOCTYPE html>
      <html>
        <head>
          <title>${data.file.name}</title>
        </head>
        <body>
          <p>Printing is not available for this file type.</p>
        </body>
      </html>
    `)

    printWindow.document.close()
  }

  useEffect(() => {
    if (!data.file) {
      setFilePreviewUrl(null)
      return
    }

    const url = URL.createObjectURL(data.file)

    setFilePreviewUrl(url)

    return () => {
      URL.revokeObjectURL(url)
    }
  }, [data.file])

  useEffect(() => {
    if (
      !data.file ||
      data.file.type !==
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    ) {
      return
    }

    const renderDocx = async (
      container: HTMLDivElement | null
    ) => {
      if (!container) return

      container.innerHTML = ''

      try {
        await renderAsync(data.file!, container, undefined, {
          className: 'docx',
          inWrapper: true,
          breakPages: true,
        })
      } catch (error) {
        console.error('DOCX preview failed:', error)

        container.innerHTML = `
          <div class="unsupported-preview">
            <strong>Unable to preview this document</strong>
            <p>The document could not be rendered in the browser.</p>
          </div>
        `
      }
    }

    renderDocx(docxPreviewRef.current)

    return () => {
      if (docxPreviewRef.current) {
        docxPreviewRef.current.innerHTML = ''
      }
    }
  }, [data.file])

    useEffect(() => {
      if (
        !isViewerExpanded ||
        !data.file ||
        data.file.type !==
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      ) {
        return
      }

      const renderExpandedDocx = async () => {
        const container = expandedDocxPreviewRef.current

        if (!container) return

        container.innerHTML = ''

        try {
          await renderAsync(data.file!, container, undefined, {
            className: 'docx',
            inWrapper: true,
            breakPages: true,
          })
        } catch (error) {
          console.error('Expanded DOCX preview failed:', error)

          container.innerHTML = `
            <div class="unsupported-preview">
              <strong>Unable to preview this document</strong>
              <p>The document could not be rendered in the browser.</p>
            </div>
          `
        }
      }

      renderExpandedDocx()

      return () => {
        if (expandedDocxPreviewRef.current) {
          expandedDocxPreviewRef.current.innerHTML = ''
        }
      }
    }, [data.file, isViewerExpanded])

  return (
    <>
      <div className="page-heading">
        <div>
          <p className="eyebrow">REGISTRY / VERIFICATION</p>

          <h1>Verify Document</h1>

          <p className="page-description">
            Review the document and confirm its captured information.
          </p>
        </div>

        <span className="verification-status">
          Awaiting Verification
        </span>
      </div>

      <section className="document-review">
        <div className="document-preview">
          <div className="document-preview-header">
            <div>
              <strong>Document Preview</strong>
              <span>{data.file?.name || 'No document selected'}</span>
            </div>

            <div className="document-preview-actions">
              <button
                className="text-button"
                type="button"
                onClick={() => setIsViewerExpanded(true)}
              >
                Expand
              </button>

              <button
                className="text-button"
                type="button"
                onClick={() => {
                  if (!data.file) return

                  const url = URL.createObjectURL(data.file)

                  window.open(url, '_blank', 'noopener,noreferrer')

                  setTimeout(() => {
                    URL.revokeObjectURL(url)
                  }, 60000)
                }}
              >
                Open
              </button>
            </div>
          </div>

          <div
            className="document-page"
            style={{ ['--document-zoom' as string]: `${zoom / 100}` }}
          >
            {data.file ? (
              <>
                {data.file.type === 'application/pdf' && filePreviewUrl ? (
                  <iframe
                    src={filePreviewUrl}
                    title={data.file.name}
                    className="document-pdf-preview"
                  />
                ) : data.file.type.startsWith('image/') && filePreviewUrl ? (
                  <img
                    src={filePreviewUrl}
                    alt={data.file.name}
                    className="document-image-preview"
                    style={{
                      transform: `scale(${zoom / 100})`,
                    }}
                  />
                ) : data.file.type ===
                  'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ? (
                  <div
                    ref={docxPreviewRef}
                    className="document-docx-preview"
                  />
                ) : (
                  <div className="unsupported-preview">
                    <span className="upload-icon">📄</span>

                    <strong>{data.file.name}</strong>

                    <p>
                      Preview is not available for this file type.
                    </p>
                  </div>
                )}
              </>
            ) : (
              <div className="unsupported-preview">
                <strong>No document selected</strong>

                <p>
                  Return to intake and upload a document.
                </p>
              </div>
            )}
          </div>

          <div className="document-preview-footer">
            <button
              type="button"
              className="viewer-button"
              onClick={() => {
                setZoom((current) => Math.max(50, current - 10))
              }}
              disabled={zoom <= 50}
            >
              −
            </button>

            <span>{zoom}%</span>

            <button
              type="button"
              className="viewer-button"
              onClick={() => {
                setZoom((current) => Math.min(200, current + 10))
              }}
              disabled={zoom >= 200}
            >
              +
            </button>
          </div>
        </div>

        <div className="verification-details">
          <div className="review-section">
            <div className="review-section-heading">
              <div>
                <h2>Captured Information</h2>
                <p>
                  Verify the information recorded during intake.
                </p>
              </div>

              <span className="review-label">Registry Review</span>
            </div>

            <div className="review-field">
              <span>Source / Organization</span>
              <strong>{data.source || 'Not provided'}</strong>
            </div>

            <div className="review-field">
              <span>Document Type</span>
              <strong>{data.documentType || 'Not provided'}</strong>
            </div>

            <div className="review-field">
              <span>Subject / Title</span>
              <strong>{data.subject || 'Not provided'}</strong>
            </div>

            <div className="review-field">
              <span>Original / Sender Reference</span>
              <strong>
                {data.senderReference || 'No sender reference provided'}
              </strong>
            </div>

            <div className="review-field">
              <span>Received Date</span>
              <strong>{data.receivedDate || 'Not provided'}</strong>
            </div>
          </div>

          <div className="review-section">
            <div className="review-section-heading">
              <div>
                <h2>OCR Review</h2>
                <p>
                  Extracted information will appear here when OCR is
                  connected.
                </p>
              </div>
            </div>

            <div className="ocr-placeholder">
              <span className="ocr-icon">Aa</span>

              <div>
                <strong>OCR extraction pending</strong>

                <p>
                  The document text and extracted fields will be
                  presented here for Registry verification.
                </p>
              </div>
            </div>
          </div>

          <div className="verification-notice">
            <strong>Review required</strong>

            <p>
              Registry must verify the document and its captured
              information before it can be filed, registered and
              routed.
            </p>
          </div>
        </div>
      </section>
      
      {isViewerExpanded && data.file && (
        <div className="document-viewer-overlay">
          <div className="document-viewer-expanded">
            <div className="document-viewer-expanded-header">
              <div>
                <strong>Document Viewer</strong>
                <span>{data.file.name}</span>
              </div>

              <div className="document-viewer-expanded-actions">
                <button
                  className="text-button"
                  type="button"
                  onClick={handlePrint}
                >
                  Print
                </button>

                <button
                  className="text-button"
                  type="button"
                  onClick={() => setIsViewerExpanded(false)}
                >
                  Close
                </button>
              </div>
            </div>

            <div className="document-viewer-expanded-body">
              {data.file.type === 'application/pdf' && filePreviewUrl ? (
                <iframe
                  src={filePreviewUrl}
                  title={data.file.name}
                  className="expanded-pdf-preview"
                />
              ) : data.file.type.startsWith('image/') && filePreviewUrl ? (
                <img
                  src={filePreviewUrl}
                  alt={data.file.name}
                  className="expanded-image-preview"
                  style={{
                    transform: `scale(${zoom / 100})`,
                  }}
                />
              ) : data.file.type ===
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ? (
                <div
                  ref={expandedDocxPreviewRef}
                  className="expanded-docx-preview"
                  style={{
                    ['--document-zoom' as string]: `${zoom / 100}`,
                  }}
                />
              ) : (
                <div className="unsupported-preview">
                  <span className="upload-icon">📄</span>

                  <strong>{data.file.name}</strong>

                  <p>
                    Preview is not available for this file type.
                  </p>
                </div>
              )}
            </div>

            <div className="document-viewer-expanded-footer">
              <button
                type="button"
                className="viewer-button"
                onClick={() => {
                  setZoom((current) => Math.max(50, current - 10))
                }}
                disabled={zoom <= 50}
              >
                −
              </button>

              <span>{zoom}%</span>

              <button
                type="button"
                className="viewer-button"
                onClick={() => {
                  setZoom((current) => Math.min(200, current + 10))
                }}
                disabled={zoom >= 200}
              >
                +
              </button>
            </div>
          </div>
        </div>
      )}

          <div className="workflow-actions">
            <button
              className="secondary-button"
              type="button"
              onClick={onBack}
            >
              Back to Intake
            </button>

            <button
              className="primary-button"
              type="button"
              onClick={onConfirm}
            >
              Confirm Verification
            </button>
          </div>

      
        </>
      )
}

export default App



