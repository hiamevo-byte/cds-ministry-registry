import { useEffect, useMemo, useRef, useState } from 'react'
import { renderAsync } from 'docx-preview'
import { getAuthHeaders } from './auth/session'

type FilingCompletionPageProps = {
  documentId: string | null
  fileId: string | null
  ministryMailId: string | null
  onBack: () => void
  onViewDocument: (documentId: string) => void
  onOpenMinistryFile: () => void
  onViewAllDocuments: () => void
  onFileAnother: () => void
}

type DocumentRecord = {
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
  storage_name: string | null
  mime_type: string | null
  file_size: number | null
  organization_name: string | null
  file_reference: string
  ministry_file_name: string
}

type FileRecord = {
  id: string
  file_reference: string
  file_name: string
  subject: string
  initial_office: string
  initial_unit: string | null
  current_office: string
  current_unit: string | null
  current_assignee: string | null
  status: string
  organization_name: string | null
}

function formatFileSize(size: number | null) {
  if (!size) return 'Unknown size'

  if (size < 1024) {
    return `${size} B`
  }

  if (size < 1024 * 1024) {
    return `${(size / 1024).toFixed(1)} KB`
  }

  return `${(size / (1024 * 1024)).toFixed(1)} MB`
}

function formatDate(date: string | null) {
  if (!date) return '—'

  return new Date(date).toLocaleDateString()
}

export default function FilingCompletionPage({
  documentId,
  fileId,
  ministryMailId,
  onBack,
  onViewDocument,
  onOpenMinistryFile,
  onViewAllDocuments,
  onFileAnother,
}: FilingCompletionPageProps) {
  const [document, setDocument] =
    useState<DocumentRecord | null>(null)

  const [ministryFile, setMinistryFile] =
    useState<FileRecord | null>(null)

  const [previewUrl, setPreviewUrl] =
    useState<string | null>(null)

  const docxPreviewRef =
    useRef<HTMLDivElement | null>(null)

  const [showSuccess, setShowSuccess] =
    useState(true)

  useEffect(() => {
    const loadRecords = async () => {
      try {       
        const [documentsResponse, filesResponse] =
          await Promise.all([
            fetch(
              'http://localhost:4000/api/registry/documents',
              {
                headers: getAuthHeaders(),
              }
            ),
            fetch(
              'http://localhost:4000/api/registry/files',
              {
                headers: getAuthHeaders(),
              }
            ),
          ])


        if (documentsResponse.ok) {
          const documents: DocumentRecord[] =
            await documentsResponse.json()

          const foundDocument = documents.find(
            (item) => item.id === documentId
          )

          if (foundDocument) {
            setDocument(foundDocument)
          }
        }

        if (filesResponse.ok) {
          const files: FileRecord[] =
            await filesResponse.json()

          const foundFile = files.find(
            (item) => item.id === fileId
          )

          if (foundFile) {
            setMinistryFile(foundFile)
          }
        }
      } catch (error) {
        console.error(
          'Failed to load filing completion records:',
          error
        )
      }
    }

    loadRecords()
  }, [documentId, fileId])

  useEffect(() => {
    let objectUrl: string | null = null
    let cancelled = false

    setPreviewUrl(null)

    if (!document?.document_id) {
      return
    }

    const loadPreview = async () => {
      try {
        const response = await fetch(
          `http://localhost:4000/api/registry/documents/${document.document_id}/file`,
          {
            headers: getAuthHeaders(),
          }
        )

        if (!response.ok) {
          throw new Error(
            `Failed to load document preview (${response.status}).`
          )
        }

        const blob = await response.blob()

        if (cancelled) {
          return
        }

        objectUrl = URL.createObjectURL(blob)
        setPreviewUrl(objectUrl)
      } catch (error) {
        if (!cancelled) {
          console.error(
            'Failed to load document preview:',
            error
          )
        }
      }
    }

    void loadPreview()

    return () => {
      cancelled = true

      if (objectUrl) {
        URL.revokeObjectURL(objectUrl)
      }
    }
  }, [document])

  useEffect(() => {
    if (
      !document ||
      document.mime_type !==
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
      !docxPreviewRef.current
    ) {
      return
    }

    let cancelled = false
    const previewElement = docxPreviewRef.current

    const renderDocument = async () => {
      try {
        const response = await fetch(
          `http://localhost:4000/api/registry/documents/${document.document_id}/file`,
          {
            headers: getAuthHeaders(),
          }
        )

        if (!response.ok) {
          throw new Error(
            `Failed to load DOCX document (${response.status}).`
          )
        }

        const blob = await response.blob()

        if (cancelled) {
          return
        }

        previewElement.innerHTML = ''

        await renderAsync(
          blob,
          previewElement,
          undefined,
          {
            className: 'docx-preview',
            inWrapper: true,
            ignoreWidth: false,
            ignoreHeight: false,
            breakPages: true,
            debug: true,
          }
        )
      } catch (error) {
        if (!cancelled) {
          console.error(
            'Failed to render DOCX preview:',
            error
          )
        }
      }
    }

    void renderDocument()

    return () => {
      cancelled = true
    }
  }, [document])

  useEffect(() => {
    const timer = window.setTimeout(() => {
      setShowSuccess(false)
    }, 5000)

    return () => {
      window.clearTimeout(timer)
    }
  }, [])

  const isImage = useMemo(() => {
    return document?.mime_type?.startsWith('image/') ?? false
  }, [document])

  const isPdf = document?.mime_type === 'application/pdf'

  return (
    <div
      style={{
        minHeight: '100%',
        padding: '32px 42px 48px',
        background: '#f7f8fa',
      }}
    >
      {/* Breadcrumb */}
      <div
        style={{
          fontSize: '13px',
          color: '#718096',
          marginBottom: '18px',
        }}
      >
        Registry
        <span style={{ margin: '0 8px' }}>›</span>
        New Intake
        <span style={{ margin: '0 8px' }}>›</span>
        Document Verification
        <span style={{ margin: '0 8px' }}>›</span>
        File to Ministry
        <span style={{ margin: '0 8px' }}>›</span>
        <strong style={{ color: '#1d3557' }}>
          Filing Complete
        </strong>
      </div>

      {/* Header */}
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          marginBottom: '24px',
        }}
      >
        <div>
          <h1
            style={{
              margin: 0,
              fontSize: '30px',
              color: '#17233b',
              fontWeight: 700,
            }}
          >
            Filing Complete
          </h1>

          <p
            style={{
              margin: '8px 0 0',
              color: '#718096',
              fontSize: '14px',
            }}
          >
            The document has been successfully added to
            Ministry records.
          </p>
        </div>

        <button
          type="button"
          onClick={onBack}
          style={{
            border: '1px solid #d5dce5',
            background: '#fff',
            borderRadius: '7px',
            padding: '10px 16px',
            color: '#334155',
            fontWeight: 600,
            cursor: 'pointer',
          }}
        >
          ← Back to File to Ministry
        </button>
      </div>

      {/* Success notification */}
      {showSuccess && (
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            background: '#ecfdf3',
            border: '1px solid #b7e4c7',
            borderRadius: '8px',
            padding: '14px 18px',
            marginBottom: '22px',
            color: '#176b3a',
          }}
        >
          <div>
            <strong>
              ✓ Document filed successfully!
            </strong>

            <div
              style={{
                marginTop: '3px',
                fontSize: '13px',
              }}
            >
              The Ministry File has been created and the
              document is now recorded.
            </div>
          </div>

          <button
            type="button"
            onClick={() => setShowSuccess(false)}
            style={{
              border: 0,
              background: 'transparent',
              color: '#176b3a',
              fontSize: '18px',
              cursor: 'pointer',
            }}
          >
            ×
          </button>
        </div>
      )}

      {/* Main grid */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: '1.35fr 1fr 0.85fr',
          gap: '20px',
          alignItems: 'start',
        }}
      >
        {/* Document preview */}
        <section
          style={{
            background: '#fff',
            border: '1px solid #e1e6ec',
            borderRadius: '10px',
            overflow: 'hidden',
          }}
        >
          <div
            style={{
              padding: '18px 20px',
              borderBottom: '1px solid #e8edf2',
            }}
          >
            <div
              style={{
                fontSize: '12px',
                fontWeight: 700,
                letterSpacing: '0.08em',
                color: '#2563a8',
                textTransform: 'uppercase',
              }}
            >
              Document Preview
            </div>
          </div>

          <div
            style={{
              height: '330px',
              background: '#eef1f5',
              display: 'flex',
              justifyContent: 'center',
              alignItems: 'center',
              padding: '18px',
            }}
          >
            {previewUrl && isImage ? (
              <img
                src={previewUrl}
                alt={document?.file_name || 'Document preview'}
                style={{
                  maxWidth: '100%',
                  maxHeight: '100%',
                  objectFit: 'contain',
                  background: '#fff',
                  boxShadow:
                    '0 3px 12px rgba(15, 23, 42, 0.12)',
                }}
              />
            ) : previewUrl && isPdf ? (
              <iframe
                src={previewUrl}
                title="Document preview"
                style={{
                  width: '100%',
                  height: '100%',
                  border: 0,
                  background: '#fff',
                }}
              />
            ) : document?.mime_type ===
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ? (
              <div
                ref={docxPreviewRef}
                style={{
                  width: '100%',
                  height: '100%',
                  overflow: 'auto',
                  background: '#fff',
                  padding: '16px',
                  boxSizing: 'border-box',
                }}
              />
            ) : (
              <div
                style={{
                  textAlign: 'center',
                  color: '#718096',
                }}
              >
                <div
                  style={{
                    fontSize: '42px',
                    marginBottom: '10px',
                  }}
                >
                  📄
                </div>

                <div
                  style={{
                    fontWeight: 600,
                    color: '#334155',
                  }}
                >
                  {document?.file_name ||
                    'Loading document…'}
                </div>

                <div
                  style={{
                    fontSize: '13px',
                    marginTop: '5px',
                  }}
                >
                  {document?.mime_type ||
                    'Document file'}
                </div>
              </div>
            )}
          </div>

          <div
            style={{
              padding: '16px 20px',
            }}
          >
            <div
              style={{
                fontWeight: 650,
                color: '#26354d',
                wordBreak: 'break-word',
              }}
            >
              {document?.file_name ||
                'Loading document…'}
            </div>

            <div
              style={{
                marginTop: '5px',
                fontSize: '13px',
                color: '#7b8798',
              }}
            >
              {document?.mime_type || '—'}
              <span style={{ margin: '0 8px' }}>•</span>
              {formatFileSize(document?.file_size ?? null)}
            </div>
          </div>
        </section>

        {/* Information */}
        <section
          style={{
            background: '#fff',
            border: '1px solid #e1e6ec',
            borderRadius: '10px',
          }}
        >
          <div
            style={{
              padding: '18px 20px',
              borderBottom: '1px solid #e8edf2',
              fontSize: '12px',
              fontWeight: 700,
              letterSpacing: '0.08em',
              color: '#2563a8',
            }}
          >
            DOCUMENT INFORMATION
          </div>

          <div
            style={{
              padding: '20px',
            }}
          >
            <InfoRow
              label="Document ID"
              value={document?.document_id || '—'}
            />

            {ministryMailId && (
              <InfoRow
                label="Ministry Mail ID"
                value={ministryMailId}
              />
            )}

            <InfoRow
              label="Document Type"
              value={document?.document_type || '—'}
            />

            <InfoRow
              label="Subject"
              value={document?.subject || '—'}
            />

            <InfoRow
              label="Organization"
              value={
                document?.organization_name || '—'
              }
            />

            <InfoRow
              label="Sender Reference"
              value={
                document?.sender_reference || 'Not provided'
              }
            />

            <InfoRow
              label="Received Date"
              value={formatDate(
                document?.received_date || null
              )}
            />
            <div
              style={{
                marginTop: '20px',
                paddingTop: '16px',
                borderTop: '1px solid #edf0f3',
              }}
            >
              <span
                style={{
                  display: 'inline-flex',
                  padding: '7px 11px',
                  borderRadius: '999px',
                  background: document?.verified ? '#ecfdf3' : '#fff7ed',
                  color: document?.verified ? '#177245' : '#9a3412',
                  fontSize: '12px',
                  fontWeight: 700,
                }}
              >
                {document
                  ? document.verified
                    ? '✓ Verified'
                    : 'Pending Verification'
                  : 'Loading verification status…'}
              </span>
            </div>
          </div>
        </section>

        {/* What happens next */}
        <section
          style={{
            background: '#fff',
            border: '1px solid #e1e6ec',
            borderRadius: '10px',
          }}
        >
          <div
            style={{
              padding: '18px 20px',
              borderBottom: '1px solid #e8edf2',
            }}
          >
            <div
              style={{
                fontSize: '12px',
                fontWeight: 700,
                letterSpacing: '0.08em',
                color: '#2563a8',
              }}
            >
              WHAT HAPPENS NEXT?
            </div>
          </div>

          <div style={{ padding: '20px' }}>
            <TimelineStep
              number="1"
              title="Document filed"
              description="The document is now recorded in Ministry records."
              active
            />
          
            <TimelineStep
              number="2"
              title="Verification pending"
              description="The document must be verified through the separate verification process before it proceeds through the applicable workflow."
            />
           
            <TimelineStep
              number="3"
              title="Review and route"
              description="After verification, an authorized officer can decide whether and where to route the document."
            />

            <TimelineStep
              number="4"
              title="Track progress"
              description="Workflow activity will be recorded as the matter moves."
              last
            />
          </div>
        </section>

        {/* Ministry File */}
        <section
          style={{
            background: '#fff',
            border: '1px solid #e1e6ec',
            borderRadius: '10px',
            gridColumn: '1 / 3',
          }}
        >
          <div
            style={{
              padding: '18px 20px',
              borderBottom: '1px solid #e8edf2',
              fontSize: '12px',
              fontWeight: 700,
              letterSpacing: '0.08em',
              color: '#2563a8',
            }}
          >
            MINISTRY FILE
          </div>

          <div style={{ padding: '20px' }}>
            <div
              style={{
                fontSize: '21px',
                fontWeight: 700,
                color: '#25344d',
                marginBottom: '18px',
              }}
            >
              {ministryFile?.file_name ||
                'Loading Ministry File…'}
            </div>

            <div
              style={{
                display: 'grid',
                gridTemplateColumns:
                  'repeat(4, minmax(0, 1fr))',
                gap: '18px',
              }}
            >
              <InfoRow
                label="File Reference"
                value={
                  ministryFile?.file_reference || '—'
                }
              />

              <InfoRow
                label="Current Location"
                value="Not assigned"
              />

              <InfoRow
                label="Destination"
                value="Not assigned"
              />

              <InfoRow
                label="Receipt Status"
                value="Not routed"
              />
            </div>
          </div>
        </section>

        {/* Available actions */}
        <section
          style={{
            background: '#fff',
            border: '1px solid #e1e6ec',
            borderRadius: '10px',
          }}
        >
          <div
            style={{
              padding: '18px 20px',
              borderBottom: '1px solid #e8edf2',
              fontSize: '12px',
              fontWeight: 700,
              letterSpacing: '0.08em',
              color: '#2563a8',
            }}
          >
            AVAILABLE ACTIONS
          </div>

          <div
            style={{
              padding: '20px',
              display: 'flex',
              flexDirection: 'column',
              gap: '10px',
            }}
          >
            <ActionButton
              label="View Document"
              onClick={() => {
                if (document?.document_id) {
                  onViewDocument(document.document_id)
                }
              }}
            />

            <ActionButton
              label="Open Ministry File"
              onClick={onOpenMinistryFile}
            />

            <ActionButton
              label="View in All Documents"
              onClick={onViewAllDocuments}
            />

            <button
              type="button"
              onClick={onFileAnother}
              style={{
                marginTop: '4px',
                border: 0,
                background: '#17233b',
                color: '#fff',
                borderRadius: '7px',
                padding: '11px 14px',
                fontWeight: 650,
                cursor: 'pointer',
              }}
            >
              File Another Document
            </button>
          </div>
        </section>
      </div>

      {/* Bottom tracking note */}
      <div
        style={{
          marginTop: '20px',
          padding: '15px 18px',
          background: '#f0f6ff',
          border: '1px solid #d6e5f7',
          borderRadius: '8px',
          color: '#36526f',
          fontSize: '13px',
        }}
      >
        <strong>Workflow tracking:</strong>{' '}
        The document remains part of its Ministry File while
        its movement, receipt, actions, and subsequent
        destinations are recorded in the workflow history.
      </div>
    </div>
  )
}

function InfoRow({
  label,
  value,
}: {
  label: string
  value: string
}) {
  return (
    <div style={{ marginBottom: '17px' }}>
      <div
        style={{
          fontSize: '11px',
          fontWeight: 700,
          letterSpacing: '0.06em',
          color: '#59677b',
          textTransform: 'uppercase',
          marginBottom: '6px',
        }}
      >
        {label}
      </div>

      <div
        style={{
          color: '#34445d',
          fontSize: '14px',
          fontWeight: 550,
          lineHeight: 1.4,
          wordBreak: 'break-word',
        }}
      >
        {value}
      </div>
    </div>
  )
}

function TimelineStep({
  number,
  title,
  description,
  active = false,
  last = false,
}: {
  number: string
  title: string
  description: string
  active?: boolean
  last?: boolean
}) {
  return (
    <div
      style={{
        display: 'flex',
        gap: '12px',
        position: 'relative',
        paddingBottom: last ? 0 : '23px',
      }}
    >
      {!last && (
        <div
          style={{
            position: 'absolute',
            left: '14px',
            top: '29px',
            bottom: 0,
            width: '1px',
            background: '#dce3eb',
          }}
        />
      )}

      <div
        style={{
          width: '29px',
          height: '29px',
          flexShrink: 0,
          borderRadius: '50%',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          background: active ? '#176b3a' : '#edf1f5',
          color: active ? '#fff' : '#65748a',
          fontSize: '12px',
          fontWeight: 700,
          position: 'relative',
          zIndex: 1,
        }}
      >
        {number}
      </div>

      <div>
        <div
          style={{
            color: '#293952',
            fontWeight: 650,
            fontSize: '14px',
          }}
        >
          {title}
        </div>

        <div
          style={{
            marginTop: '4px',
            color: '#7a8798',
            fontSize: '12px',
            lineHeight: 1.45,
          }}
        >
          {description}
        </div>
      </div>
    </div>
  )
}

function ActionButton({
  label,
  onClick,
}: {
  label: string
  onClick: () => void
}) {
  return (
    <button
      type="button"
      onClick={onClick}
      style={{
        width: '100%',
        textAlign: 'left',
        border: '1px solid #d5dce5',
        background: '#fff',
        color: '#334155',
        borderRadius: '7px',
        padding: '10px 13px',
        fontWeight: 600,
        cursor: 'pointer',
      }}
    >
      {label}
    </button>
  )
}