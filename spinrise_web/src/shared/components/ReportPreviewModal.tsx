import { Button, Modal, Spin } from 'antd'
import { CloseOutlined, DownloadOutlined, FilePdfOutlined } from '@ant-design/icons'

// ── Report preview popup ────────────────────────────────────────────────────
// Same props, title bar, toolbar (Download PDF, Close) and loading state as Spinrise's
// features/reports/components/ReportPreviewModal.tsx, so print code is the same on both sides.
// Spinrise draws the pages with react-pdf (zoom / Fit Width / Fit Page); Scrap Sales does not have
// that package, so the PDF shows in the browser's own viewer, which has zoom, paging and print.
// At merge, screens import Spinrise's ReportPreviewModal instead and this file is dropped.

const BORDER = '#E2E8F0'
const TOOLBAR_BG = '#F8FAFC'
const VIEWER_BG = '#525659'
const ACCENT = '#1F4170'

interface Props {
  open:     boolean
  blobUrl:  string | null
  filename: string
  loading:  boolean
  onClose:  () => void
  title?:   string
}

function download(blobUrl: string, filename: string) {
  const a = document.createElement('a')
  a.href = blobUrl
  a.download = filename
  a.click()
}

export function ReportPreviewModal({ open, blobUrl, filename, loading, onClose, title = 'Report Preview' }: Props) {
  const hasPdf = !!blobUrl && !loading

  return (
    <Modal
      open={open}
      onCancel={onClose}
      width="70vw"
      style={{ top: 16, maxWidth: 1400, padding: 0, overflow: 'hidden' }}
      styles={{
        header: { padding: '10px 16px', borderBottom: `1px solid ${BORDER}`, margin: 0, background: TOOLBAR_BG },
        body: { padding: 0, height: 'calc(90vh - 110px)', display: 'flex', flexDirection: 'column', overflow: 'hidden' },
      }}
      title={
        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <FilePdfOutlined style={{ color: '#B91C1C', fontSize: 15 }} />
          <span style={{ fontSize: 13, fontWeight: 700, color: '#0F172A' }}>{title}</span>
          {filename && <span style={{ fontSize: 11, color: '#94A3B8', fontWeight: 400, marginLeft: 2 }}>— {filename}</span>}
        </div>
      }
      footer={null}
      closeIcon={<CloseOutlined />}
      destroyOnHidden
    >
      {/* Toolbar */}
      <div style={{
        display: 'flex', alignItems: 'center', gap: 6, padding: '7px 14px',
        borderBottom: `1px solid ${BORDER}`, background: TOOLBAR_BG, flexShrink: 0,
      }}>
        <div style={{ flex: 1 }} />
        <Button size="small" type="primary" icon={<DownloadOutlined />} disabled={!hasPdf}
          onClick={() => { if (blobUrl) download(blobUrl, filename) }}
          style={{ background: ACCENT, borderColor: ACCENT }}>
          Download PDF
        </Button>
        <Button size="small" icon={<CloseOutlined />} onClick={onClose}>Close</Button>
      </div>

      {/* Viewer */}
      <div style={{ flex: 1, background: VIEWER_BG, display: 'flex', minHeight: 0 }}>
        {hasPdf ? (
          // #view=FitH: the browser viewer opens the page fitted to the popup width (like Fit Width).
          <iframe title={title} src={`${blobUrl}#view=FitH`} style={{ flex: 1, border: 0, width: '100%', height: '100%' }} />
        ) : (
          <div style={{ flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', gap: 16 }}>
            <div style={{
              width: 64, height: 64, borderRadius: 14,
              background: 'linear-gradient(135deg, #991B1B 0%, #DC2626 100%)',
              display: 'flex', alignItems: 'center', justifyContent: 'center',
              boxShadow: '0 4px 20px rgba(220,38,38,0.35)',
            }}>
              <Spin indicator={<span style={{ fontSize: 28, color: '#FFFFFF', display: 'flex' }}><FilePdfOutlined /></span>} spinning />
            </div>
            <div style={{ textAlign: 'center' }}>
              <div style={{ fontSize: 14, fontWeight: 700, color: '#E2E8F0', marginBottom: 4 }}>Generating PDF</div>
              <div style={{ fontSize: 12, color: '#CBD5E1' }}>Please wait while the report is being built…</div>
            </div>
          </div>
        )}
      </div>
    </Modal>
  )
}
