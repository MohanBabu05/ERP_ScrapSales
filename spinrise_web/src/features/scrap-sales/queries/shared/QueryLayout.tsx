import { useEffect, useRef, type CSSProperties, type ReactNode } from 'react'
import { useNavigate } from 'react-router-dom'
import { Spin } from 'antd'
import { CheckOutlined, FileExcelOutlined, FilterOutlined, LogoutOutlined } from '@ant-design/icons'
import { PRDocBand, TbBtn, TbSep } from '@/shared/components/toolbar/Toolbar'

// The layout of Spinrise's pivot query screens (features/queries/pages/PoStatusPivotPage.tsx):
// PRDocBand → toolbar (OK Ctrl+F | Excel | Exit Ctrl+Q) → filter bar on top → full-width result.

const EXIT_ROUTE = '/main'

interface Props {
  title:     string
  rowCount:  number | null
  loading:   boolean
  canExport: boolean
  onOk:      () => void
  onExcel:   () => void
  filters:   ReactNode
  children:  ReactNode
}

export function QueryLayout({ title, rowCount, loading, canExport, onOk, onExcel, filters, children }: Props) {
  const navigate = useNavigate()

  useEffect(() => { document.title = `${title} | Spinrise ERP` }, [title])

  const keys = useRef({ loading, onOk, navigate })
  useEffect(() => { keys.current = { loading, onOk, navigate } })
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!e.ctrlKey || e.altKey || e.metaKey) return
      const k = e.key.toLowerCase()
      if (k === 'f') { e.preventDefault(); if (!keys.current.loading) keys.current.onOk() }
      if (k === 'q') { e.preventDefault(); void keys.current.navigate(EXIT_ROUTE) }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: '1 1 0', height: 0, minHeight: 0, overflow: 'hidden' }}>
      <PRDocBand
        breadcrumb={['Queries', title]}
        trailing={
          <span style={{ fontSize: 11, fontWeight: 600, color: 'rgba(255,255,255,0.78)', whiteSpace: 'nowrap' }}>
            {rowCount === null ? '' : `Total Records: ${rowCount}`}
          </span>
        }
      />
      <div style={{
        background: '#fff', borderBottom: '1px solid #E2E2E2', display: 'flex', alignItems: 'center', gap: 4,
        padding: '0 12px', height: 44, flexShrink: 0,
      }}>
        <TbBtn icon={<CheckOutlined />} label="OK" onClick={onOk} disabled={loading} title="OK (Ctrl+F)" />
        <TbBtn icon={<FileExcelOutlined />} label="Excel" onClick={onExcel} disabled={loading || !canExport} title="Export to Excel" />
        <TbSep />
        <TbBtn icon={<LogoutOutlined />} label="Exit" onClick={() => void navigate(EXIT_ROUTE)} title="Exit (Ctrl+Q)" />
      </div>
      <div style={{ flex: 1, minHeight: 0, overflow: 'hidden', display: 'flex', flexDirection: 'column', gap: 12, padding: 12, background: '#F5F5F3' }}>
        <div style={{ flexShrink: 0, background: '#fff', border: '1px solid #E2E8F0', borderRadius: 8 }}>
          <div style={{ padding: '6px 12px', borderBottom: '1px solid #EDF2F7', background: '#FAFBFD', borderRadius: '8px 8px 0 0', display: 'flex', gap: 7, alignItems: 'center' }}>
            <FilterOutlined style={{ color: '#185FA5', fontSize: 12 }} />
            <span style={{ fontSize: 11, fontWeight: 700, color: '#4A5568', textTransform: 'uppercase', letterSpacing: '0.08em' }}>Selection</span>
          </div>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 14, padding: '8px 12px 10px', alignItems: 'flex-end' }}>{filters}</div>
        </div>
        {children}
      </div>
    </div>
  )
}

export function FilterField({ label, width, children }: { label: string; width: number; children: ReactNode }) {
  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 3, width }}>
      <label style={{ fontSize: 11, fontWeight: 600, color: '#4A5568' }}>{label}</label>
      {children}
    </div>
  )
}

/** A result card: its grid scrolls inside; shows a message instead of the grid when given one. */
export function ResultCard({ loading, message, style, children }: {
  loading?: boolean; message?: string; style?: CSSProperties; children?: ReactNode
}) {
  return (
    <div style={{ flex: 1, minHeight: 0, background: '#fff', border: '1px solid #E2E8F0', borderRadius: 8, overflow: 'hidden', display: 'flex', flexDirection: 'column', ...style }}>
      {/* Keys: new results get a new grid, which starts at the top. */}
      {loading || message ? (
        <div key="message" style={{ flex: 1, display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#888', fontSize: 13, padding: 24, textAlign: 'center' }}>
          {loading ? <Spin /> : message}
        </div>
      ) : (
        <div key="grid" style={{ flex: 1, minHeight: 0, overflow: 'auto' }}>{children}</div>
      )}
    </div>
  )
}
