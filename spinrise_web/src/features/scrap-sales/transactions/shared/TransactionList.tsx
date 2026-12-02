import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from 'react'
import { useNavigate } from 'react-router-dom'
import { Button, Input, Pagination, Spin } from 'antd'
import {
  EyeOutlined, FileExcelOutlined, LogoutOutlined, PlusOutlined, ReloadOutlined, SearchOutlined,
} from '@ant-design/icons'
import { PRDocBand, RecordCountLabel, TbBtn, TbSep } from '@/shared/components/toolbar/Toolbar'
import { notifyError } from '@/shared/lib/notificationHelper'
import { erpRowBg, erpTd, erpTh } from '@/shared/styles/erpTable'
import { errorMessage } from '@/features/scrap-sales/setup/shared/setupApi'
import { saveFile } from '@/features/scrap-sales/queries/shared/queriesApi'

// The document list of a transaction, as Spinrise's Purchase Order list: band, toolbar
// (Add Ctrl+A | Refresh | Excel | Exit Ctrl+Q), search, grid, pages. A row opens the document.

export interface ListColumn<T> {
  title:  string
  render: (row: T) => ReactNode
  /** The text the search looks in. */
  text:   (row: T) => string
  right?: boolean
  width?: number
}

interface Props<T> {
  title:             string
  columns:           ListColumn<T>[]
  load:              () => Promise<T[]>
  rowKey:            (row: T) => string
  open:              (row: T) => void
  add:               () => void
  excel:             (keys: string[]) => Promise<Blob>
  fileName:          string
  searchPlaceholder: string
}

const PAGE = 15

export function TransactionList<T>({ title, columns, load, rowKey, open, add, excel, fileName, searchPlaceholder }: Props<T>) {
  const navigate = useNavigate()
  const [rows, setRows] = useState<T[]>([])
  const [loading, setLoading] = useState(true)
  const [exporting, setExporting] = useState(false)
  const [search, setSearch] = useState('')
  const [page, setPage] = useState(1)
  const request = useRef(0)

  const refresh = useCallback(async () => {
    const mine = ++request.current
    setLoading(true)
    try {
      const list = await load()
      if (mine === request.current) setRows(list)
    } catch (e) {
      if (mine === request.current) {
        setRows([])
        notifyError(errorMessage(e, `The ${title} list could not be loaded.`))
      }
    } finally {
      if (mine === request.current) setLoading(false)
    }
  }, [load, title])

  // oxlint-disable-next-line react/set-state-in-effect -- fetch on mount, state set asynchronously
  useEffect(() => { void refresh() }, [refresh])
  useEffect(() => { document.title = `${title} | Spinrise ERP` }, [title])

  const filtered = useMemo(() => {
    const wanted = search.trim().toLowerCase()
    return wanted ? rows.filter((r) => columns.some((c) => c.text(r).toLowerCase().includes(wanted))) : rows
  }, [rows, search, columns])
  const current = Math.min(page, Math.max(1, Math.ceil(filtered.length / PAGE)))
  const shown = filtered.slice((current - 1) * PAGE, current * PAGE)

  const exportExcel = async () => {
    setExporting(true)
    try {
      saveFile(await excel(filtered.map(rowKey)), fileName)
    } catch (e) {
      notifyError(errorMessage(e, 'The list could not be exported.'))
    } finally {
      setExporting(false)
    }
  }

  const keys = useRef({ add, navigate })
  useEffect(() => { keys.current = { add, navigate } })
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!e.ctrlKey || e.altKey || e.metaKey) return
      const k = e.key.toLowerCase()
      const inField = (e.target as HTMLElement | null)?.tagName?.toLowerCase() === 'input'
      if (k === 'a' && !inField) { e.preventDefault(); keys.current.add() }
      if (k === 'q') { e.preventDefault(); void keys.current.navigate('/main') }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: '1 1 0', height: 0, minHeight: 0, overflow: 'hidden' }}>
      <PRDocBand breadcrumb={['Transactions', title]}
        trailing={<RecordCountLabel total={rows.length} filtered={filtered.length} />} />
      <div style={{ background: '#fff', borderBottom: '1px solid #E2E2E2', display: 'flex', alignItems: 'center', gap: 4, padding: '0 12px', height: 44, flexShrink: 0 }}>
        <TbBtn icon={<PlusOutlined />} label="Add" onClick={add} title="Add (Ctrl+A)" />
        <TbBtn icon={<ReloadOutlined />} label="Refresh" onClick={() => void refresh()} disabled={loading} title="Refresh" />
        <TbBtn icon={<FileExcelOutlined />} label="Excel" onClick={() => void exportExcel()}
          disabled={exporting || loading || filtered.length === 0} title="Export to Excel" />
        <TbSep />
        <TbBtn icon={<LogoutOutlined />} label="Exit" onClick={() => void navigate('/main')} title="Exit (Ctrl+Q)" />
      </div>
      <div style={{ background: '#fff', padding: '8px 12px', borderBottom: '1px solid #EDF2F7', flexShrink: 0 }}>
        <Input prefix={<SearchOutlined style={{ color: '#888' }} />} placeholder={searchPlaceholder} value={search} allowClear
          onChange={(e) => { setSearch(e.target.value); setPage(1) }} style={{ width: 360, maxWidth: '60vw' }} />
      </div>
      <div style={{ flex: 1, minHeight: 0, display: 'flex', flexDirection: 'column', padding: 12, background: '#F5F5F3' }}>
        <div style={{ flex: 1, minHeight: 0, overflow: 'auto', background: '#fff', border: '1px solid #E2E8F0', borderRadius: 8 }}>
          {loading ? (
            <div style={{ display: 'flex', justifyContent: 'center', padding: 48 }}><Spin /></div>
          ) : (
            <table style={{ width: '100%', borderCollapse: 'collapse' }} aria-label={title}>
              <thead>
                <tr>
                  <th style={erpTh({ width: 48, textAlign: 'center' })}>#</th>
                  {columns.map((c) => (
                    <th key={c.title} style={erpTh({ textAlign: c.right ? 'right' : 'left', width: c.width })}>{c.title}</th>
                  ))}
                  <th style={erpTh({ width: 64, textAlign: 'center' })}>Action</th>
                </tr>
              </thead>
              <tbody>
                {shown.length === 0 ? (
                  <tr>
                    <td colSpan={columns.length + 2} style={erpTd({ textAlign: 'center', color: '#888', padding: '24px 8px' })}>
                      {search ? `Nothing matches "${search}".` : `No ${title} in this financial year.`}
                    </td>
                  </tr>
                ) : shown.map((row, i) => (
                  <tr key={rowKey(row)} style={{ background: erpRowBg(i), cursor: 'pointer' }} onDoubleClick={() => open(row)}>
                    <td style={erpTd({ textAlign: 'center', color: '#888' })}>{(current - 1) * PAGE + i + 1}</td>
                    {columns.map((c) => <td key={c.title} style={erpTd({ textAlign: c.right ? 'right' : 'left' })}>{c.render(row)}</td>)}
                    <td style={erpTd({ textAlign: 'center' })}>
                      <Button type="text" size="small" icon={<EyeOutlined />} title="Open" aria-label={`Open ${rowKey(row)}`}
                        onClick={() => open(row)} />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
        <div style={{ display: 'flex', justifyContent: 'flex-end', paddingTop: 8 }}>
          <Pagination size="small" current={current} pageSize={PAGE} total={filtered.length} showSizeChanger={false}
            showTotal={(n) => `${n} records`} onChange={setPage} />
        </div>
      </div>
    </div>
  )
}
