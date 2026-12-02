import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { Spin } from 'antd'
import { FileExcelOutlined, FilePdfOutlined, LoadingOutlined, LogoutOutlined } from '@ant-design/icons'
import { useNavigate } from 'react-router-dom'
import dayjs from 'dayjs'
import { PRDocBand, TbBtn, TbSep } from '@/shared/components/toolbar/Toolbar'
import { ReportPreviewModal } from '@/shared/components/ReportPreviewModal'
import { crystalErrorMessage, renderCrystalReport } from '@/shared/api/crystalReportApi'
import { notifyError } from '@/shared/lib/notificationHelper'
import { useAuthStore } from '@/store/authStore'
import { errorMessage } from '@/features/scrap-sales/setup/shared/setupApi'
import { reportsApi, type DivisionHeader, type SalesSummaryRow } from './api/reportsApi'
import { invoiceApi } from '@/features/scrap-sales/transactions/shared/transactionsApi'
import { SalesSummaryTable } from './components/SalesSummaryTable'
import { getReportConfig, type ScrapReportConfig } from './configs/reportConfigs'
import {
  buildRequest,
  dateLabel,
  defaultFilter,
  filterSummary,
  reportTypeLabel,
  selectedTab,
  validateFilter,
  type ReportPeriodBounds,
  type ScrapReportFilter,
} from './configs/reportRequest'
import { ReportModuleSelector, ReportPreviewCard, SummaryBar } from './components/ReportCards'
import { ReportFilterPanel, type ReportLookups } from './components/ReportFilterPanel'

// ── Scrap Sales > Reports ───────────────────────────────────────────────────
// Same screen as Spinrise PO's features/reports/pages/PeriodicReportPage.tsx:
//   PRDocBand (Reports › report) → toolbar (Generate Report Alt+R | Exit Ctrl+Q) →
//   left panel (Report Module dropdown + the report's filter cards) →
//   right panel (summary cards + "Ready to Generate" preview card) → PDF preview popup.
// PO has Daily / Periodical / MIS screens; Scrap Sales has one "Reports" screen, opened from the
// sidebar's Reports > Reports, with every report in the dropdown.

const BG = '#F4F6F9'
const CARD = '#fff'
const BORDER = '#E2E8F0'
const EXIT_ROUTE = '/main'
const ISO = 'YYYY-MM-DD'

const EMPTY_LOOKUPS: ReportLookups = { invoiceTypes: [], invoices: [], printTypes: [], parties: [], scrapTypes: [] }

interface PreviewState { open: boolean; loading: boolean; blobUrl: string | null; filename: string }
const CLOSED: PreviewState = { open: false, loading: false, blobUrl: null, filename: '' }

export default function ScrapReportsPage() {
  const navigate = useNavigate()
  const session = useAuthStore((s) => s.session)
  const divCode = session?.division.divCode ?? ''

  // Financial year (Apr–Mar ending on financialYearEnd) and processing date.
  const bounds = useMemo<ReportPeriodBounds>(() => {
    const yearEnd = dayjs(session?.financialYearEnd)
    const processing = dayjs(session?.loginDate)
    return {
      yearFrom: yearEnd.subtract(1, 'year').add(1, 'day').format(ISO),
      yearTo: yearEnd.format(ISO),
      processingDate: (processing.isAfter(yearEnd) ? yearEnd : processing).format(ISO),
    }
  }, [session?.financialYearEnd, session?.loginDate])

  // As in Spinrise PO, the screen opens with no report selected.
  const [selectedId, setSelectedId] = useState<string | null>(null)
  const config: ScrapReportConfig | null = getReportConfig(selectedId)
  const [filter, setFilter] = useState<ScrapReportFilter>(() => defaultFilter(bounds))
  const [lookups, setLookups] = useState<ReportLookups>(EMPTY_LOOKUPS)
  const [loading, setLoading] = useState<Partial<Record<keyof ReportLookups, boolean>>>({})
  const [header, setHeader] = useState<DivisionHeader>({ printName: '', unitName: '' })
  const [generating, setGenerating] = useState(false)
  const [preview, setPreview] = useState<PreviewState>(CLOSED)
  // Sales Summary: the rows shown on screen, with the selection they were read for.
  const [summary, setSummary] = useState<{ key: string; rows: SalesSummaryRow[] } | null>(null)

  // Another report from the dropdown → its default filter values.
  const selectReport = (id: string | null) => {
    setSelectedId(id)
    setFilter(defaultFilter(bounds))
  }

  // Lists the selected report needs (loaded once per screen visit).
  const loaded = useRef(new Set<keyof ReportLookups | 'header'>())
  const load = useCallback(async <K extends keyof ReportLookups>(key: K, fetcher: () => Promise<ReportLookups[K]>) => {
    if (loaded.current.has(key)) return
    loaded.current.add(key)
    setLoading((l) => ({ ...l, [key]: true }))
    try {
      const data = await fetcher()
      setLookups((prev) => ({ ...prev, [key]: data }))
    } catch (e) {
      loaded.current.delete(key)
      notifyError(errorMessage(e, 'The filter list could not be loaded.'))
    } finally {
      setLoading((l) => ({ ...l, [key]: false }))
    }
  }, [])

  useEffect(() => {
    if (!config || !divCode) return
    const f = config.filters
    if (f.invoice || f.dayBook) void load('invoiceTypes', () => reportsApi.invoiceTypes(bounds.yearFrom, bounds.yearTo))
    if (f.printTypes) void load('printTypes', reportsApi.printTypes)
    if (f.dayBook) void load('parties', () => reportsApi.parties(bounds.yearFrom, bounds.yearTo))
    if (f.scrapTypes) void load('scrapTypes', reportsApi.scrapTypes)
    if (!loaded.current.has('header')) {
      loaded.current.add('header')
      reportsApi.divisionHeader().then(setHeader).catch(() => loaded.current.delete('header'))
    }
  }, [config, divCode, bounds, load])

  // Invoices of the selected invoice type (financial year), as the ERP 7.4 invoice dropdowns.
  useEffect(() => {
    if (!config?.filters.invoice || !filter.invType) {
      setLookups((prev) => ({ ...prev, invoices: [] }))
      return
    }
    let cancelled = false
    setLoading((l) => ({ ...l, invoices: true }))
    reportsApi.invoices(filter.invType, bounds.yearFrom, bounds.yearTo)
      .then((data) => { if (!cancelled) setLookups((prev) => ({ ...prev, invoices: data })) })
      .catch((e) => { if (!cancelled) notifyError(errorMessage(e, 'The invoice list could not be loaded.')) })
      .finally(() => { if (!cancelled) setLoading((l) => ({ ...l, invoices: false })) })
    return () => { cancelled = true }
  }, [config?.filters.invoice, filter.invType, bounds])

  // Defaults once the lists are in: first invoice type, ORIGINAL copy, full party and scrap type
  // ranges (first .. last), as the ERP 7.4 screens opened.
  useEffect(() => {
    if (!config) return
    const f = config.filters
    const first = <T,>(list: T[]) => list[0]
    const last = <T,>(list: T[]) => list[list.length - 1]
    setFilter((prev) => {
      const patch: Partial<ScrapReportFilter> = {}
      if (f.invoice && !prev.invType && lookups.invoiceTypes.length) patch.invType = first(lookups.invoiceTypes).code
      if (f.printTypes && prev.printTypes.length === 0 && lookups.printTypes.length) {
        patch.printTypes = [lookups.printTypes.find((p) => p.toUpperCase().includes('ORIGINAL')) ?? first(lookups.printTypes)]
      }
      if (f.dayBook && !prev.fromParty && lookups.parties.length) {
        patch.fromParty = first(lookups.parties).code
        patch.toParty = last(lookups.parties).code
      }
      if (f.scrapTypes && !prev.fromScrap && lookups.scrapTypes.length) {
        patch.fromScrap = first(lookups.scrapTypes).code
        patch.toScrap = last(lookups.scrapTypes).code
      }
      return Object.keys(patch).length ? { ...prev, ...patch } : prev
    })
  }, [config, filter.invType, lookups.invoiceTypes, lookups.printTypes, lookups.parties, lookups.scrapTypes])

  const patchFilter = (patch: Partial<ScrapReportFilter>) => setFilter((prev) => ({ ...prev, ...patch }))

  const problem = config ? validateFilter(config, filter) : 'Select a report.'

  const isSummary = config?.output === 'excel'
  const summaryQuery = {
    fromDate: filter.fromDate,
    toDate: filter.toDate,
    groupBy: (config && selectedTab(config, filter)?.id) || 'PARTY',
    status: filter.status,
  }
  const summaryKey = JSON.stringify(summaryQuery)
  // A changed date, tab or status hides the old table until it is generated again.
  const summaryRows = isSummary && summary?.key === summaryKey ? summary.rows : null

  const generate = useCallback(async () => {
    if (!config || generating) return
    if (problem) { notifyError(problem); return }
    if (config.output === 'excel') {
      setGenerating(true)
      try {
        setSummary({ key: summaryKey, rows: await reportsApi.salesSummary(summaryQuery) })
      } catch (e) {
        notifyError(errorMessage(e, `${config.title} could not be generated.`))
      } finally {
        setGenerating(false)
      }
      return
    }
    setGenerating(true)
    setPreview({ open: true, loading: true, blobUrl: null, filename: '' })
    try {
      const request = buildRequest(config, filter, { divCode, bounds, header })
      const { blobUrl } = await renderCrystalReport(request, { timeoutMs: 125000 })
      // A printed invoice can only be cancelled, never deleted.
      if (config.id === 'scrap-invoice') {
        try {
          await invoiceApi.markPrinted(filter.invType ?? '', filter.invNo ?? '')
        } catch (e) {
          URL.revokeObjectURL(blobUrl)
          throw e
        }
      }
      const name = config.reportPath.split('/').pop()?.replace(/\.rpt$/i, '') ?? 'Report'
      setPreview({ open: true, loading: false, blobUrl, filename: `${name}.pdf` })
    } catch (e) {
      setPreview(CLOSED)
      notifyError(await crystalErrorMessage(e, `${config.title} could not be generated.`))
    } finally {
      setGenerating(false)
    }
    // summaryQuery is rebuilt from `filter` each render; summaryKey changes with it.
    // oxlint-disable-next-line react/exhaustive-deps
  }, [config, generating, problem, filter, divCode, bounds, header, summaryKey])

  const downloadExcel = async () => {
    try {
      const blob = await reportsApi.salesSummaryExcel(summaryQuery)
      const url = URL.createObjectURL(blob)
      const link = document.createElement('a')
      link.href = url
      link.download = `SalesSummary_${summaryQuery.groupBy}_${summaryQuery.fromDate}_${summaryQuery.toDate}.xlsx`
      link.click()
      URL.revokeObjectURL(url)
    } catch (e) {
      notifyError(errorMessage(e, 'The summary could not be exported.'))
    }
  }

  const closePreview = () => {
    if (preview.blobUrl) URL.revokeObjectURL(preview.blobUrl)
    setPreview(CLOSED)
  }

  const exit = useCallback(() => navigate(EXIT_ROUTE), [navigate])

  // Alt+R Generate Report, Ctrl+Q Exit (Spinrise PO report shortcuts).
  const keys = useRef({ generate, exit })
  useEffect(() => { keys.current = { generate, exit } }, [generate, exit])
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.metaKey) return
      const k = e.key.toLowerCase()
      if (e.altKey && !e.ctrlKey && k === 'r') { e.preventDefault(); void keys.current.generate() }
      if (e.ctrlKey && !e.altKey && k === 'q') { e.preventDefault(); keys.current.exit() }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  useEffect(() => {
    document.title = config ? `${config.title} | Scrap Sales` : 'Reports | Scrap Sales'
  }, [config])

  const dates = config ? dateLabel(config, filter, bounds) : ''
  const reportType = config ? reportTypeLabel(config, filter) : ''

  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100%', overflow: 'hidden', background: BG }}>
      <PRDocBand
        breadcrumb={['Reports', config?.title ?? 'Reports']}
        trailing={
          <span style={{ fontSize: 11, fontWeight: 600, color: 'rgba(255,255,255,0.78)', letterSpacing: '0.02em', whiteSpace: 'nowrap' }}>
            Report: <span style={{ color: '#fff' }}>{config?.title ?? 'Select a Report'}</span>
          </span>
        }
      />

      <div style={{
        background: CARD, borderBottom: `1px solid ${BORDER}`, display: 'flex', alignItems: 'center', gap: 4,
        padding: '0 12px', height: 44, flexShrink: 0,
      }}>
        <TbBtn
          icon={generating
            ? <Spin indicator={<LoadingOutlined style={{ fontSize: 11, color: '#fff' }} />} size="small" />
            : <FilePdfOutlined style={{ fontSize: 12 }} />}
          label={generating ? 'Generating…' : 'Generate Report'}
          title={`${generating ? 'Generating…' : 'Generate Report'} (Alt+R)`}
          disabled={generating || !config || !!problem}
          onClick={() => void generate()}
        />
        {isSummary && (
          <TbBtn icon={<FileExcelOutlined style={{ fontSize: 12 }} />} label="Excel" title="Download Excel"
            disabled={!summaryRows || summaryRows.length === 0} onClick={() => void downloadExcel()} />
        )}
        <TbSep />
        <TbBtn icon={<LogoutOutlined style={{ fontSize: 11 }} />} label="Exit" title="Exit (Ctrl+Q)" onClick={exit} />
        <div style={{ flex: 1 }} />
        {generating && (
          <span style={{ fontSize: 11, color: '#185FA5', fontWeight: 500, fontStyle: 'italic' }}>Building PDF — opening preview…</span>
        )}
      </div>

      <div style={{ flex: 1, display: 'flex', overflow: 'hidden' }}>
        <div style={{
          width: 550, flexShrink: 0, background: CARD, borderRight: `1px solid ${BORDER}`, overflowY: 'auto',
          padding: 14, display: 'flex', flexDirection: 'column', gap: 12,
        }}>
          <ReportModuleSelector selectedId={selectedId} onChange={selectReport} />
          {config && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 12, paddingBottom: 12 }}>
              <ReportFilterPanel config={config} filter={filter} lookups={lookups} loading={loading} bounds={bounds} onChange={patchFilter} />
            </div>
          )}
        </div>

        {config && (
          <div style={{ flex: 1, overflow: 'hidden', display: 'flex', flexDirection: 'column', padding: '14px 16px 16px', gap: 12 }}>
            <SummaryBar config={config} reportType={reportType} dateRange={dates} filters={filterSummary(config, filter)} />
            {summaryRows
              ? <SalesSummaryTable groupBy={summaryQuery.groupBy} rows={summaryRows} />
              : <ReportPreviewCard config={config} reportType={reportType} dateRange={dates} generating={generating} />}
          </div>
        )}
      </div>

      <ReportPreviewModal
        open={preview.open}
        blobUrl={preview.blobUrl}
        filename={preview.filename}
        loading={preview.loading}
        onClose={closePreview}
        title={config ? `${config.title} — Preview` : 'Report Preview'}
      />
    </div>
  )
}
