import { useCallback, useEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react'
import { Select, Tag } from 'antd'
import dayjs from 'dayjs'
import { notifyError } from '@/shared/lib/notificationHelper'
import { erpRowBg, erpTd, erpTh } from '@/shared/styles/erpTable'
import { useAuthStore } from '@/store/authStore'
import { errorMessage } from '@/features/scrap-sales/setup/shared/setupApi'
import type { ReportInvoice, ReportOption } from '@/features/scrap-sales/reports/api/reportsApi'
import { queriesApi, saveFile, type InvoiceLine, type InvoiceQuery, type InvoiceRow, type YearPeriod } from '../shared/queriesApi'
import { FilterField, QueryLayout, ResultCard } from '../shared/QueryLayout'
import { day, money, quantity, quantityByUnit, rate, sum, totalQuantity } from '../shared/format'

// Scrap Sales > Queries > Invoice Details (VB6 invoicedetails.frm, ModuleMenu mnu_queries_invoicedet).
// Selection: Invoice Type, From / To Invoice No, From / To Customer (opens with the first and last
// of each, as ERP 7.4), all within the login financial year. OK lists the invoices; selecting one
// (click or arrow keys) lists its lines. Quantities are shown and totalled per unit.

type Filter = Partial<Omit<InvoiceQuery, 'fromDate' | 'toDate'>>

const INVOICE_COLUMNS = ['#', 'Invoice Serial', 'Invoice No', 'Invoice Date', 'Type', 'Customer ID', 'Customer Name', 'Quantity', 'Invoice Amount']
// The order the user asked for (28-Nov-2026).
const LINE_COLUMNS = ['#', 'Scrap Type ID', 'Description', 'HSN', 'UOM', 'Quantity', 'Rate', 'Material Value',
  'Packing Charges', 'Others', 'CGST %', 'CGST', 'SGST %', 'SGST', 'IGST %', 'IGST', 'Taxable Value', 'TCS', 'Roundoff', 'Total Amount']
const RIGHT = new Set(['Quantity', 'Rate', 'Material Value', 'Packing Charges', 'Others', 'Invoice Amount', 'CGST %', 'CGST',
  'SGST %', 'SGST', 'IGST %', 'IGST', 'Taxable Value', 'TCS', 'Roundoff', 'Total Amount'])

const right = erpTd({ textAlign: 'right', whiteSpace: 'nowrap' })
const cell = erpTd({ whiteSpace: 'nowrap' })
const totalCell = erpTd({ textAlign: 'right', fontWeight: 700, background: '#EEF2F8', whiteSpace: 'nowrap' })

const heading = (columns: string[]) => (
  <thead>
    <tr>{columns.map((c) => <th key={c} style={erpTh({ textAlign: RIGHT.has(c) ? 'right' : 'left', whiteSpace: 'nowrap' })}>{c}</th>)}</tr>
  </thead>
)

// The line grid has many columns: narrower cells, and headings may take two lines.
const lineCell = erpTd({ whiteSpace: 'nowrap', padding: '4px 4px', fontSize: 11.5 })
const lineRight = erpTd({ whiteSpace: 'nowrap', padding: '4px 4px', fontSize: 11.5, textAlign: 'right' })
const lineText = erpTd({ padding: '4px 4px', fontSize: 11.5, minWidth: 120 })
const lineTotal = erpTd({ whiteSpace: 'nowrap', padding: '4px 4px', fontSize: 11.5, textAlign: 'right', fontWeight: 700, background: '#EEF2F8' })
const lineHeading = (
  <thead>
    <tr>{LINE_COLUMNS.map((c) => (
      <th key={c} style={erpTh({ textAlign: RIGHT.has(c) ? 'right' : 'left', padding: '5px 4px', letterSpacing: 0 })}>{c}</th>
    ))}</tr>
  </thead>
)

const invoiceError = (f: Filter): string | null => {
  if (!f.invType) return 'Please select Invoice Type'
  if (!f.fromInvNo) return 'Please select From Invoice No'
  if (!f.toInvNo) return 'Please select To Invoice No'
  if (!f.fromParty) return 'Please select From Customer'
  if (!f.toParty) return 'Please select To Customer'
  if (f.fromInvNo > f.toInvNo) return 'From Invoice No must be less than or equal to To Invoice No'
  if (f.fromParty > f.toParty) return 'From Customer ID must be less than or equal to To Customer ID'
  return null
}

export default function InvoiceDetailsPage() {
  const divCode = useAuthStore((s) => s.session?.division.divCode ?? '')
  const yearEndDate = useAuthStore((s) => s.session?.financialYearEnd ?? '')
  // Financial year (ending on financialYearEnd): invoice numbers restart every year.
  const year = useMemo<YearPeriod>(() => {
    const end = dayjs(yearEndDate || undefined)
    return { fromDate: end.subtract(1, 'year').add(1, 'day').format('YYYY-MM-DD'), toDate: end.format('YYYY-MM-DD') }
  }, [yearEndDate])
  const [types, setTypes] = useState<ReportOption[]>([])
  const [parties, setParties] = useState<ReportOption[]>([])
  const [numbers, setNumbers] = useState<{ invType: string; list: ReportInvoice[] } | null>(null)
  const [filter, setFilter] = useState<Filter>({})
  const [loadingLists, setLoadingLists] = useState(true)
  // The rows on screen, with the selection they were read for.
  const [result, setResult] = useState<{ query: InvoiceQuery; rows: InvoiceRow[] } | null>(null)
  const [loading, setLoading] = useState(false)
  const [selected, setSelected] = useState(0)
  const [lines, setLines] = useState<{ invNo: string; rows: InvoiceLine[] | null } | null>(null)
  const request = useRef(0)
  const body = useRef<HTMLTableSectionElement>(null)

  useEffect(() => {
    let cancelled = false
    Promise.all([queriesApi.invoiceTypes(year), queriesApi.parties(year)])
      .then(([typeList, partyList]) => {
        if (cancelled) return
        setTypes(typeList)
        setParties(partyList)
        setFilter((f) => ({ ...f, invType: typeList[0]?.code, fromParty: partyList[0]?.code, toParty: partyList.at(-1)?.code }))
      })
      .catch((e) => notifyError(errorMessage(e, 'The filter lists could not be loaded.')))
      .finally(() => { if (!cancelled) setLoadingLists(false) })
    return () => { cancelled = true }
  }, [divCode, year])

  // Invoice numbers of the selected type; From and To start at the first and last.
  useEffect(() => {
    const invType = filter.invType
    if (!invType) return
    let cancelled = false
    queriesApi.invoiceNumbers(invType, year)
      .then((list) => {
        if (cancelled) return
        setNumbers({ invType, list })
        setFilter((f) => ({ ...f, fromInvNo: list[0]?.invNo, toInvNo: list.at(-1)?.invNo }))
      })
      .catch((e) => notifyError(errorMessage(e, 'The invoice list could not be loaded.')))
    return () => { cancelled = true }
  }, [filter.invType, year])

  // A changed selection removes the rows that were read for the old one.
  const change = (patch: Filter) => {
    request.current += 1
    setFilter((f) => ({ ...f, ...patch }))
    setResult(null)
    setLines(null)
    setLoading(false)
  }

  const numberList = numbers && numbers.invType === filter.invType ? numbers.list : []
  const invoiceOptions = numberList.map((i) => ({
    value: i.invNo, label: `${i.printedNo || i.invNo} · ${i.invNo} · ${day(i.invDate)}${i.cancelled ? ' (Cancelled)' : ''}`,
  }))
  const partyOptions = parties.map((p) => ({ value: p.code, label: `${p.code} - ${p.name}` }))

  const retrieve = useCallback(async () => {
    const problem = invoiceError(filter)
    if (problem) { notifyError(problem); return }
    const query = { ...filter, ...year } as InvoiceQuery
    const mine = ++request.current
    setLoading(true)
    setResult(null)
    setLines(null)
    try {
      const rows = await queriesApi.invoices(query)
      if (mine !== request.current) return
      setSelected(0)
      setResult({ query, rows })
    } catch (e) {
      if (mine === request.current) notifyError(errorMessage(e, 'The invoices could not be loaded.'))
    } finally {
      if (mine === request.current) setLoading(false)
    }
  }, [filter, year])

  const current = result?.rows[selected]
  useEffect(() => {
    if (!current) return
    let cancelled = false
    queriesApi.invoiceLines(current.invType, current.invNo)
      .then((rows) => { if (!cancelled) setLines({ invNo: current.invNo, rows }) })
      .catch((e) => {
        if (cancelled) return
        setLines({ invNo: current.invNo, rows: [] })
        notifyError(errorMessage(e, 'The invoice lines could not be loaded.'))
      })
    return () => { cancelled = true }
  }, [current])

  // Focuses a row and scrolls it clear of the heading and the total line, which stay over the grid.
  const showRow = (row: HTMLElement | undefined) => {
    const table = row?.closest('table')
    const view = table?.parentElement
    if (!row || !table || !view) return
    row.focus({ preventScroll: true })
    const box = row.getBoundingClientRect()
    const viewTop = view.getBoundingClientRect().top
    const top = viewTop + (table.tHead?.offsetHeight ?? 0)
    const bottom = viewTop + view.clientHeight - (table.tFoot?.offsetHeight ?? 0)
    if (box.top < top) view.scrollTop -= top - box.top
    else if (box.bottom > bottom) view.scrollTop += box.bottom - bottom
  }

  const onRowKey = (e: KeyboardEvent) => {
    if (!result || (e.key !== 'ArrowDown' && e.key !== 'ArrowUp')) return
    e.preventDefault()
    const next = Math.min(Math.max(selected + (e.key === 'ArrowDown' ? 1 : -1), 0), result.rows.length - 1)
    setSelected(next)
    showRow(body.current?.children[next] as HTMLElement | undefined)
  }

  const excel = async () => {
    if (!result) return
    try {
      saveFile(await queriesApi.invoicesExcel(result.query), 'InvoiceDetails.xlsx')
    } catch (e) {
      notifyError(errorMessage(e, 'The invoices could not be exported.'))
    }
  }

  const live = result?.rows.filter((r) => !r.cancelled) ?? []
  const lineRows = lines && current && lines.invNo === current.invNo ? lines.rows : null
  const select = { size: 'small' as const, showSearch: true, optionFilterProp: 'label', style: { width: '100%' }, popupMatchSelectWidth: false }

  return (
    <QueryLayout
      title="Invoice Details"
      rowCount={result ? result.rows.length : null}
      loading={loading}
      canExport={!!result && result.rows.length > 0}
      onOk={() => void retrieve()}
      onExcel={() => void excel()}
      filters={
        <>
          <FilterField label="Invoice Type" width={180}>
            <Select {...select} aria-label="Invoice Type" placeholder="Select Invoice Type…" loading={loadingLists} value={filter.invType}
              options={types.map((t) => ({ value: t.code, label: t.name ? `${t.code} - ${t.name}` : t.code }))}
              onChange={(v: string) => change({ invType: v, fromInvNo: undefined, toInvNo: undefined })} />
          </FilterField>
          <FilterField label="From Invoice No" width={190}>
            <Select {...select} aria-label="From Invoice No" placeholder="From…" value={filter.fromInvNo} options={invoiceOptions}
              onChange={(v: string) => change({ fromInvNo: v })} />
          </FilterField>
          <FilterField label="To Invoice No" width={190}>
            <Select {...select} aria-label="To Invoice No" placeholder="To…" value={filter.toInvNo} options={invoiceOptions}
              onChange={(v: string) => change({ toInvNo: v })} />
          </FilterField>
          <FilterField label="From Customer" width={198}>
            <Select {...select} aria-label="From Customer" placeholder="From…" loading={loadingLists} value={filter.fromParty}
              options={partyOptions} onChange={(v: string) => change({ fromParty: v })} />
          </FilterField>
          <FilterField label="To Customer" width={198}>
            <Select {...select} aria-label="To Customer" placeholder="To…" loading={loadingLists} value={filter.toParty}
              options={partyOptions} onChange={(v: string) => change({ toParty: v })} />
          </FilterField>
        </>
      }
    >
      <ResultCard
        loading={loading}
        message={!result ? (!loadingLists && types.length === 0 ? 'No scrap invoices found for this division.' : 'Select the filters and click OK to list the invoices.')
          : result.rows.length === 0 ? 'No invoices found for this selection.' : undefined}
      >
        <table style={{ width: '100%', borderCollapse: 'collapse' }} aria-label="Invoices">
          {heading(INVOICE_COLUMNS)}
          <tbody ref={body} onKeyDown={onRowKey}>
            {result?.rows.map((r, i) => (
              <tr key={r.invNo} tabIndex={i === selected ? 0 : -1} aria-selected={i === selected} onClick={() => setSelected(i)}
                style={{ background: i === selected ? '#D6E6FF' : erpRowBg(i), cursor: 'pointer', outline: 'none' }}>
                <td style={cell}>{i + 1}</td>
                <td style={{ ...cell, fontWeight: 700 }}>{r.printedNo} {r.cancelled && <Tag color="red">Cancelled</Tag>}</td>
                <td style={cell}>{r.invNo}</td>
                <td style={cell}>{day(r.invDate)}</td>
                <td style={cell}>{r.invType}</td>
                <td style={cell}>{r.partyCode}</td>
                <td style={erpTd()}>{r.partyName}</td>
                <td style={right}>{r.quantities.map((q) => <div key={q.uom}>{`${quantity(q.qty)} ${q.uom}`.trim()}</div>)}</td>
                <td style={right}>{money(r.totalAmount)}</td>
              </tr>
            ))}
          </tbody>
          {result && result.rows.length > 0 && (
            <tfoot style={{ position: 'sticky', bottom: 0 }}>
              <tr>
                <td style={totalCell} colSpan={6}>Total{live.length < result.rows.length ? ' (cancelled not included)' : ''}</td>
                <td style={totalCell}>{quantityByUnit(live.flatMap((r) => r.quantities)).map((t) => <div key={t}>{t}</div>)}</td>
                <td style={totalCell}>{money(sum(live, (r) => r.totalAmount))}</td>
              </tr>
            </tfoot>
          )}
        </table>
      </ResultCard>

      {current && (
        <ResultCard
          loading={lineRows === null}
          message={lineRows && lineRows.length === 0 ? `Invoice ${current.invNo} has no lines.` : undefined}
          style={{ flex: 1 }}
        >
          <div style={{ padding: '6px 12px', fontSize: 12, fontWeight: 600, color: '#2D3748', background: '#FAFBFD', position: 'sticky', left: 0 }}>
            Lines of Invoice {current.printedNo || current.invNo} · {current.partyName}
          </div>
          <table style={{ width: '100%', borderCollapse: 'collapse' }} aria-label="Invoice lines">
            {lineHeading}
            <tbody>
              {lineRows?.map((l, i) => (
                <tr key={`${l.scrapCode}-${i}`} style={{ background: erpRowBg(i) }}>
                  <td style={lineCell}>{i + 1}</td>
                  <td style={lineCell}>{l.scrapCode}</td>
                  <td style={lineText}>{l.scrapName}</td>
                  <td style={lineCell}>{l.hsn}</td>
                  <td style={lineCell}>{l.uom}</td>
                  <td style={lineRight}>{quantity(l.qty)}</td>
                  <td style={lineRight}>{rate(l.rate)}</td>
                  <td style={lineRight}>{money(l.amount)}</td>
                  <td style={lineRight}>{money(l.packingCharges)}</td>
                  <td style={lineRight}>{money(l.others)}</td>
                  <td style={lineRight}>{money(l.cgstPer)}</td>
                  <td style={lineRight}>{money(l.cgstAmount)}</td>
                  <td style={lineRight}>{money(l.sgstPer)}</td>
                  <td style={lineRight}>{money(l.sgstAmount)}</td>
                  <td style={lineRight}>{money(l.igstPer)}</td>
                  <td style={lineRight}>{money(l.igstAmount)}</td>
                  <td style={lineRight}>{money(l.taxableValue)}</td>
                  <td style={lineRight}>{money(l.tcsAmount)}</td>
                  <td style={lineRight}>{money(l.roundOff)}</td>
                  <td style={lineRight}>{money(l.totalAmount)}</td>
                </tr>
              ))}
            </tbody>
            {lineRows && lineRows.length > 0 && (
              <tfoot style={{ position: 'sticky', bottom: 0 }}>
                <tr>
                  <td style={lineTotal} colSpan={5}>Total</td>
                  <td style={lineTotal}>{totalQuantity(lineRows)}</td>
                  <td style={lineTotal} />
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.amount))}</td>
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.packingCharges))}</td>
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.others))}</td>
                  <td style={lineTotal} />
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.cgstAmount))}</td>
                  <td style={lineTotal} />
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.sgstAmount))}</td>
                  <td style={lineTotal} />
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.igstAmount))}</td>
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.taxableValue))}</td>
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.tcsAmount))}</td>
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.roundOff))}</td>
                  <td style={lineTotal}>{money(sum(lineRows, (l) => l.totalAmount))}</td>
                </tr>
              </tfoot>
            )}
          </table>
        </ResultCard>
      )}
    </QueryLayout>
  )
}
