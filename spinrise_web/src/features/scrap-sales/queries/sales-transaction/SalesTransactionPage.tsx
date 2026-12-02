import { Fragment, useCallback, useMemo, useRef, useState } from 'react'
import { DatePicker, Segmented, Select, Tag } from 'antd'
import dayjs, { type Dayjs } from 'dayjs'
import { notifyError } from '@/shared/lib/notificationHelper'
import { erpRowBg, erpTd, erpTh } from '@/shared/styles/erpTable'
import { useAuthStore } from '@/store/authStore'
import { errorMessage } from '@/features/scrap-sales/setup/shared/setupApi'
import {
  queriesApi, saveFile, type GroupBy, type InvoiceStatus, type SalesTransactionQuery, type SalesTransactionRow,
} from '../shared/queriesApi'
import { FilterField, QueryLayout, ResultCard } from '../shared/QueryLayout'
import { day, money, quantity, rate, sum, totalQuantity } from '../shared/format'

// Scrap Sales > Queries > Sales Transaction (VB6 Frm_Rpt_Pivot.frm "Scrap Invoice List",
// ModuleMenu mnu_SalesTRansactionPivot). ERP 7.4 showed a pivot of Invoice No > Customer > Unit >
// Rate with Total Qty and Total Amount between two dates (financial year start to processing date).
// Here the same rows are grouped by Invoice No, Customer or Scrap Type, with a total for each group.
// Quantities in different units are not added; cancelled invoices are not added unless only they
// are listed.

const ISO = 'YYYY-MM-DD'

const GROUPS: { value: GroupBy; label: string; key: (r: SalesTransactionRow) => string }[] = [
  { value: 'INVOICE', label: 'Invoice No', key: (r) => `${r.invNo} (${r.invType})` },
  { value: 'CUSTOMER', label: 'Customer', key: (r) => `${r.partyCode} - ${r.partyName}` },
  { value: 'SCRAP', label: 'Scrap Type', key: (r) => `${r.scrapCode} - ${r.scrapName}` },
]

const COLUMNS = ['Invoice No', 'Invoice Date', 'Customer Name', 'Scrap Name', 'UOM', 'Rate', 'Quantity', 'Total Amount']
const RIGHT = new Set(['Rate', 'Quantity', 'Total Amount'])

const cell = erpTd({ whiteSpace: 'nowrap' })
const right = erpTd({ textAlign: 'right', whiteSpace: 'nowrap' })
const groupCell = erpTd({ fontWeight: 700, background: '#E4ECF7' })
const subCell = erpTd({ fontWeight: 600, background: '#F4F6F9', textAlign: 'right', whiteSpace: 'nowrap' })
const grandCell = erpTd({ fontWeight: 700, background: '#D6E6FF', textAlign: 'right', whiteSpace: 'nowrap' })

export default function SalesTransactionPage() {
  const session = useAuthStore((s) => s.session)
  // ERP 7.4: financial year start to processing date.
  const defaults = useMemo(() => {
    const yearEnd = dayjs(session?.financialYearEnd)
    const processing = dayjs(session?.loginDate)
    return {
      fromDate: yearEnd.subtract(1, 'year').add(1, 'day').format(ISO),
      toDate: (processing.isAfter(yearEnd) ? yearEnd : processing).format(ISO),
    }
  }, [session?.financialYearEnd, session?.loginDate])

  const [filter, setFilter] = useState<SalesTransactionQuery>(() => ({ ...defaults, status: 'A' }))
  const [groupBy, setGroupBy] = useState<GroupBy>('INVOICE')
  const [result, setResult] = useState<{ query: SalesTransactionQuery; rows: SalesTransactionRow[] } | null>(null)
  const [loading, setLoading] = useState(false)
  const request = useRef(0)

  // A changed selection removes the rows that were read for the old one.
  const change = (patch: Partial<SalesTransactionQuery>) => {
    request.current += 1
    setFilter((f) => ({ ...f, ...patch }))
    setResult(null)
    setLoading(false)
  }

  const retrieve = useCallback(async () => {
    if (filter.fromDate > filter.toDate) { notifyError('From Date should not be greater than To Date'); return }
    const mine = ++request.current
    setLoading(true)
    setResult(null)
    try {
      const rows = await queriesApi.salesTransactions(filter)
      if (mine === request.current) setResult({ query: filter, rows })
    } catch (e) {
      if (mine === request.current) notifyError(errorMessage(e, 'The sales transactions could not be loaded.'))
    } finally {
      if (mine === request.current) setLoading(false)
    }
  }, [filter])

  const groups = useMemo(() => {
    const key = GROUPS.find((g) => g.value === groupBy)!.key
    const map = new Map<string, SalesTransactionRow[]>()
    for (const row of result?.rows ?? []) {
      const name = key(row)
      const list = map.get(name)
      if (list) list.push(row)
      else map.set(name, [row])
    }
    return [...map].sort(([a], [b]) => a.localeCompare(b))
  }, [result, groupBy])

  const onlyCancelled = result?.query.status === 'Y'
  const counted = (rows: SalesTransactionRow[]) => (onlyCancelled ? rows : rows.filter((r) => !r.cancelled))

  const totalRow = (label: string, rows: SalesTransactionRow[], style: typeof subCell) => {
    const added = counted(rows)
    return (
      <tr>
        <td style={style} colSpan={6}>{label}{added.length < rows.length ? ' (cancelled not included)' : ''}</td>
        <td style={style}>{added.length ? totalQuantity(added) : quantity(0)}</td>
        <td style={style}>{money(sum(added, (r) => r.totalAmount))}</td>
      </tr>
    )
  }

  const excel = async () => {
    if (!result) return
    try {
      saveFile(await queriesApi.salesTransactionsExcel(result.query, groupBy),
        `SalesTransaction_${result.query.fromDate}_${result.query.toDate}.xlsx`)
    } catch (e) {
      notifyError(errorMessage(e, 'The sales transactions could not be exported.'))
    }
  }

  const picker = { size: 'small' as const, format: 'DD-MMM-YYYY', allowClear: false, style: { width: '100%' } }

  return (
    <QueryLayout
      title="Sales Transaction"
      rowCount={result ? result.rows.length : null}
      loading={loading}
      canExport={!!result && result.rows.length > 0}
      onOk={() => void retrieve()}
      onExcel={() => void excel()}
      filters={
        <>
          <FilterField label="From Date" width={160}>
            <DatePicker {...picker} aria-label="From Date" value={dayjs(filter.fromDate)}
              disabledDate={(d: Dayjs) => d.isAfter(dayjs(filter.toDate), 'day')}
              onChange={(d: Dayjs | null) => { if (d) change({ fromDate: d.format(ISO) }) }} />
          </FilterField>
          <FilterField label="To Date" width={160}>
            <DatePicker {...picker} aria-label="To Date" value={dayjs(filter.toDate)}
              disabledDate={(d: Dayjs) => d.isBefore(dayjs(filter.fromDate), 'day')}
              onChange={(d: Dayjs | null) => { if (d) change({ toDate: d.format(ISO) }) }} />
          </FilterField>
          <FilterField label="Invoices" width={170}>
            <Select size="small" aria-label="Invoices" value={filter.status} onChange={(v: InvoiceStatus) => change({ status: v })}
              options={[{ value: 'A', label: 'All' }, { value: 'N', label: 'Not Cancelled' }, { value: 'Y', label: 'Cancelled' }]} />
          </FilterField>
          <FilterField label="Group By" width={290}>
            <Segmented block size="small" value={groupBy} onChange={(v) => setGroupBy(v as GroupBy)}
              options={GROUPS.map((g) => ({ value: g.value, label: g.label }))} />
          </FilterField>
        </>
      }
    >
      <ResultCard
        loading={loading}
        message={!result ? 'Set the filters and click OK to list the sales transactions.'
          : result.rows.length === 0 ? 'No invoices found for this selection.' : undefined}
      >
        <table style={{ width: '100%', borderCollapse: 'collapse' }} aria-label="Sales transactions">
          <thead>
            <tr>{COLUMNS.map((c) => <th key={c} style={erpTh({ textAlign: RIGHT.has(c) ? 'right' : 'left', whiteSpace: 'nowrap' })}>{c}</th>)}</tr>
          </thead>
          <tbody>
            {groups.map(([name, rows]) => (
              <Fragment key={name}>
                <tr><td style={groupCell} colSpan={COLUMNS.length}>{name}</td></tr>
                {rows.map((r, i) => (
                  <tr key={`${r.invType}-${r.invNo}-${r.scrapCode}-${r.rate}-${i}`} style={{ background: erpRowBg(i) }}>
                    <td style={cell}>{r.invNo} {r.cancelled && <Tag color="red">Cancelled</Tag>}</td>
                    <td style={cell}>{day(r.invDate)}</td>
                    <td style={erpTd()}>{r.partyName}</td>
                    <td style={erpTd()}>{r.scrapName}</td>
                    <td style={cell}>{r.uom}</td>
                    <td style={right}>{rate(r.rate)}</td>
                    <td style={right}>{quantity(r.qty)}</td>
                    <td style={right}>{money(r.totalAmount)}</td>
                  </tr>
                ))}
                {totalRow(`Total of ${name}`, rows, subCell)}
              </Fragment>
            ))}
          </tbody>
          {result && result.rows.length > 0 && (
            <tfoot style={{ position: 'sticky', bottom: 0 }}>{totalRow('Grand Total', result.rows, grandCell)}</tfoot>
          )}
        </table>
      </ResultCard>
    </QueryLayout>
  )
}
