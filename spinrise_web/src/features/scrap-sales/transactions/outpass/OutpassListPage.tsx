import { useCallback, useMemo } from 'react'
import { useNavigate } from 'react-router-dom'
import { day } from '@/features/scrap-sales/queries/shared/format'
import { TransactionList, type ListColumn } from '../shared/TransactionList'
import { outpassApi, type OutpassListRow } from '../shared/transactionsApi'
import { useFinancialYear } from '../shared/useFinancialYear'

// Scrap Sales > Transactions > Scrap OutPass (VB6 frmOutpass.frm, ModuleMenu mnuoutpass):
// the OutPasses of the login financial year. Add or open one.

export const OUTPASS_ROUTE = '/scrap-sales/transactions/outpass'

const dateKey = (v: string) => v.slice(0, 10)

export default function OutpassListPage() {
  const navigate = useNavigate()
  const { fromDate, toDate } = useFinancialYear()
  const load = useCallback(() => outpassApi.list(fromDate, toDate), [fromDate, toDate])
  const columns = useMemo<ListColumn<OutpassListRow>[]>(() => [
    { title: 'OutPass No', width: 100, render: (r) => <strong>{r.docNo}</strong>, text: (r) => r.docNo },
    { title: 'OutPass Date', width: 110, render: (r) => day(r.docDate), text: (r) => day(r.docDate) },
    { title: 'Invoice Date', width: 110, render: (r) => day(r.invDate ?? ''), text: (r) => day(r.invDate ?? '') },
    { title: 'Invoices', width: 240, render: (r) => r.invoices, text: (r) => r.invoices },
    { title: 'Destination', width: 130, render: (r) => r.destination, text: (r) => r.destination },
    { title: 'Vehicle No', width: 140, render: (r) => r.vehicleNo, text: (r) => r.vehicleNo },
    { title: 'Carrier', width: 130, render: (r) => r.carrierName, text: (r) => r.carrierName },
    { title: 'Quantity', right: true, width: 190, render: (r) => r.quantity, text: (r) => r.quantity },
  ], [])

  return (
    <TransactionList
      title="Scrap OutPass"
      columns={columns}
      load={load}
      rowKey={(r) => `${r.docNo}/${dateKey(r.docDate)}`}
      open={(r) => void navigate(`${OUTPASS_ROUTE}/${r.docNo}/${dateKey(r.docDate)}`)}
      add={() => void navigate(`${OUTPASS_ROUTE}/new`)}
      excel={(keys) => outpassApi.excel(fromDate, toDate, keys)}
      fileName="ScrapOutPass.xlsx"
      searchPlaceholder="Search by OutPass No, Date, Invoice, Destination or Vehicle…"
    />
  )
}
