import { useCallback, useMemo } from 'react'
import { useNavigate } from 'react-router-dom'
import { day, money } from '@/features/scrap-sales/queries/shared/format'
import { TransactionList, type ListColumn } from '../shared/TransactionList'
import { invoiceApi, type InvoiceListRow } from '../shared/transactionsApi'
import { useFinancialYear } from '../shared/useFinancialYear'
import { InvoiceStatusTags, statusText } from './InvoiceStatus'

// Scrap Sales > Transactions > Scrap Invoice (VB6 ScrapInvoice.frm, ModuleMenu scinvoice):
// the invoices of the login financial year. Add or open one.

export const INVOICE_ROUTE = '/scrap-sales/transactions/invoice'

export default function InvoiceListPage() {
  const navigate = useNavigate()
  const { fromDate, toDate } = useFinancialYear()
  const load = useCallback(() => invoiceApi.list(fromDate, toDate), [fromDate, toDate])
  const columns = useMemo<ListColumn<InvoiceListRow>[]>(() => [
    // The printed serial; the search finds it and the invoice number.
    { title: 'Invoice Serial', width: 140, render: (r) => <strong>{r.printedNo}</strong>, text: (r) => `${r.printedNo} ${r.invNo}` },
    { title: 'Invoice Date', width: 110, render: (r) => day(r.invDate), text: (r) => day(r.invDate) },
    { title: 'Type', width: 60, render: (r) => r.invType, text: (r) => r.invType },
    { title: 'Customer ID', width: 100, render: (r) => r.partyCode, text: (r) => r.partyCode },
    { title: 'Customer Name', render: (r) => r.partyName, text: (r) => r.partyName },
    { title: 'Invoice Amount', right: true, width: 130, render: (r) => money(r.totalAmount), text: (r) => money(r.totalAmount) },
    { title: 'Status', width: 190, render: (r) => <InvoiceStatusTags invoice={r} />, text: statusText },
  ], [])

  return (
    <TransactionList
      title="Scrap Invoice"
      columns={columns}
      load={load}
      rowKey={(r) => `${r.invType}/${r.invNo}`}
      open={(r) => void navigate(`${INVOICE_ROUTE}/${r.invType}/${r.invNo}`)}
      add={() => void navigate(`${INVOICE_ROUTE}/new`)}
      excel={(keys) => invoiceApi.excel(fromDate, toDate, keys)}
      fileName="ScrapInvoice.xlsx"
      searchPlaceholder="Search by Invoice Serial or No, Date, Customer or Status…"
    />
  )
}
