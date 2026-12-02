import { api, apiHelpers } from '@/shared/api/client'
import type { ReportInvoice, ReportOption } from '@/features/scrap-sales/reports/api/reportsApi'

// Scrap Sales > Queries — api/v1/scrap-sales/queries/* (QueriesController →
// KSP_SpinRiseScrapSales_Query_*; the filter lists are the report lists over all dates).

export interface InvoiceRow {
  invNo:       string
  invType:     string
  /** The serial as printed, e.g. SS/00051/25-26. */
  printedNo:   string
  invDate:     string
  partyCode:   string
  partyName:   string
  /** The quantity of the invoice in each unit; different units are never added. */
  quantities:  { uom: string; qty: number }[]
  totalAmount: number
  cancelled:   boolean
}

export interface InvoiceLine {
  scrapCode:   string
  scrapName:   string
  uom:         string
  hsn:         string
  qty:         number
  rate:        number
  amount:      number
  packingCharges: number
  others:      number
  cgstPer:     number
  cgstAmount:  number
  sgstPer:     number
  sgstAmount:  number
  igstPer:     number
  igstAmount:  number
  taxableValue: number
  tcsAmount:   number
  roundOff:    number
  totalAmount: number
}

export interface SalesTransactionRow {
  invType:     string
  invNo:       string
  invDate:     string
  partyCode:   string
  partyName:   string
  scrapCode:   string
  scrapName:   string
  uom:         string
  rate:        number
  qty:         number
  totalAmount: number
  cancelled:   boolean
}

/** The login financial year: invoice numbers restart every year. */
export interface YearPeriod {
  fromDate: string
  toDate:   string
}

export interface InvoiceQuery extends YearPeriod {
  invType:   string
  fromInvNo: string
  toInvNo:   string
  fromParty: string
  toParty:   string
}

export type InvoiceStatus = 'A' | 'N' | 'Y'
export type GroupBy = 'INVOICE' | 'CUSTOMER' | 'SCRAP'

export interface SalesTransactionQuery {
  fromDate: string
  toDate:   string
  status:   InvoiceStatus
}

const base = 'scrap-sales/queries'
const params = (values: object) => new URLSearchParams(values as Record<string, string>).toString()
const blob = async (url: string) => (await api.get(url, { responseType: 'blob' })).data as Blob

export const queriesApi = {
  invoiceTypes: async (year: YearPeriod) =>
    (await apiHelpers.get<ReportOption[]>(`${base}/invoice-details/lookups/invoice-types?${params(year)}`)) ?? [],
  invoiceNumbers: async (invType: string, year: YearPeriod) =>
    (await apiHelpers.get<ReportInvoice[]>(`${base}/invoice-details/lookups/invoices?${params({ invType, ...year })}`)) ?? [],
  parties: async (year: YearPeriod) =>
    (await apiHelpers.get<ReportOption[]>(`${base}/invoice-details/lookups/parties?${params(year)}`)) ?? [],
  invoices: async (q: InvoiceQuery) =>
    (await apiHelpers.get<InvoiceRow[]>(`${base}/invoice-details?${params(q)}`)) ?? [],
  invoiceLines: async (invType: string, invNo: string) =>
    (await apiHelpers.get<InvoiceLine[]>(`${base}/invoice-details/lines?${params({ invType, invNo })}`)) ?? [],
  invoicesExcel: (q: InvoiceQuery) => blob(`${base}/invoice-details/export?${params(q)}`),
  salesTransactions: async (q: SalesTransactionQuery) =>
    (await apiHelpers.get<SalesTransactionRow[]>(`${base}/sales-transaction?${params(q)}`)) ?? [],
  salesTransactionsExcel: (q: SalesTransactionQuery, groupBy: GroupBy) =>
    blob(`${base}/sales-transaction/export?${params({ ...q, groupBy })}`),
}

export function saveFile(data: Blob, name: string) {
  const url = URL.createObjectURL(data)
  const link = document.createElement('a')
  link.href = url
  link.download = name
  link.click()
  URL.revokeObjectURL(url)
}
