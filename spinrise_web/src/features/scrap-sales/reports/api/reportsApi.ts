import { api, apiHelpers } from '@/shared/api/client'

// Filter lists of the Scrap Sales > Reports screen — api/v1/scrap-sales/reports/lookups/*
// (ReportsController → KSP_SpinRiseScrapSales_Report_* procedures).

export interface ReportOption {
  code: string
  name: string
}

export interface ReportInvoice {
  invNo: string
  /** The serial as printed, e.g. SS/00051/25-26. */
  printedNo?: string
  invDate: string
  partyCode?: string | null
  partyName?: string | null
  totalAmount?: number | null
  cancelled: boolean
}

export interface DivisionHeader {
  printName: string
  unitName: string
}

const base = 'scrap-sales/reports/lookups'
const period = (fromDate: string, toDate: string) =>
  `fromDate=${encodeURIComponent(fromDate)}&toDate=${encodeURIComponent(toDate)}`

export interface SalesSummaryRow {
  code: string
  name: string
  extra: string
  gstPer?: number | null
  invoices: number
  qty: number
  /** Qty by unit: quantities of different units are never added. */
  quantities: { uom: string; qty: number }[]
  taxable: number
  cgst: number
  sgst: number
  igst: number
  tcs: number
  others: number
  total: number
  invoiceAmount?: number | null
}

export interface SalesSummaryQuery {
  fromDate: string
  toDate: string
  groupBy: string
  status: string
}

const summaryQuery = (q: SalesSummaryQuery) =>
  `${period(q.fromDate, q.toDate)}&groupBy=${encodeURIComponent(q.groupBy)}&status=${encodeURIComponent(q.status)}`

export const reportsApi = {
  salesSummary: async (q: SalesSummaryQuery) =>
    (await apiHelpers.get<SalesSummaryRow[]>(`scrap-sales/reports/sales-summary?${summaryQuery(q)}`)) ?? [],
  salesSummaryExcel: async (q: SalesSummaryQuery) =>
    (await api.get(`scrap-sales/reports/sales-summary/export?${summaryQuery(q)}`, { responseType: 'blob' })).data as Blob,
  invoiceTypes: async (fromDate: string, toDate: string) =>
    (await apiHelpers.get<ReportOption[]>(`${base}/invoice-types?${period(fromDate, toDate)}`)) ?? [],
  invoices: async (invType: string, fromDate: string, toDate: string) =>
    (await apiHelpers.get<ReportInvoice[]>(
      `${base}/invoices?invType=${encodeURIComponent(invType)}&${period(fromDate, toDate)}`)) ?? [],
  printTypes: async () => (await apiHelpers.get<string[]>(`${base}/print-types`)) ?? [],
  parties: async (fromDate: string, toDate: string) =>
    (await apiHelpers.get<ReportOption[]>(`${base}/parties?${period(fromDate, toDate)}`)) ?? [],
  scrapTypes: async () => (await apiHelpers.get<ReportOption[]>(`${base}/scrap-types`)) ?? [],
  divisionHeader: async () =>
    (await apiHelpers.get<DivisionHeader>(`${base}/division-header`)) ?? { printName: '', unitName: '' },
}
