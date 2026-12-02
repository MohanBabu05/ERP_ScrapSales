import dayjs from 'dayjs'
import type { CrystalReportRequest } from '@/shared/api/crystalReportApi'
import type { DivisionHeader } from '../api/reportsApi'
import type { ScrapReportConfig } from './reportConfigs'

// ── Filter values of the Reports screen and the Crystal request each report needs ──
// Parameter names are the report's own (bound to its stored procedure); the Crystal service
// matches them case-insensitively. Formulas are Crystal formula text, so strings carry quotes.

export type InvoiceStatus = 'A' | 'N' | 'Y'   // All / Active / Cancelled (KSP_Scarp_SalesDaybookCust @CANINVFLG)

export interface ScrapReportFilter {
  tab: string                 // selected sub-type tab ('' = the report's first tab)
  fromDate: string            // yyyy-MM-dd
  toDate: string
  asOnDate: string
  invType: string | null
  invNo: string | null
  fromInvNo: string | null
  toInvNo: string | null
  printTypes: string[]
  dayBookInvType: string      // 'ALL' or an invoice type
  fromParty: string | null
  toParty: string | null
  status: InvoiceStatus
  fromScrap: string | null
  toScrap: string | null
}

/** The logged-in financial year and processing date (VB yfdate, yldate, pdate). */
export interface ReportPeriodBounds {
  yearFrom: string
  yearTo: string
  processingDate: string
}

export function defaultFilter(bounds: ReportPeriodBounds): ScrapReportFilter {
  const monthStart = dayjs(bounds.processingDate).startOf('month')
  const from = monthStart.isBefore(dayjs(bounds.yearFrom)) ? bounds.yearFrom : monthStart.format('YYYY-MM-DD')
  return {
    tab: '',
    fromDate: from,
    toDate: bounds.processingDate,
    asOnDate: bounds.processingDate,
    invType: null,
    invNo: null,
    fromInvNo: null,
    toInvNo: null,
    printTypes: [],
    dayBookInvType: 'ALL',
    fromParty: null,
    toParty: null,
    status: 'A',
    fromScrap: null,
    toScrap: null,
  }
}

const dmy = (d: string) => dayjs(d).format('DD/MM/YY')
const crystalText = (s: string) => `"${s.replace(/"/g, '""')}"`

/** First problem that stops the report from being generated, or null when it is ready. */
export function validateFilter(config: ScrapReportConfig, f: ScrapReportFilter): string | null {
  const { filters } = config
  if (filters.invoice) {
    if (!f.invType) return 'Select the Invoice Type.'
    if (filters.invoice === 'single' && !f.invNo) return 'Select the Invoice No.'
    if (filters.invoice === 'range') {
      if (!f.fromInvNo || !f.toInvNo) return 'Select the From and To Invoice No.'
      if (f.fromInvNo > f.toInvNo) return 'From Invoice No should not be greater than To Invoice No.'
    }
  }
  if (filters.printTypes && f.printTypes.length === 0) return 'Select the Print Type.'
  if (filters.period) {
    if (!f.fromDate || !f.toDate) return 'Select the From and To Date.'
    if (f.fromDate > f.toDate) return 'From Date should not be greater than To Date.'
  }
  if (filters.asOnDate && !f.asOnDate) return 'Select the Date.'
  if (filters.dayBook) {
    if (!f.fromParty || !f.toParty) return 'Select the From and To Party.'
    if (f.fromParty > f.toParty) return 'From Party should not be greater than To Party.'
  }
  if (filters.scrapTypes) {
    if (!f.fromScrap || !f.toScrap) return 'Select the From and To Scrap Type.'
    if (f.fromScrap > f.toScrap) return 'From Scrap Type should not be greater than To Scrap Type.'
  }
  return null
}

export interface RequestContext {
  divCode: string
  bounds: ReportPeriodBounds
  header: DivisionHeader
}

export function buildRequest(config: ScrapReportConfig, f: ScrapReportFilter, ctx: RequestContext): CrystalReportRequest {
  const div = ctx.divCode
  const headings = { div: crystalText(ctx.header.printName), UNIT: crystalText(ctx.header.unitName) }
  const base = { reportPath: config.reportPath }

  switch (config.id) {
    case 'scrap-invoice':   // both tabs print the same GST Crystal invoice, as the ERP 7.4 screen does
      return {
        ...base,
        parameters: { '@DIVCODE': div, '@INV_NO': f.invNo, '@INV_TYPE': f.invType },
        formulas: { invHead: crystalText(f.printTypes[0] ?? '') },
      }
    case 'sales-summary':   // not a Crystal report: the screen reads it from the API
      throw new Error('Sales Summary has no Crystal report.')
    case 'delivery-challan':
      return {
        ...base,
        parameters: {
          '@DIVCODE': div, '@FINV_NO': f.fromInvNo, '@TINV_NO': f.toInvNo, '@INV_TYPE': f.invType,
          '@PrintTypes': f.printTypes.join('|'),
        },
      }
    case 'covering-letter':
      return { ...base, parameters: { '@Divcode': div, '@Invno': f.invNo, '@Invtype': f.invType } }
    case 'sales-day-book':
      return {
        ...base,
        parameters: {
          name: ctx.header.printName,
          description: `Sales Daybook From ${dmy(f.fromDate)} To ${dmy(f.toDate)}`,
          '@DIVCODE': div,
          '@FDATE': dayjs(f.fromDate).format('YYYY/MM/DD'),
          '@TDATE': dayjs(f.toDate).format('YYYY/MM/DD'),
          '@INVTYPE': f.dayBookInvType,
          '@FCUST': f.fromParty,
          '@TCUST': f.toParty,
          '@CANINVFLG': f.status,
        },
      }
    case 'stock-statement':
      return {
        ...base,
        parameters: { '@Divcode': div, '@Fdate': f.fromDate, '@Tdate': f.toDate, '@FProductCode': f.fromScrap, '@TProductCode': f.toScrap },
        formulas: { sdate: crystalText(`Stock Statement from ${dmy(f.fromDate)} to ${dmy(f.toDate)}`), ...headings },
      }
    case 'stock-on-date':
      return {
        ...base,
        parameters: {
          '@divcode': div, '@yfdate': ctx.bounds.yearFrom, '@yldate': ctx.bounds.yearTo, '@pdate': f.asOnDate,
          '@fItem': f.fromScrap, '@TItem': f.toScrap,
        },
      }
    case 'sales-rate':
      return {
        ...base,
        parameters: { '@DIVCODE': div, '@FDATE': f.fromDate, '@TDATE': f.toDate, '@FSCRAPTYPE': f.fromScrap, '@TSCRAPTYPE': f.toScrap },
      }
  }
}

/** The selected sub-type tab of a report that has tabs. */
export function selectedTab(config: ScrapReportConfig, f: ScrapReportFilter) {
  return config.tabs?.find((t) => t.id === f.tab) ?? config.tabs?.[0]
}

/** "Report Type" on the summary card and preview tag: the selected tab, else what the report is selected by. */
export function reportTypeLabel(config: ScrapReportConfig, f: ScrapReportFilter): string {
  return selectedTab(config, f)?.label ?? config.basis
}

/** One-line description of the selection, for the summary card. */
export function filterSummary(config: ScrapReportConfig, f: ScrapReportFilter): string {
  const { filters } = config
  if (filters.invoice === 'single') return f.invNo ? `${f.invType} · Invoice ${f.invNo}` : 'No invoice selected'
  if (filters.invoice === 'range')
    return f.fromInvNo && f.toInvNo ? `${f.invType} · ${f.fromInvNo} – ${f.toInvNo}` : 'No invoice range selected'
  if (filters.dayBook) {
    const type = f.dayBookInvType === 'ALL' ? 'All types' : f.dayBookInvType
    const status = f.status === 'A' ? 'All' : f.status === 'N' ? 'Active' : 'Cancelled'
    return `${type} · ${status} invoices`
  }
  if (filters.status) return f.status === 'A' ? 'All invoices' : f.status === 'N' ? 'Active invoices' : 'Cancelled invoices'
  if (filters.scrapTypes) return f.fromScrap && f.toScrap ? `Scrap Type ${f.fromScrap} – ${f.toScrap}` : 'No scrap type range'
  return 'Date range only'
}

/** Date range label for the summary card and preview tag. */
export function dateLabel(config: ScrapReportConfig, f: ScrapReportFilter, bounds: ReportPeriodBounds): string {
  const fmt = (d: string) => dayjs(d).format('DD MMM YY')
  if (config.filters.period) return f.fromDate && f.toDate ? `${fmt(f.fromDate)} – ${fmt(f.toDate)}` : 'Not configured'
  if (config.filters.asOnDate) return f.asOnDate ? `As on ${fmt(f.asOnDate)}` : 'Not configured'
  return `FY ${dayjs(bounds.yearFrom).format('YYYY')}-${dayjs(bounds.yearTo).format('YY')}`
}
