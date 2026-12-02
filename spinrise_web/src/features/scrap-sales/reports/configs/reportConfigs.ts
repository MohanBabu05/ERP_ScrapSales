// ── Scrap Sales > Reports — the "Report Module" dropdown ─────────────────────
// The ERP 7.4 Reports menu, same order. Not listed: Receipt Register (hidden there for this
// customer, s&dmdi.frm) and Check List (a dot-matrix text print, not needed here). Sales Summary
// (screen + Excel, QA 27-Nov-2026) is added at the end. Spinrise PO keeps Daily / Periodical / MIS
// screens; Scrap Sales has one "Reports" screen.
// The .rpt files are in CrystalReportService\Reports\ScrapSales\Reports.

export type ScrapReportId =
  | 'scrap-invoice'
  | 'delivery-challan'
  | 'sales-summary'
  | 'covering-letter'
  | 'sales-day-book'
  | 'stock-statement'
  | 'stock-on-date'
  | 'sales-rate'

/** What the report is selected by — shown on the summary card and the preview tag. */
export type ReportBasis = 'Invoice' | 'Invoice Range' | 'Period' | 'As on Date'

/** A sub-type of a report, shown as a tab in the "Report Configuration" card (as Spinrise PO's report tabs). */
export interface ReportTab {
  id: string
  label: string
}

export interface ScrapReportConfig {
  id: ScrapReportId
  title: string
  /** Path under the Crystal service's Reports folder. */
  reportPath: string
  orientation: 'Portrait' | 'Landscape'
  basis: ReportBasis
  /** "Ready to Generate" hint. */
  hint: string
  /** The menu's sub-items (a, b, …), first one selected. Omit for a report without sub-items. */
  tabs?: readonly ReportTab[]
  /** 'excel' = shown as a table on the screen with an Excel download; default is the Crystal PDF. */
  output?: 'excel'
  /** Which filter cards the report shows. */
  filters: {
    invoice?: 'single' | 'range'
    printTypes?: 'single' | 'multi'
    period?: boolean
    asOnDate?: boolean
    dayBook?: boolean        // invoice type (All / type), party range, invoice status
    scrapTypes?: boolean
    status?: boolean         // invoice status: All / Active / Cancelled
  }
}

const folder = 'ScrapSales/Reports'

export const REPORT_CONFIGS: readonly ScrapReportConfig[] = [
  {
    id: 'scrap-invoice',
    title: 'Scrap Invoice',
    reportPath: `${folder}/ScrapInvoiceReport.rpt`,
    orientation: 'Portrait',
    basis: 'Invoice',
    hint: 'Select the invoice type, the invoice and the print copy, then generate the GST invoice.',
    tabs: [
      { id: 'plain', label: 'Plain Print' },
      { id: 'preprint', label: 'Pre Print' },
    ],
    filters: { invoice: 'single', printTypes: 'single' },
  },
  {
    id: 'covering-letter',
    title: 'Covering Letter',
    reportPath: `${folder}/CoveringLetterReport.rpt`,
    orientation: 'Portrait',
    basis: 'Invoice',
    hint: 'Select the invoice type and the invoice to print its covering letter.',
    filters: { invoice: 'single' },
  },
  {
    id: 'sales-day-book',
    title: 'Sales Day Book',
    reportPath: `${folder}/SalesDayBookReport.rpt`,
    orientation: 'Landscape',
    basis: 'Period',
    hint: 'Scrap sales invoices of the period by invoice type and party, with GST and TCS totals.',
    filters: { period: true, dayBook: true },
  },
  {
    id: 'stock-statement',
    title: 'Stock Statement',
    reportPath: `${folder}/StockStatementReport.rpt`,
    orientation: 'Portrait',
    basis: 'Period',
    hint: 'Opening, receipts, sales, adjustments and closing stock of each scrap type for the period.',
    filters: { period: true, scrapTypes: true },
  },
  {
    id: 'stock-on-date',
    title: 'Stock on Date',
    reportPath: `${folder}/StockOnDateReport.rpt`,
    orientation: 'Portrait',
    basis: 'As on Date',
    hint: 'Closing stock quantity, rate and value of each scrap type as on the selected date.',
    filters: { asOnDate: true, scrapTypes: true },
  },
  {
    id: 'sales-rate',
    title: 'Sales Rate',
    reportPath: `${folder}/SalesRateReport.rpt`,
    orientation: 'Portrait',
    basis: 'Period',
    hint: 'Rate at which each scrap type was last sold to each party in the period.',
    filters: { period: true, scrapTypes: true },
  },
  {
    id: 'delivery-challan',
    title: 'Delivery Challan',
    reportPath: `${folder}/DeliveryChallanReport.rpt`,
    orientation: 'Portrait',
    basis: 'Invoice Range',
    hint: 'Select the invoice type, the invoice range and one or more print copies. Each copy prints on its own page.',
    filters: { invoice: 'range', printTypes: 'multi' },
  },
  {
    id: 'sales-summary',
    title: 'Sales Summary',
    reportPath: '',
    orientation: 'Landscape',
    basis: 'Period',
    hint: 'Totals of the period by party, by scrap type, or by HSN and GST %. They add up to the Sales Day Book.',
    tabs: [
      { id: 'PARTY', label: 'Party-wise' },
      { id: 'SCRAP', label: 'Scrap Type-wise' },
      { id: 'TAX', label: 'Tax / HSN' },
    ],
    output: 'excel',
    filters: { period: true, status: true },
  },
]

export function getReportConfig(id: string | null | undefined): ScrapReportConfig | null {
  return REPORT_CONFIGS.find((r) => r.id === id) ?? null
}
