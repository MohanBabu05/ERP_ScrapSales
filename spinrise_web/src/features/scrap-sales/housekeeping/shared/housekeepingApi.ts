import { apiHelpers } from '@/shared/api/client'

// Scrap Sales > House Keeping — api/v1/scrap-sales/housekeeping/* (HouseKeepingController →
// KSP_SpinRiseScrapSales_Parameter_* and _ProcessingDate_Check).

export type YesNo = 'Y' | 'N'

export interface ScrapParameter {
  invNoEdit:         YesNo
  assessableRound:   number
  taxRound:          number
  cgstRound:         number
  sgstRound:         number
  igstRound:         number
  tcsRound:          number
  invoiceTotalRound: number
  taxAddForTcs:      YesNo
  taxIncludesTcs:    YesNo
  packingForTax:     YesNo
  packingForTcs:     YesNo
  eInvoice:          YesNo
  eInvoiceUrl:       string
  /** TCS % for a buyer without PAN; blank = the Scrap Rate TCS %. */
  tcsPerNoPan:       number | null
  /** Y / N: Others charge in the taxable value. */
  othersForTax:      string
  /** Y / N: an invoice may not exceed the scrap stock. */
  stockCheck:        string
  /** Weighbridge difference allowed without a warning, %; blank = 1. */
  wbTolerancePer:    number | null
}

export interface ProcessingDateInfo {
  processingDate: string
  yearFrom:       string
  yearTo:         string
}

const base = 'scrap-sales/housekeeping'

export const housekeepingApi = {
  /** The logged-in division's row, or null when it has none yet. */
  getParameter: async () => (await apiHelpers.get<ScrapParameter | null>(`${base}/parameter`)) ?? null,
  addParameter: (values: ScrapParameter) => apiHelpers.post<void>(`${base}/parameter`, values),
  updateParameter: (values: ScrapParameter) => apiHelpers.put<void>(`${base}/parameter`, values),
  checkProcessingDate: (date: string) =>
    apiHelpers.get<ProcessingDateInfo>(`${base}/processing-date/check?date=${encodeURIComponent(date)}`),
}
