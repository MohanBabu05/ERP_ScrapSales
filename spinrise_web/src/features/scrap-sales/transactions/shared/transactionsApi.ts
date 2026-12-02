import { api, apiHelpers, type ApiResponse } from '@/shared/api/client'

// Scrap Sales > Transactions — api/v1/scrap-sales/transactions/* (TransactionsController →
// KSP_SpinRiseScrapSales_Invoice_* and _Outpass_*).

export interface CodeName {
  code: string
  name: string
}

export interface ScrapTypeOption extends CodeName {
  uom:          string
  hsn:          string
  /** The invoice month has a Scrap Rate: its GST ID, Tax Inclusive flag and TCS % apply. */
  hasRate:      boolean
  rate:         number
  gstId:        string
  taxInclusive: boolean
  tcsPer:       number
  /** The scrap type's GST % on the invoice date; null when neither rate nor tax gives one. */
  gstPer:       number | null
}

/** An invoice type with the one GST % it bills (null = not restricted). */
export interface InvoiceTypeOption extends CodeName {
  gstRate:  number | null
  igstRate: number | null
}

export interface CustomerOption extends CodeName {
  gstinNo:      string
  gstStateCode: string
  /** R = Registered, U = Unregistered. */
  suppType:     string
  pan:          string
  areaCode:     string
  carrierCode:  string
}

export interface DeliveryAddress {
  delCode:      string
  companyName:  string
  add1:         string
  add2:         string
  add3:         string
  city:         string
  gstStateCode: string
  gstinNo:      string
}

export interface InvoiceSetup {
  parameter:    { defined: boolean; invNoEditable: boolean; eInvoice: boolean; divisionGstState: string }
  invoiceTypes: InvoiceTypeOption[]
  areas:        CodeName[]
  carriers:     CodeName[]
  banks:        CodeName[]
  scrapTypes:   ScrapTypeOption[]
  gstIds:       (CodeName & { per: number })[]
  customers:    CustomerOption[]
}

export interface InvoiceListRow {
  invType:     string
  invNo:       string
  /** The serial as printed, e.g. SS/00051/25-26. */
  printedNo:   string
  invDate:     string
  partyCode:   string
  partyName:   string
  totalAmount: number
  isCancelled: boolean
  isApproved:  boolean
  hasOutpass:  boolean
  hasIrn:      boolean
  isPrinted:   boolean
}

export interface InvoiceLine {
  sno:            number
  scrapCode:      string
  scrapName:      string
  uom:            string
  hsn:            string
  qty:            number
  rate:           number
  storedRate:     number
  taxInclusive:   boolean
  hasRate:        boolean
  gstId:          string
  gstPer:         number
  materialValue:  number
  packingCharges: number
  others:         number
  taxableValue:   number
  cgstPer:        number
  cgst:           number
  sgstPer:        number
  sgst:           number
  igstPer:        number
  igst:           number
  tcsPer:         number
  tcs:            number
  totalAmount:    number
  /** Why the line cannot be saved; blank when it can. */
  problem:        string
}

export interface InvoiceTotals {
  materialValue: number
  taxableValue:  number
  cgst:          number
  sgst:          number
  igst:          number
  tax:           number
  tcs:           number
  others:        number
  roundOff:      number
  totalAmount:   number
}

export interface InvoiceCalculation extends InvoiceTotals {
  invNo:            string
  invType:          string
  interState:       boolean
  supplyState:      string
  eInvoiceCategory: string
  /** The stored values of an unchanged invoice, not a recalculation. */
  storedValues:     boolean
  packingCharges:   number
  lines:            InvoiceLine[]
}

/** The entry fields (dates as YYYY-MM-DD). */
export interface InvoiceFields {
  invType:        string
  invNo:          string
  invDate:        string
  partyCode:      string
  delCode:        string
  areaCode:       string
  payMode:        string
  bankCode:       string
  carrierCode:    string
  vehicleNo:      string
  lrNo:           string
  lrDate:         string | null
  delDate:        string | null
  poDate:         string | null
  prepTime:       string
  remTime:        string
  consAdd1:       string
  consAdd2:       string
  consAdd3:       string
  consAdd4:       string
  bagsDetails:    string
  remarks:        string
  rcm:            string
  serviceInvoice: string
  packCharge:     number
}

export interface InvoiceLineInput {
  scrapCode: string
  qty:       number | null
  rate:      number | null
  others:    number | null
  gstId:     string
}

export type InvoiceSave = InvoiceFields & { lines: InvoiceLineInput[] }

export interface InvoiceRecord extends InvoiceFields, InvoiceTotals {
  printedNo:     string
  isPrinted:     boolean
  /** The invoice is of the current GST month. */
  sameMonth:     boolean
  canDelete:     boolean
  partyName:     string
  gstinNo:       string
  areaName?:     string
  irnNo:         string
  cancelRemarks: string
  cancelDate:    string | null
  isCancelled:   boolean
  isApproved:    boolean
  hasOutpass:    boolean
  hasIrn:        boolean
  canModify:     boolean
  canCancel:     boolean
  lines:         InvoiceLine[]
}

export interface OutpassLine {
  sno:       number
  invType:   string
  invNo:     string
  printedNo: string
  partyName: string
  scrapCode: string
  scrapName: string
  uom:       string
  qty:       number
}

export interface OutpassInvoice {
  invType:     string
  invNo:       string
  printedNo:   string
  partyName:   string
  areaCode:    string
  carrierCode: string
  vehicleNo:   string
  lines:       OutpassLine[]
}

export interface OutpassListRow {
  docNo:       string
  docDate:     string
  invDate:     string | null
  destination: string
  vehicleNo:   string
  carrierName: string
  /** The quantities per unit, e.g. "351.700 KGS, 31.600 NOS". */
  quantity:    string
  invoices:    string
}

export interface OutpassFields {
  docDate:     string
  invDate:     string
  areaCode:    string
  carrierCode: string
  vehicleNo:   string
  removalTime: string
  driverName:  string
  phoneNo:     string
  wbNetWt:     number | null
}

export type OutpassSave = OutpassFields & { invoices: { invType: string; invNo: string }[] }

export interface OutpassRecord extends OutpassFields {
  docNo:       string
  destination: string
  lines:       OutpassLine[]
}

const base = 'scrap-sales/transactions'
const query = (values: Record<string, string>) => new URLSearchParams(values).toString()
const part = encodeURIComponent

const excel = async (url: string, keys: string[]) =>
  (await api.post(url, { keys }, { responseType: 'blob' })).data as Blob

export const invoiceApi = {
  /** After the invoice is printed: a printed invoice cannot be deleted. */
  markPrinted: async (invType: string, invNo: string) => {
    await apiHelpers.post<unknown>(`${base}/invoice/${part(invType)}/${part(invNo)}/printed`, {})
  },
  setup: (date: string) => apiHelpers.get<InvoiceSetup>(`${base}/invoice/setup?${query({ date })}`),
  deliveryAddresses: async (slCode: string) =>
    (await apiHelpers.get<DeliveryAddress[]>(`${base}/invoice/delivery-addresses?${query({ slCode })}`)) ?? [],
  nextNumber: async (invType: string, date: string) =>
    (await apiHelpers.get<{ invNo: string }>(`${base}/invoice/next-number?${query({ invType, date })}`)).invNo,
  list: async (fromDate: string, toDate: string) =>
    (await apiHelpers.get<InvoiceListRow[]>(`${base}/invoice?${query({ fromDate, toDate })}`)) ?? [],
  get: (invType: string, invNo: string) =>
    apiHelpers.get<InvoiceRecord>(`${base}/invoice/${part(invType)}/${part(invNo)}`),
  calculate: (values: InvoiceSave) => apiHelpers.post<InvoiceCalculation>(`${base}/invoice/calculate`, values),
  add: (values: InvoiceSave) => apiHelpers.post<InvoiceCalculation>(`${base}/invoice`, values),
  update: (invType: string, invNo: string, values: InvoiceSave) =>
    apiHelpers.put<InvoiceCalculation>(`${base}/invoice/${part(invType)}/${part(invNo)}`, values),
  remove: async (invType: string, invNo: string) => {
    await api.delete<ApiResponse<unknown>>(`${base}/invoice/${part(invType)}/${part(invNo)}`)
  },
  cancel: (invType: string, invNo: string, remarks: string) =>
    apiHelpers.post<unknown>(`${base}/invoice/${part(invType)}/${part(invNo)}/cancel`, { remarks }),
  excel: (fromDate: string, toDate: string, keys: string[]) =>
    excel(`${base}/invoice/export?${query({ fromDate, toDate })}`, keys),
}

export const outpassApi = {
  setup: () => apiHelpers.get<{ areas: CodeName[]; carriers: CodeName[]; wbTolerancePer: number }>(`${base}/outpass/setup`),
  invoices: async (invDate: string, docNo?: string, docDate?: string) =>
    (await apiHelpers.get<OutpassInvoice[]>(
      `${base}/outpass/invoices?${query(docNo && docDate ? { invDate, docNo, docDate } : { invDate })}`)) ?? [],
  list: async (fromDate: string, toDate: string) =>
    (await apiHelpers.get<OutpassListRow[]>(`${base}/outpass?${query({ fromDate, toDate })}`)) ?? [],
  get: (docNo: string, docDate: string) => apiHelpers.get<OutpassRecord>(`${base}/outpass/${part(docNo)}/${part(docDate)}`),
  add: async (values: OutpassSave) => (await apiHelpers.post<{ docNo: string }>(`${base}/outpass`, values)).docNo,
  update: (docNo: string, docDate: string, values: OutpassSave) =>
    apiHelpers.put<unknown>(`${base}/outpass/${part(docNo)}/${part(docDate)}`, values),
  remove: async (docNo: string, docDate: string) => {
    await api.delete<ApiResponse<unknown>>(`${base}/outpass/${part(docNo)}/${part(docDate)}`)
  },
  excel: (fromDate: string, toDate: string, keys: string[]) =>
    excel(`${base}/outpass/export?${query({ fromDate, toDate })}`, keys),
}
