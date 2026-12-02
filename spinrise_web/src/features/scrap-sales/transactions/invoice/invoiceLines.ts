import type { InvoiceLine, InvoiceLineInput } from '../shared/transactionsApi'

export type LineRow = InvoiceLineInput & { key: number }

let lastKey = 0

export const newLine = (): LineRow => ({ key: ++lastKey, scrapCode: '', qty: null, rate: null, others: null, gstId: '' })

export const lineOf = (l: InvoiceLine): LineRow =>
  ({ key: ++lastKey, scrapCode: l.scrapCode, qty: l.qty, rate: l.rate, others: l.others, gstId: l.gstId })

/** A line nothing was typed on; it is not saved. */
export const isBlank = (r: InvoiceLineInput) => !r.scrapCode && !r.qty && !r.rate && !r.others

export const toInput = ({ scrapCode, qty, rate, others, gstId }: LineRow): InvoiceLineInput =>
  ({ scrapCode, qty, rate, others, gstId })
