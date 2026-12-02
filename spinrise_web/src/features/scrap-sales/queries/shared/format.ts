import dayjs from 'dayjs'

// A value an older API does not send shows blank instead of stopping the screen.
export const money = (v: number) =>
  Number.isFinite(v) ? v.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : ''
export const quantity = (v: number) => v.toLocaleString('en-IN', { minimumFractionDigits: 3, maximumFractionDigits: 3 })
export const rate = (v: number) => v.toLocaleString('en-IN', { minimumFractionDigits: 3, maximumFractionDigits: 3 })
export const day = (v: string) => (v ? dayjs(v).format('DD-MMM-YYYY') : '')
export const sum = <T>(rows: T[], value: (row: T) => number) => rows.reduce((total, row) => total + (value(row) || 0), 0)

/** Quantities added per unit, as "1,200.000 KGS"; different units are never added together. */
export function quantityByUnit(rows: { qty: number; uom: string }[]): string[] {
  const totals = new Map<string, number>()
  for (const r of rows) {
    const unit = r.uom.toUpperCase()
    totals.set(unit, (totals.get(unit) ?? 0) + (r.qty || 0))
  }
  return [...totals].sort(([a], [b]) => a.localeCompare(b)).map(([unit, qty]) => `${quantity(qty)} ${unit}`.trim())
}

/** Total quantity of rows; blank when they are in different units, which cannot be added. */
export function totalQuantity(rows: { qty: number; uom: string }[]): string {
  if (new Set(rows.map((r) => r.uom.toUpperCase())).size > 1) return ''
  return quantity(sum(rows, (r) => r.qty))
}
