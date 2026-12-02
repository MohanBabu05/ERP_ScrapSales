import type { SetupValue } from './setupTypes'

// Lists and checks several Setup screens share.

/** VB Yes / No combo (stored 'Y' / 'N'). */
export const YES_NO_OPTIONS = [
  { value: 'Y', label: 'Yes' },
  { value: 'N', label: 'No' },
]

/** A YYYYMM value (month 01 – 12). `optional` lets 0 / empty mean "none" (Scrap Type). */
export function yearMonError(label: string, value: SetupValue, optional = false): string | undefined {
  if (value == null || value === '' || (optional && Number(value) === 0)) return undefined
  const n = Number(value)
  const month = n % 100
  return Number.isInteger(n) && n >= 190001 && n <= 299912 && month >= 1 && month <= 12
    ? undefined
    : `${label} must be in YYYYMM format (e.g. 202604)`
}

/** "To" not before "From" (both YYYYMM; 0 / empty skips the check). */
export function toBeforeFromError(from: SetupValue, to: SetupValue): string | undefined {
  const f = Number(from ?? 0)
  const t = Number(to ?? 0)
  return f > 0 && t > 0 && t < f ? 'To Year-Month cannot be before From Year-Month' : undefined
}

/** Grid text of a YYYYMM column: blank for 0. */
export const yearMonText = (value: unknown) => (value == null || Number(value) === 0 ? '' : String(value))
