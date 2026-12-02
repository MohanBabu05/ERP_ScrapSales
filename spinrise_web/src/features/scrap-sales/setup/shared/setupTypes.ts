import type { ReactNode } from 'react'
import type { Dayjs } from 'dayjs'
import dayjs from 'dayjs'

// ── Scrap Sales > Setup — shared master framework ──────────────────────────
// Every Setup master (Unit, Product Type, Tax, …) is one config object read by
// the one ScrapSetupMasterPage. Layout, design, validation and messages follow
// Spinrise's Purchase Order Setup screens (features/setup/*: CategoryPage,
// TaxPage, …); only the SQL / business logic comes from the legacy VB form.
// Backend: api/v1/scrap-sales/setup/<route>, procedures KSP_SpinRiseScrapSales_<Master>_*
// (scripts in Backend "SQL Script/Setup/<Form Name>").

/** Every master's row has a code (its label / key) and a description; extra columns are allowed. */
export interface SetupRow {
  code:        string
  description: string
  [extra: string]: unknown
}

export type SetupValue = string | number | boolean | Dayjs | null | undefined
export type SetupFormValues = Record<string, SetupValue>
/** The dropdown lists the popup has loaded, by their source. */
export type SetupLookups = Record<string, { code: string; [extra: string]: unknown }[]>

interface FieldBase {
  name:       string
  label:      string
  required?:  boolean
  /** With `required`: may stay blank on Edit when the saved record has no value (old records). */
  optionalWhenBlankOnEdit?: boolean
  /** Required only for some entries, decided from the other values and the loaded dropdown lists. */
  requiredWhen?: (values: SetupFormValues, lookups: SetupLookups) => boolean
  /** Locked on Edit (VB locks it on Modify). Field 0 — the key — is always locked. */
  lockOnEdit?: boolean
  /** Locked on Edit only for some records (its value is still sent, unchanged). */
  lockOnEditIf?: (row: SetupRow) => boolean
  /** Fields whose change re-checks this field's rules (e.g. GST Number follows PAN and City). */
  dependencies?: string[]
  /** Always shown disabled and never sent (a value filled from a lookup or by the server). */
  readOnly?:  boolean
  /** Not shown on Add — the ID is generated when saved (Scrap Type, Delivery ID). */
  hideOnAdd?: boolean
  /** Not shown in the grid (shown in the popup only). */
  hideInGrid?: boolean
  /** Grid column width in px; omit for a flexible column. */
  gridWidth?: number
  /** Grid cell text (e.g. a lookup's name); defaults to the field's own value. */
  gridText?:  (row: SetupRow) => string
  /** Grid alignment; numbers default to right, the key to center. */
  gridAlign?: 'left' | 'center' | 'right'
  /** Default value on Add. */
  initial?:   SetupValue
  /** Popup heading shown above this field when it differs from the previous field's. */
  section?:   string
  /** Popup width of the field in grid units of 24 (default 24 / columns). */
  span?:      number
  /** Extra rule: return the message to show, or undefined when the value is fine. */
  validate?:  (value: SetupValue, values: SetupFormValues) => string | undefined
}

export interface SetupTextField extends FieldBase {
  kind:      'text'
  /** The column width on the table — the input refuses anything longer. */
  maxLength: number
  /** Shown and stored upper-case. */
  upper?:    boolean
  /** Required format, e.g. GST Number. */
  pattern?:  { regex: RegExp; message: string }
  /** Multi-line text box with this many rows. */
  rows?:     number
}

export interface SetupNumberField extends FieldBase {
  kind:      'number'
  min:       number
  max:       number
  precision: number
  /** Empty stays empty (sent as null) instead of 0. */
  nullable?: boolean
}

/** A fixed list (VB combo box). */
export interface SetupChoiceField extends FieldBase {
  kind:    'choice'
  options: { value: string; label: string }[]
}

/** A list read from the API (VB lookup), e.g. Notify from ig_notify. */
export interface SetupLookupField extends FieldBase {
  kind:   'lookup'
  /** api/v1/scrap-sales/setup/<source> returning [{ code, name, … }]. */
  source: string
  /** On select, copy option values into other fields: { formField: optionProperty }. */
  fills?: Record<string, string>
  /** The ID is a number on the table (e.g. Transaction ID): sent as a number, 0 when empty. */
  numeric?: boolean
}

/** A date (DatePicker, DD-MMM-YYYY as Spinrise); sent as YYYY-MM-DD. */
export interface SetupDateField extends FieldBase {
  kind: 'date'
}

/** A Yes / No checkbox (Spinrise "Active"); sent as true / false. */
export interface SetupFlagField extends FieldBase {
  kind: 'flag'
}

export type SetupField =
  | SetupTextField | SetupNumberField | SetupChoiceField | SetupLookupField | SetupDateField | SetupFlagField

export interface SetupConfig {
  /** Screen title, breadcrumb leaf and popup title ("Add <title>" / "Edit <title>"). */
  title:       string
  /** Plural used in the empty grid ("No Units found."). */
  pluralTitle: string
  /** api/v1/scrap-sales/setup/<route> */
  route:       string
  /** Another menu using this page (Masters): its breadcrumb name and API base. Default Setup. */
  menu?:       { label: string; api: string }
  icon:        ReactNode
  /** Field 0 is the key: shown bold in the grid and locked on Edit. */
  fields:      SetupField[]
  searchPlaceholder: string
  /** File name of the Excel export, without extension. */
  exportName:  string
  /** Popup width in px (PO: 420 for one column, wider for a grid). */
  modalWidth?: number
  /** Fields per row in the popup (PO Category: 1, Tax: 3). */
  columns?:    1 | 2 | 3 | 4
  /** Path after <route>/ for Edit / Delete when the key has several parts (default: row.code). */
  rowKey?:     (row: SetupRow) => string
  /** Show each field `section` as a tab in the popup (Add and Edit) instead of headings one below another. */
  sectionsAsTabs?: boolean
  /**
   * Toolbar Print button: the VB form's Crystal listing (its designer, saved as an .rpt under the
   * Crystal service's Reports folder). The logged-in division is sent as `divisionParam`.
   */
  print?: {
    /** Path under the Crystal service's Reports folder, e.g. 'ScrapSales/Setup/UnitSetupReport.rpt'. */
    reportPath:     string
    /** The report's division parameter name, e.g. '@Divcode'. */
    divisionParam:  string
  }
}

/** Date text as Spinrise shows it (DD-MMM-YYYY). */
export function formatDate(value: unknown): string {
  if (value == null || value === '') return ''
  const d = dayjs(value as string)
  return d.isValid() ? d.format('DD-MMM-YYYY') : ''
}

/** The value a field is saved as: text trimmed (and upper-cased), numbers as numbers, dates as YYYY-MM-DD. */
export function cleanValue(field: SetupField, value: SetupValue): SetupValue {
  switch (field.kind) {
    case 'number':
      if (typeof value === 'number' && Number.isFinite(value)) return value
      return field.nullable ? null : 0
    case 'flag':
      return value === true
    case 'date': {
      if (value == null || value === '') return null
      const d = dayjs(value as Dayjs | string)
      return d.isValid() ? d.format('YYYY-MM-DD') : null
    }
    case 'lookup':
      if (field.numeric) {
        const n = Number(value)
        return value == null || value === '' || !Number.isFinite(n) ? 0 : n
      }
      return value == null ? '' : String(value).trim()
    default: {
      const v = value == null ? '' : String(value).trim()
      return field.kind === 'text' && field.upper ? v.toUpperCase() : v
    }
  }
}

/** A row's value as the popup holds it (dates as Dayjs, flags as booleans, numbers as numbers). */
export function formValue(field: SetupField, value: unknown): SetupValue {
  switch (field.kind) {
    case 'number':
      if (value == null || value === '') return field.nullable ? null : 0
      return typeof value === 'number' ? value : Number(value)
    case 'flag':
      return value === true || value === 'Y'
    case 'date': {
      if (value == null || value === '') return null
      const d = dayjs(value as string)
      return d.isValid() ? d : null
    }
    case 'lookup':
      // A numeric ID of 0 means "none" — the dropdown shows empty.
      if (field.numeric && (value == null || Number(value) === 0)) return undefined
      return value == null || value === '' ? undefined : String(value)
    default:
      return value == null ? '' : String(value)
  }
}
