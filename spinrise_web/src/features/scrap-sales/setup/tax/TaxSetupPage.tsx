import dayjs, { type Dayjs } from 'dayjs'
import { PercentageOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../shared/setupApi'
import { YES_NO_OPTIONS } from '../shared/setupOptions'
import type { SetupConfig, SetupField, SetupRow } from '../shared/setupTypes'

// Scrap Sales > Setup > Tax — dbo.ig_tax (business logic from VB6 Taxcode.frm), ModuleMenu mnutax.
// ig_tax is shared with Purchase Order, so the list / add / modify procedures are Spinrise PO's
// Tax Master ones and this screen has the same fields, labels and rules as PO Setup > Tax
// (TaxFormModal.tsx: 3 columns, GL ID dropdowns, Effective dates, Active). Delete also checks
// the Scrap records that use a Tax ID (KSP_SpinRiseScrapSales_Tax_Delete).

export interface TaxRow extends SetupRow {
  abbreviation:   string
  statusOfTaxPer: string
  taxPer:         number
  itc:            number | null
  itcExclude:     string
  surchargePer:   number | null
  effFromDate:    string | null
  effToDate:      string | null
  isActive:       boolean
}

const GL_SOURCE = 'tax/lookups/gl'

const gl = (name: string, label: string, showInGrid = false): SetupField => ({
  kind: 'lookup', name, label, source: GL_SOURCE, hideInGrid: !showInGrid, gridWidth: 100,
})

const CONFIG: SetupConfig = {
  title: 'Tax',
  pluralTitle: 'Taxes',
  route: 'tax',
  icon: <PercentageOutlined />,
  searchPlaceholder: 'Search by Tax ID, Name or Abbreviation…',
  exportName: 'Tax',
  // Print = the VB Taxcode.frm Crystal listing (designer Cry_setup_tax), division in @divcode.
  print: { reportPath: 'ScrapSales/Setup/TaxSetupReport.rpt', divisionParam: '@divcode' },
  modalWidth: 860,
  columns: 3,
  fields: [
    { kind: 'text', name: 'code', label: 'Tax ID', maxLength: 3, upper: true, required: true, gridWidth: 80 },
    { kind: 'text', name: 'description', label: 'Tax Name', maxLength: 25, upper: true, required: true },
    { kind: 'text', name: 'abbreviation', label: 'Abbreviation', maxLength: 5, upper: true, required: true, gridWidth: 110 },
    { kind: 'choice', name: 'statusOfTaxPer', label: 'Status of Tax %', options: YES_NO_OPTIONS, required: true, initial: 'Y', gridWidth: 120, gridAlign: 'center' },
    { kind: 'number', name: 'taxPer', label: 'Tax %', min: 0, max: 999.99, precision: 2, required: true, initial: 0, gridWidth: 80 },
    {
      kind: 'number', name: 'itc', label: 'ITC', min: 0, max: 999.99, precision: 2, nullable: true, gridWidth: 70,
      validate: (value, values) =>
        typeof value === 'number' && typeof values.taxPer === 'number' && value > values.taxPer
          ? 'ITC (Tax Credit %) cannot be greater than Tax %'
          : undefined,
    },
    { kind: 'choice', name: 'itcExclude', label: 'ITC Exclude', options: YES_NO_OPTIONS, required: true, initial: 'N', gridWidth: 100, gridAlign: 'center' },
    { kind: 'number', name: 'surchargePer', label: 'Surcharge %', min: 0, max: 999.99, precision: 2, nullable: true, hideInGrid: true },
    gl('itcGlCode', 'ITC GL ID'),
    gl('cgstGlCode', 'CGST GL ID', true),
    gl('sgstGlCode', 'SGST GL ID', true),
    gl('igstGlCode', 'IGST GL ID', true),
    { kind: 'date', name: 'effFromDate', label: 'Effective From Date', required: true, initial: dayjs().startOf('day'), gridWidth: 130 },
    {
      kind: 'date', name: 'effToDate', label: 'Effective To Date', gridWidth: 130,
      validate: (value, values) =>
        value && values.effFromDate && (value as Dayjs).isBefore(values.effFromDate as Dayjs, 'day')
          ? 'Effective To Date must be on or after Effective From Date'
          : undefined,
    },
    gl('rcmCgstGlCode', 'RCM CGST GL ID'),
    gl('rcmSgstGlCode', 'RCM SGST GL ID'),
    gl('rcmIgstGlCode', 'RCM IGST GL ID'),
    { kind: 'flag', name: 'isActive', label: 'Active', initial: true, gridWidth: 80 },
  ],
}

const provider = createSetupProvider<TaxRow>(CONFIG.route)

export default function TaxSetupPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
