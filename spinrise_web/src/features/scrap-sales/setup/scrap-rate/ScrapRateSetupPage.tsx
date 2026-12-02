import { DollarOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../shared/setupApi'
import { YES_NO_OPTIONS, toBeforeFromError, yearMonError } from '../shared/setupOptions'
import type { SetupConfig, SetupRow } from '../shared/setupTypes'

// Scrap Sales > Setup > Scrap Rate — dbo.IG_SCRAPRATE of the logged-in division (business logic from
// VB6 srate.frm), ModuleMenu srrate. Key: Scrap Type + From / To Year-Month (locked on Edit, sent in
// the URL). GST % is filled from the chosen GST ID (VB: st_per from ig_tax) and saved from the server's
// copy. The pre-GST levies of the VB grid (SC, BED, IT, IT SC, Edu. Cess, Cess, HS Cess, EC / HS on TCS)
// are not shown: the customer does not use them (user, 27-Nov-2026). Add saves them as 0; Modify keeps
// the values already stored (ScrapRateService). Rules live in KSP_SpinRiseScrapSales_ScrapRate_Save / _Delete.

export interface ScrapRateRow extends SetupRow {
  scrapType:   string
  scrapName:   string
  fromYearMon: number
  toYearMon:   number
  rate:        number
  gstId:       string
  gstName:     string
  stPer:       number
  taxIncl:     string
  tcsPer:      number
}

const CONFIG: SetupConfig = {
  title: 'Scrap Rate',
  pluralTitle: 'Scrap Rates',
  route: 'scrap-rate',
  icon: <DollarOutlined />,
  searchPlaceholder: 'Search by Scrap Type, Name, Year-Month or GST ID…',
  exportName: 'ScrapRate',
  // Print = the VB srate.frm Crystal listing (designer Cry_ScrapRate_Setup), division in @Divcode.
  print: { reportPath: 'ScrapSales/Setup/ScrapRateSetupReport.rpt', divisionParam: '@Divcode' },
  modalWidth: 860,
  columns: 3,
  rowKey: (row) => `${String(row.scrapType)}/${String(row.fromYearMon)}/${String(row.toYearMon)}`,
  fields: [
    {
      kind: 'lookup', name: 'scrapType', label: 'Scrap Type', source: 'scrap-rate/lookups/scrap-type', required: true,
      gridWidth: 260, span: 12,
      gridText: (row) => `${String(row.scrapType)} - ${String(row.scrapName ?? '')}`,
    },
    {
      kind: 'number', name: 'fromYearMon', label: 'From Year-Month', min: 190001, max: 299912, precision: 0, nullable: true,
      required: true, lockOnEdit: true, gridWidth: 130, gridAlign: 'center', span: 6,
      validate: (value) => yearMonError('From Year-Month', value),
    },
    {
      kind: 'number', name: 'toYearMon', label: 'To Year-Month', min: 190001, max: 299912, precision: 0, nullable: true,
      required: true, lockOnEdit: true, gridWidth: 130, gridAlign: 'center', span: 6,
      validate: (value, values) => yearMonError('To Year-Month', value) ?? toBeforeFromError(values.fromYearMon, value),
    },
    {
      kind: 'number', name: 'rate', label: 'Rate', min: 0, max: 999999999.99, precision: 2, nullable: true, required: true,
      gridWidth: 100,
      validate: (value) => (typeof value === 'number' && value <= 0 ? 'Please enter Rate' : undefined),
    },
    {
      kind: 'lookup', name: 'gstId', label: 'GST ID', source: 'scrap-rate/lookups/gst', required: true, fills: { stPer: 'taxPer' },
      optionalWhenBlankOnEdit: true,   // old rates without a GST ID keep their GST %
      gridWidth: 90, gridAlign: 'center',
    },
    { kind: 'number', name: 'stPer', label: 'GST %', min: 0, max: 999.99, precision: 2, readOnly: true, initial: 0, gridWidth: 80 },
    { kind: 'choice', name: 'taxIncl', label: 'Tax Inclusive', options: YES_NO_OPTIONS, required: true, initial: 'N', gridWidth: 110, gridAlign: 'center' },
    { kind: 'number', name: 'tcsPer', label: 'TCS %', min: 0, max: 999.99, precision: 2, initial: 0, gridWidth: 80 },
  ],
}

const provider = createSetupProvider<ScrapRateRow>(CONFIG.route)

export default function ScrapRateSetupPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
