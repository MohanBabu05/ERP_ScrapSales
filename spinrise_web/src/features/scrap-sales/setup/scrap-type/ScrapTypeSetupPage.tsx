import { DeploymentUnitOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../shared/setupApi'
import { toBeforeFromError, yearMonError, yearMonText } from '../shared/setupOptions'
import type { SetupConfig, SetupRow } from '../shared/setupTypes'

// Scrap Sales > Setup > Scrap Type — dbo.ig_scraptype of the logged-in division (business logic from
// VB6 State.frm), ModuleMenu srtype. The Scrap Type ID is generated on Save (S + 5 digits, as the VB
// did), so it is shown only on Edit. Rules (unique name, UOM / Tax / HSN exist, HSN 6 or 8 digits,
// blank Year-Month stays blank, delete refused while rates / invoices / receipts / stock use the type)
// live in KSP_SpinRiseScrapSales_ScrapType_*.

export interface ScrapTypeRow extends SetupRow {
  uom:         string
  uomName:     string
  rate:        number
  taxCode:     string
  taxName:     string
  fromYearMon: number | null
  toYearMon:   number | null
  hsn:         string
  hsnName:     string
}

const CONFIG: SetupConfig = {
  title: 'Scrap Type',
  pluralTitle: 'Scrap Types',
  route: 'scrap-type',
  icon: <DeploymentUnitOutlined />,
  searchPlaceholder: 'Search by Scrap Type ID, Name, UOM or HSN…',
  exportName: 'ScrapType',
  // Print = the VB State.frm Crystal listing (designer Cry_ScrapType_setup), division in @Divcode.
  print: { reportPath: 'ScrapSales/Setup/ScrapTypeSetupReport.rpt', divisionParam: '@Divcode' },
  modalWidth: 640,
  columns: 2,
  fields: [
    { kind: 'text', name: 'code', label: 'Scrap Type ID', maxLength: 10, upper: true, hideOnAdd: true, gridWidth: 120 },
    { kind: 'text', name: 'description', label: 'Scrap Name', maxLength: 50, upper: true, required: true },
    { kind: 'lookup', name: 'uom', label: 'UOM', source: 'scrap-type/lookups/uom', required: true, gridWidth: 80, gridAlign: 'center' },
    { kind: 'number', name: 'rate', label: 'Rate', min: 0, max: 99999999999.99, precision: 2, initial: 0, gridWidth: 100 },
    {
      kind: 'lookup', name: 'taxCode', label: 'Tax', source: 'scrap-type/lookups/tax', gridWidth: 180,
      gridText: (row) => String(row.taxName || row.taxCode || ''),
    },
    {
      kind: 'lookup', name: 'hsn', label: 'HSN ID', source: 'scrap-type/lookups/hsn', required: true, gridWidth: 110, gridAlign: 'center',
      gridText: (row) => String(row.hsn ?? ''),
    },
    {
      kind: 'number', name: 'fromYearMon', label: 'From Year-Month', min: 0, max: 299912, precision: 0, nullable: true, gridWidth: 130,
      gridAlign: 'center', gridText: (row) => yearMonText(row.fromYearMon),
      validate: (value) => yearMonError('From Year-Month', value, true),
    },
    {
      kind: 'number', name: 'toYearMon', label: 'To Year-Month', min: 0, max: 299912, precision: 0, nullable: true, gridWidth: 130,
      gridAlign: 'center', gridText: (row) => yearMonText(row.toYearMon),
      validate: (value, values) => yearMonError('To Year-Month', value, true) ?? toBeforeFromError(values.fromYearMon, value),
    },
  ],
}

const provider = createSetupProvider<ScrapTypeRow>(CONFIG.route)

export default function ScrapTypeSetupPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
