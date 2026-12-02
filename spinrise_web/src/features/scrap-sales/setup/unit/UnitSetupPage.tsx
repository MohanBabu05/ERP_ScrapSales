import { ColumnWidthOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../shared/setupApi'
import type { SetupConfig, SetupRow } from '../shared/setupTypes'

// Scrap Sales > Setup > Unit — dbo.ig_PackType (business logic from VB6 Unit.frm), ModuleMenu mnuUnit.
// Screen, labels and validation follow Spinrise's Purchase Order Setup screens (one-column modal
// like Setup > Category). Rules (no repeated code, in-use delete guard) live in
// KSP_SpinRiseScrapSales_Unit_* (Backend "SQL Script").

export interface UnitRow extends SetupRow {
  userId:  string
  entDate: string | null
}

const CONFIG: SetupConfig = {
  title: 'Unit',
  pluralTitle: 'Units',
  route: 'unit',
  icon: <ColumnWidthOutlined />,
  searchPlaceholder: 'Search by Unit ID or Unit Name…',
  exportName: 'Unit',
  // Print = the VB Unit.frm Crystal listing (designer Cry_PackType), division in @Divcode.
  print: { reportPath: 'ScrapSales/Setup/UnitSetupReport.rpt', divisionParam: '@Divcode' },
  modalWidth: 420,
  columns: 1,
  fields: [
    // Widths are the ig_PackType columns: PACK_TYPE CHAR(1), DESCRIPTION VARCHAR(25).
    { kind: 'text', name: 'code', label: 'Unit ID', maxLength: 1, upper: true, required: true, gridWidth: 120 },
    { kind: 'text', name: 'description', label: 'Unit Name', maxLength: 25, upper: true, required: true },
  ],
}

const provider = createSetupProvider<UnitRow>(CONFIG.route)

export default function UnitSetupPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
