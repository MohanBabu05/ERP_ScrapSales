import { BarcodeOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../shared/setupApi'
import type { SetupConfig, SetupRow } from '../shared/setupTypes'

// Scrap Sales > Setup > HSN — dbo.ig_hsncode (business logic from VB6 HSN.frm), ModuleMenu mnu_hsn;
// shared by every division. The list reuses Spinrise's ksp_invy_Setup_HsnCode_GetList; rules
// (6 or 8 digits, no repeated ID, delete refused while Scrap Types / invoices / products / items use
// the HSN, audit row in ig_setup_log_sales) live in KSP_SpinRiseScrapSales_Hsn_*.

export interface HsnRow extends SetupRow {
  isActive: boolean
}

const CONFIG: SetupConfig = {
  title: 'HSN',
  pluralTitle: 'HSNs',
  route: 'hsn',
  icon: <BarcodeOutlined />,
  searchPlaceholder: 'Search by HSN ID or Description…',
  exportName: 'HSN',
  // Print = the VB HSN.frm Crystal listing (designer Cry_Hsn_Codes), division in @divcode.
  print: { reportPath: 'ScrapSales/Setup/HsnSetupReport.rpt', divisionParam: '@divcode' },
  modalWidth: 420,
  columns: 1,
  fields: [
    {
      kind: 'text', name: 'code', label: 'HSN ID', maxLength: 8, required: true, gridWidth: 120,
      pattern: { regex: /^(\d{6}|\d{8})$/, message: 'HSN ID should be 6 or 8 digits' },
    },
    { kind: 'text', name: 'description', label: 'HSN Description', maxLength: 50, upper: true, required: true },
    { kind: 'flag', name: 'isActive', label: 'Active', initial: true, gridWidth: 80 },
  ],
}

const provider = createSetupProvider<HsnRow>(CONFIG.route)

export default function HsnSetupPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
