import { ClusterOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../shared/setupApi'
import type { SetupConfig, SetupRow } from '../shared/setupTypes'

// Scrap Sales > Setup > Invoice Group — dbo.IG_CEXINVTYPE of the logged-in division (business logic
// from VB6 cexInvType.frm), ModuleMenu mnucex. Rules (no repeated ID, IG_DOCCONTROL 'E' row on Add,
// delete refused while Invoice Types / invoices use the group) live in KSP_SpinRiseScrapSales_InvoiceGroup_*.
// From VB: the ID is locked on Modify; Name and Product Category stay editable.

export interface InvoiceGroupRow extends SetupRow {
  productCat: string
}

const CATEGORY_OPTIONS = [
  { value: 'C', label: 'C - COTTON YARN' },
  { value: 'N', label: 'N - NCSY YARN' },
  { value: 'S', label: 'S - CSY YARN' },
  { value: 'A', label: 'A - ANY' },
]

const CONFIG: SetupConfig = {
  title: 'Invoice Group',
  pluralTitle: 'Invoice Groups',
  route: 'invoice-group',
  icon: <ClusterOutlined />,
  searchPlaceholder: 'Search by Invoice Group ID, Name or Category…',
  exportName: 'InvoiceGroup',
  // Print = the VB cexInvType.frm Crystal listing (designer Cry_CexInvoiceType_Setup), division in @Divcode.
  print: { reportPath: 'ScrapSales/Setup/InvoiceGroupSetupReport.rpt', divisionParam: '@Divcode' },
  modalWidth: 420,
  columns: 1,
  fields: [
    // Widths are the IG_CEXINVTYPE columns.
    { kind: 'text', name: 'code', label: 'Invoice Group ID', maxLength: 2, upper: true, required: true, gridWidth: 140 },
    { kind: 'text', name: 'description', label: 'Invoice Group Name', maxLength: 50, upper: true, required: true },
    { kind: 'choice', name: 'productCat', label: 'Product Category', options: CATEGORY_OPTIONS, required: true, gridWidth: 180 },
  ],
}

const provider = createSetupProvider<InvoiceGroupRow>(CONFIG.route)

export default function InvoiceGroupSetupPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
