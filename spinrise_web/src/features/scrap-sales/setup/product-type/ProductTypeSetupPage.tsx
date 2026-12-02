import { AppstoreOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../shared/setupApi'
import type { SetupConfig, SetupRow } from '../shared/setupTypes'

// Scrap Sales > Setup > Product Type — dbo.ig_producttype (business logic from VB6 Producttype.frm),
// ModuleMenu mnup. Screen, labels and validation follow Spinrise's Purchase Order Setup screens
// (multi-column modal like Setup > Tax). Rules (no repeated code, Notify must exist, TCS % below 100,
// delete refused while ig_product uses the type) live in KSP_SpinRiseScrapSales_ProductType_*.
//
// From VB: Product Type ID (2) and Name (45) are locked on Edit; Product Category is the VB combo
// C / N / S, Blended Y / N, Notify comes from ig_notify. The duty percentages the VB form shows
// disabled (BED, AED, CESS, Edu.CESS, HSc CESS, EC / HSc on TCS) are saved as 0 and not shown.

export interface ProductTypeRow extends SetupRow {
  productCat: string
  blended:    string
  notifyCode: string
  notifyName: string
  tcsPer:     number
}

const CATEGORY_OPTIONS = [
  { value: 'C', label: 'C - COTTON YARN' },
  { value: 'N', label: 'N - NCSY YARN' },
  { value: 'S', label: 'S - CSY YARN' },
]

const BLENDED_OPTIONS = [
  { value: 'Y', label: 'Yes' },
  { value: 'N', label: 'No' },
]

const CONFIG: SetupConfig = {
  title: 'Product Type',
  pluralTitle: 'Product Types',
  route: 'product-type',
  icon: <AppstoreOutlined />,
  searchPlaceholder: 'Search by Product Type ID, Name or Notify…',
  exportName: 'ProductType',
  // Print = the VB Producttype.frm Crystal listing (designer Cry_setup_prductyp), division in @divcode.
  print: { reportPath: 'ScrapSales/Setup/ProductTypeSetupReport.rpt', divisionParam: '@divcode' },
  modalWidth: 640,
  columns: 2,
  fields: [
    // Widths / types are the ig_producttype columns.
    { kind: 'text', name: 'code', label: 'Product Type ID', maxLength: 2, upper: true, required: true, gridWidth: 130 },
    { kind: 'text', name: 'description', label: 'Product Type Name', maxLength: 45, upper: true, required: true, lockOnEdit: true },
    { kind: 'choice', name: 'productCat', label: 'Product Category', options: CATEGORY_OPTIONS, required: true, gridWidth: 160 },
    { kind: 'choice', name: 'blended', label: 'Blended', options: BLENDED_OPTIONS, required: true, gridWidth: 90, gridAlign: 'center' },
    {
      kind: 'lookup', name: 'notifyCode', label: 'Notify', source: 'product-type/lookups/notify', required: true,
      gridText: (row) => String(row.notifyName ?? row.notifyCode ?? ''),
    },
    // TCS_PER is DECIMAL(5,0): whole numbers, below 100 (VB "Entry must be less than 100").
    { kind: 'number', name: 'tcsPer', label: 'TCS %', min: 0, max: 99, precision: 0, required: true, initial: 0, gridWidth: 80 },
  ],
}

const provider = createSetupProvider<ProductTypeRow>(CONFIG.route)

export default function ProductTypeSetupPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
