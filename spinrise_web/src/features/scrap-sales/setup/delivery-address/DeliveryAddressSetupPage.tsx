import { EnvironmentOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../shared/setupApi'
import type { SetupConfig, SetupFormValues, SetupLookups, SetupRow, SetupValue } from '../shared/setupTypes'

// Scrap Sales > Setup > Delivery Address — dbo.ig_deladd (business logic from VB6 Deladd.frm),
// ModuleMenu mnu_DelAdd; shared by every division. Key: Customer + Delivery ID (sent in the URL).
// The Delivery ID is generated on Save (DA + number, as the VB did), so it is shown only on Edit;
// the Customer is locked on Edit. Only the scrap party types (MasterLen.PTYPE_SCRAP) are listed, picked,
// saved, deleted or printed: ig_deladd also holds other modules' customers.
// Rules (company unique per customer, GST Number / PAN formats, PIN, delete refused while orders /
// invoices use the address) live in KSP_SpinRiseScrapSales_DeliveryAddress_*.

export interface DeliveryAddressRow extends SetupRow {
  slCode:       string
  slName:       string
  delCode:      string
  companyName:  string
  city:         string
  gstStateCode: string
  gstStateName: string
  gstinNo:      string
}

// The GST Number starts with the GST State code and carries the PAN in characters 3 - 12 (also checked
// by the procedure); the format itself is the field's pattern.
function gstinError(value: SetupValue, state: SetupValue, pan: SetupValue): string | undefined {
  const gstin = String(value ?? '').trim().toUpperCase()
  if (gstin.length !== 15) return undefined
  const code = String(state ?? '').trim()
  if (code && gstin.slice(0, 2) !== code.padStart(2, '0')) return `GST Number must start with the GST State code (${code})`
  const panText = String(pan ?? '').trim().toUpperCase()
  if (panText.length === 10 && gstin.slice(2, 12) !== panText) return 'Characters 3 to 12 of the GST Number must be the same as the PAN'
  return undefined
}

// GST Number and PAN are required for a Registered customer; an Unregistered one has none.
function registered(values: SetupFormValues, lookups: SetupLookups): boolean {
  const customer = lookups['delivery-address/lookups/customer']?.find((o) => o.code === values.slCode)
  return customer !== undefined && customer.suppType !== 'U'
}

const CUSTOMER = 'Customer'
const ADDRESS = 'Address'
const TAX = 'Tax Details'

const CONFIG: SetupConfig = {
  title: 'Delivery Address',
  pluralTitle: 'Delivery Addresses',
  route: 'delivery-address',
  icon: <EnvironmentOutlined />,
  searchPlaceholder: 'Search by Delivery ID, Customer, Company, City or GST Number…',
  exportName: 'DeliveryAddress',
  // Print = the VB Deladd.frm Crystal listing (designer Cry_Set_DelAddr), division in @divcode.
  print: { reportPath: 'ScrapSales/Setup/DeliveryAddressSetupReport.rpt', divisionParam: '@divcode' },
  modalWidth: 900,
  columns: 3,
  // Customer / Address / Tax Details as popup tabs (Add and Edit).
  sectionsAsTabs: true,
  rowKey: (row) => `${String(row.slCode)}/${String(row.delCode)}`,
  fields: [
    { kind: 'text', name: 'delCode', label: 'Delivery ID', maxLength: 12, upper: true, hideOnAdd: true, gridWidth: 100, section: CUSTOMER },
    {
      kind: 'lookup', name: 'slCode', label: 'Customer', source: 'delivery-address/lookups/customer', required: true, lockOnEdit: true,
      span: 16, section: CUSTOMER,
      gridText: (row) => `${String(row.slCode)} - ${String(row.slName ?? '')}`,
    },
    { kind: 'text', name: 'companyName', label: 'Company Name', maxLength: 70, upper: true, required: true, span: 24, section: CUSTOMER },
    { kind: 'text', name: 'add1', label: 'Address 1', maxLength: 70, hideInGrid: true, span: 12, section: ADDRESS },
    { kind: 'text', name: 'add2', label: 'Address 2', maxLength: 70, hideInGrid: true, span: 12, section: ADDRESS },
    { kind: 'text', name: 'add3', label: 'Address 3', maxLength: 70, hideInGrid: true, span: 12, section: ADDRESS },
    { kind: 'text', name: 'city', label: 'City', maxLength: 30, upper: true, gridWidth: 130, span: 12, section: ADDRESS },
    {
      kind: 'text', name: 'pin', label: 'PIN Code', maxLength: 7, hideInGrid: true, section: ADDRESS,
      pattern: { regex: /^(\d{6}|\d{3} \d{3})$/, message: 'Please enter a valid PIN Code (6 digits)' },   // saved without the space
    },
    { kind: 'text', name: 'phone', label: 'Phone', maxLength: 15, hideInGrid: true, section: ADDRESS },
    {
      kind: 'lookup', name: 'gstStateCode', label: 'GST State', source: 'delivery-address/lookups/gst-state', required: true,
      gridWidth: 170, section: TAX,
      gridText: (row) => (row.gstStateCode ? `${String(row.gstStateCode)} - ${String(row.gstStateName ?? '')}` : ''),
    },
    {
      kind: 'text', name: 'gstinNo', label: 'GST Number', maxLength: 15, upper: true, requiredWhen: registered,
      dependencies: ['slCode'], gridWidth: 160, section: TAX,
      pattern: {
        regex: /^[0-9]{2}[A-Za-z]{5}[0-9]{4}[A-Za-z][0-9A-Za-z]{3}$/,
        message: 'GST Number should be 15 characters: 2 digits, 5 letters, 4 digits, 1 letter and 3 more',
      },
      validate: (value, values) => gstinError(value, values.gstStateCode, values.pan),
    },
    {
      kind: 'text', name: 'pan', label: 'PAN', maxLength: 10, upper: true, requiredWhen: registered, dependencies: ['slCode'],
      hideInGrid: true, section: TAX,
      pattern: { regex: /^[A-Za-z]{5}[0-9]{4}[A-Za-z]$/, message: 'PAN should be 10 characters: 5 letters, 4 digits and 1 letter' },
    },
  ],
}

const provider = createSetupProvider<DeliveryAddressRow>(CONFIG.route)

export default function DeliveryAddressSetupPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
