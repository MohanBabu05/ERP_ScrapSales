import { TeamOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../../setup/shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../../setup/shared/setupApi'
import type { SetupConfig, SetupFormValues, SetupRow, SetupValue } from '../../setup/shared/setupTypes'

// Scrap Sales > Masters > Customer — dbo.FA_SLMAS, the sub-ledger master shared with Financial
// Accounting (business logic from VB6 customer.frm, ModuleMenu mnucust). Customers are the scrap
// party types (MasterLen.PTYPE_SCRAP). Key: Customer ID, generated on Save from the Party Type, the
// first letter of the name and a 4-digit number.
// State, Country and GST State ID come from the City. The name is locked once the customer has
// transactions; Abbreviation and Customer Type once filled. All rules are checked again by
// KSP_SpinRiseScrapSales_CustomerMaster_Save; the checks below show them next to the field.

export interface CustomerRow extends SetupRow {
  slCode:          string
  customerName:    string
  partyTypeCode:   string
  partyTypeName:   string
  city:            string
  hasTransactions: boolean
}

const text = (value: SetupValue) => String(value ?? '').trim().toUpperCase()

// PAN: needed for a Registered customer (its GST Number carries it).
const panError = (value: SetupValue, values: SetupFormValues) =>
  values.supplierType === 'R' && !text(value) ? 'Please enter PAN' : undefined

// GST Number: blank when Unregistered; else it starts with the GST State ID and carries the PAN.
function gstinError(value: SetupValue, values: SetupFormValues): string | undefined {
  const gstin = text(value)
  if (values.supplierType === 'U') return gstin ? 'GST Number must be blank for an Unregistered customer' : undefined
  if (values.supplierType !== 'R') return undefined
  if (!gstin) return 'Please enter GST Number'
  if (!/^\d{2}[A-Z]{5}\d{4}[A-Z][0-9A-Z]{3}$/.test(gstin)) {
    return 'GST Number should be 15 characters: 2 digits, 5 letters, 4 digits, 1 letter and 3 more'
  }
  const state = text(values.gstStateCode)
  if (state && gstin.slice(0, 2) !== state) return `GST Number must start with the GST State ID (${state})`
  const pan = text(values.pan)
  if (pan.length === 10 && gstin.slice(2, 12) !== pan) return 'Characters 3 to 12 of the GST Number must be the same as the PAN'
  return undefined
}

// PIN Code: 6 digits (a space is accepted and removed) for India; free format abroad.
function pinError(value: SetupValue, values: SetupFormValues): string | undefined {
  const pin = text(value).replace(/ /g, '')
  if (text(values.countryName) === 'INDIA') {
    if (!pin) return 'Please enter PIN Code'
    return /^[1-9]\d{5}$/.test(pin) ? undefined : 'Please enter a valid PIN Code (6 digits)'
  }
  return /^[A-Z0-9-]{0,12}$/.test(pin) ? undefined : 'Please enter a valid PIN Code'
}

const phone = (label: string, min: number, max: number) => ({
  regex: new RegExp(`^[0-9 +()/,-]{${min},${max}}$`),
  message: min > 0 ? `Please enter a valid ${label} (${min} to ${max} digits)` : `Please enter a valid ${label}`,
})

const email = (label: string) => ({ regex: /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/, message: `Please enter a valid ${label}` })

const named = (code: unknown, name: unknown) => (code ? `${String(code)} - ${String(name ?? '')}` : '')

const CUSTOMER = 'Customer'
const ADDRESS = 'Address'
const CONTACT = 'Contact'
const TRADE = 'Trade Details'

const CONFIG: SetupConfig = {
  title: 'Customer',
  pluralTitle: 'Customers',
  route: 'customer',
  menu: { label: 'Masters', api: 'scrap-sales/master' },
  icon: <TeamOutlined />,
  searchPlaceholder: 'Search by Customer ID, Name, City, GST Number or Phone…',
  exportName: 'Customer',
  modalWidth: 980,
  columns: 3,
  sectionsAsTabs: true,
  fields: [
    // ── Customer ──
    { kind: 'text', name: 'slCode', label: 'Customer ID', maxLength: 7, hideOnAdd: true, gridWidth: 115, section: CUSTOMER },
    {
      kind: 'lookup', name: 'partyTypeCode', label: 'Party Type', source: 'customer/lookups/party-type', required: true, lockOnEdit: true,
      gridWidth: 160, section: CUSTOMER,
      // The grid leaves out the "DEBTORS - " every party type name starts with.
      gridText: (row) => named(row.partyTypeCode, String(row.partyTypeName ?? '').replace(/^DEBTORS\s*-\s*/i, '')),
    },
    {
      kind: 'text', name: 'customerName', label: 'Customer Name', maxLength: 60, upper: true, required: true, span: 16, section: CUSTOMER,
      lockOnEditIf: (row) => row.hasTransactions === true,
      pattern: {
        regex: /^[A-Za-z][A-Za-z0-9 .,&()/'-]*$/,
        message: "Customer Name must start with a letter; only letters, numbers, spaces and . , & ( ) / - ' are allowed",
      },
    },
    {
      kind: 'text', name: 'abbr', label: 'Abbreviation', maxLength: 5, upper: true, hideInGrid: true, section: CUSTOMER,
      lockOnEditIf: (row) => !!row.abbr,
      pattern: { regex: /^[A-Za-z0-9]*$/, message: 'Abbreviation can have only letters and numbers, without spaces' },
    },
    {
      kind: 'lookup', name: 'customerType', label: 'Customer Type', source: 'customer/lookups/customer-type', hideInGrid: true, section: CUSTOMER,
      lockOnEditIf: (row) => !!row.customerType,
      gridText: (row) => named(row.customerType, row.customerTypeName),
    },
    {
      kind: 'choice', name: 'supplierType', label: 'Supplier Type', required: true, hideInGrid: true, section: CUSTOMER,
      options: [{ value: 'R', label: 'Registered' }, { value: 'U', label: 'Unregistered' }],
    },
    {
      kind: 'text', name: 'pan', label: 'PAN', maxLength: 10, upper: true, hideInGrid: true, section: CUSTOMER,
      pattern: { regex: /^[A-Za-z]{5}[0-9]{4}[A-Za-z]$/, message: 'PAN should be 10 characters: 5 letters, 4 digits and 1 letter' },
      dependencies: ['supplierType'], validate: panError,
    },
    {
      kind: 'text', name: 'gstinNo', label: 'GST Number', maxLength: 15, upper: true, gridWidth: 165, section: CUSTOMER,
      dependencies: ['supplierType', 'pan', 'areaCode'], validate: gstinError,
    },
    { kind: 'text', name: 'gstStateCode', label: 'GST State ID', maxLength: 2, readOnly: true, hideInGrid: true, section: CUSTOMER },

    // ── Address ──
    { kind: 'text', name: 'add1', label: 'Address 1', maxLength: 50, upper: true, required: true, hideInGrid: true, span: 24, section: ADDRESS },
    { kind: 'text', name: 'add2', label: 'Address 2', maxLength: 50, upper: true, hideInGrid: true, span: 12, section: ADDRESS },
    {
      kind: 'text', name: 'add3', label: 'Address 3', maxLength: 50, upper: true, hideInGrid: true, span: 12, section: ADDRESS,
      dependencies: ['add2'],
      validate: (value, values) => (text(value) && !text(values.add2) ? 'Enter Address 2 before Address 3' : undefined),
    },
    {
      kind: 'lookup', name: 'areaCode', label: 'City', source: 'customer/lookups/city', required: true, gridWidth: 140, section: ADDRESS,
      fills: { stateName: 'stateName', countryName: 'countryName', gstStateCode: 'gstStateCode' },
      gridText: (row) => String(row.city ?? ''),
    },
    { kind: 'text', name: 'stateName', label: 'State', maxLength: 25, readOnly: true, hideInGrid: true, section: ADDRESS },
    { kind: 'text', name: 'countryName', label: 'Country', maxLength: 30, readOnly: true, hideInGrid: true, section: ADDRESS },
    { kind: 'text', name: 'pin', label: 'PIN Code', maxLength: 12, upper: true, hideInGrid: true, section: ADDRESS, dependencies: ['areaCode'], validate: pinError },

    // ── Contact ──
    { kind: 'text', name: 'phone1', label: 'Phone 1', maxLength: 15, gridWidth: 125, section: CONTACT, pattern: phone('Phone 1', 6, 15) },
    { kind: 'text', name: 'phone2', label: 'Phone 2', maxLength: 20, hideInGrid: true, section: CONTACT, pattern: phone('Phone 2', 6, 20) },
    { kind: 'text', name: 'fax', label: 'Fax', maxLength: 20, hideInGrid: true, section: CONTACT, pattern: phone('Fax', 0, 20) },
    { kind: 'text', name: 'email', label: 'E-Mail 1', maxLength: 50, hideInGrid: true, section: CONTACT, pattern: email('E-Mail 1') },
    { kind: 'text', name: 'email2', label: 'E-Mail 2', maxLength: 50, hideInGrid: true, section: CONTACT, pattern: email('E-Mail 2') },
    {
      kind: 'text', name: 'webSite', label: 'Web Site', maxLength: 40, hideInGrid: true, section: CONTACT,
      pattern: { regex: /^[^\s]+\.[^\s]{2,}$/, message: 'Please enter a valid Web Site' },
    },
    { kind: 'text', name: 'contactPerson', label: 'Contact Person', maxLength: 30, upper: true, hideInGrid: true, section: CONTACT },
    { kind: 'text', name: 'designation', label: 'Designation', maxLength: 30, upper: true, hideInGrid: true, section: CONTACT },
    { kind: 'text', name: 'contactPhone', label: 'Contact Phone', maxLength: 13, hideInGrid: true, section: CONTACT, pattern: phone('Contact Phone', 6, 13) },
    { kind: 'text', name: 'telegram', label: 'Telegram', maxLength: 30, upper: true, hideInGrid: true, section: CONTACT },

    // ── Trade Details ──
    {
      kind: 'lookup', name: 'agent1', label: 'Agent 1', source: 'customer/lookups/agent1', hideInGrid: true, section: TRADE,
      gridText: (row) => named(row.agent1, row.agent1Name),
    },
    {
      kind: 'lookup', name: 'agent2', label: 'Agent 2', source: 'customer/lookups/agent2', hideInGrid: true, section: TRADE,
      gridText: (row) => named(row.agent2, row.agent2Name),
    },
    {
      kind: 'lookup', name: 'carrierCode', label: 'Carrier', source: 'customer/lookups/carrier', hideInGrid: true, section: TRADE,
      gridText: (row) => named(row.carrierCode, row.carrierName),
    },
    { kind: 'text', name: 'paymentTerms', label: 'Payment Terms', maxLength: 70, upper: true, hideInGrid: true, span: 24, section: TRADE },
    { kind: 'number', name: 'creditDays', label: 'Credit Days', min: 0, max: 999, precision: 0, nullable: true, hideInGrid: true, section: TRADE },
    { kind: 'number', name: 'creditLimit', label: 'Credit Limit', min: 0, max: 999999999999, precision: 2, nullable: true, readOnly: true, hideInGrid: true, section: TRADE },

    // Last, so it is the last grid column; its section still places it on the Customer tab.
    { kind: 'flag', name: 'active', label: 'Active', hideOnAdd: true, gridWidth: 90, section: CUSTOMER },
  ],
}

const provider = createSetupProvider<CustomerRow>(CONFIG.route, CONFIG.menu?.api)

export default function CustomerMasterPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
