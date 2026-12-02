import { FileTextOutlined } from '@ant-design/icons'
import { ScrapSetupMasterPage } from '../shared/ScrapSetupMasterPage'
import { createSetupProvider } from '../shared/setupApi'
import { YES_NO_OPTIONS } from '../shared/setupOptions'
import type { SetupConfig, SetupField, SetupRow } from '../shared/setupTypes'

// Scrap Sales > Setup > Invoice Type — dbo.IG_INVTYPE of the logged-in division (business logic from
// VB6 InvType.frm), ModuleMenu mnucomm. The VB form's tabs become popup tabs (Add and Edit):
//   Invoice Specifications  — ID, name, category, Invoice Group refs, number groups, Transaction ID,
//                             the Yes / No choices, Declaration
//   FA Related Details      — the GL accounts (fa_glmas); CGST / SGST / IGST are required
// Rules (required choices, accounts exist, Division group required when IG_PARAM.DIVGRP_NOGEN_FLG = 'Y',
// IG_DOCCONTROL 'I' row kept in step) live in KSP_SpinRiseScrapSales_InvoiceType_*.

export interface InvoiceTypeRow extends SetupRow {
  invCat:   string
  cexRefCy: string
  docNoGrp: number | null
  cexNoGrp: number | null
  tcCode:   number
  tcName:   string
}

const CATEGORY_OPTIONS = [
  { value: 'D', label: 'D - DOMESTIC' },
  { value: 'E', label: 'E - EXPORT' },
  { value: 'C', label: 'C - CONSIGNMENT' },
  { value: 'T', label: 'T - DEPOT' },
  { value: 'P', label: 'P - PROCESS' },
  { value: 'J', label: 'J - CONVERSION' },
]

const SPEC = 'Invoice Specifications'
const FA = 'FA Related Details'
const GROUP_SOURCE = 'invoice-type/lookups/invoice-group'
const GL_SOURCE = 'invoice-type/lookups/gl'

// Yes / No choices six to a row (span 4) so the Specifications tab fits without scrolling.
const yesNo = (name: string, label: string): SetupField => ({
  kind: 'choice', name, label, options: YES_NO_OPTIONS, required: true, initial: 'N', hideInGrid: true, section: SPEC, span: 4,
})

// The TCS A/c offers TCS payable (output) accounts only.
const TCS_SOURCE = 'invoice-type/lookups/tcs-account'

const gl = (name: string, label: string, required = false, source = GL_SOURCE): SetupField => ({
  kind: 'lookup', name, label, source, required, hideInGrid: true, section: FA,
})

const groupRef = (name: string, label: string, showInGrid = false): SetupField => ({
  kind: 'lookup', name, label, source: GROUP_SOURCE, hideInGrid: !showInGrid, gridWidth: 90, gridAlign: 'center', section: SPEC,
})

const CONFIG: SetupConfig = {
  title: 'Invoice Type',
  pluralTitle: 'Invoice Types',
  route: 'invoice-type',
  icon: <FileTextOutlined />,
  searchPlaceholder: 'Search by Invoice Type ID, Name or Category…',
  exportName: 'InvoiceType',
  // Print = the VB InvType.frm Crystal listing (designer Cry_ScrapInvoiceTyp_Setup), division in @Divcode.
  print: { reportPath: 'ScrapSales/Setup/InvoiceTypeSetupReport.rpt', divisionParam: '@Divcode' },
  modalWidth: 1100,
  columns: 4,
  // The two sections as tabs (like the VB form's tabs), so the popup needs no scrolling.
  sectionsAsTabs: true,
  fields: [
    // Invoice Specifications — widths are the IG_INVTYPE columns.
    { kind: 'text', name: 'code', label: 'Invoice Type ID', maxLength: 2, upper: true, required: true, gridWidth: 120, section: SPEC },
    { kind: 'text', name: 'description', label: 'Invoice Type Name', maxLength: 50, upper: true, required: true, span: 12, section: SPEC },
    { kind: 'choice', name: 'invCat', label: 'Invoice Category', options: CATEGORY_OPTIONS, required: true, gridWidth: 150, section: SPEC },
    groupRef('cexRefCy', 'CY - Invoice Ref.', true),
    groupRef('cexRefCsy', 'CSY - Invoice Ref.'),
    groupRef('cexRefNcsy', 'NCSY - Invoice Ref.'),
    {
      kind: 'lookup', name: 'tcCode', label: 'Transaction ID', source: 'invoice-type/lookups/transaction-code', numeric: true,
      gridWidth: 200, section: SPEC,
      gridText: (row) => (Number(row.tcCode) > 0 ? `${String(row.tcCode)} - ${String(row.tcName ?? '')}` : ''),
    },
    { kind: 'number', name: 'docNoGrp', label: 'Document No. Group', min: 0, max: 2147483647, precision: 0, nullable: true, required: true, gridWidth: 110, section: SPEC },
    { kind: 'number', name: 'cexNoGrp', label: 'CEX Document No. Group', min: 0, max: 2147483647, precision: 0, nullable: true, required: true, gridWidth: 110, section: SPEC },
    { kind: 'text', name: 'divGrp', label: 'Division Document No. Group', maxLength: 2, upper: true, hideInGrid: true, section: SPEC },
    { ...yesNo('zeroAcceptFlg', 'Zero Value allowed for Invoice'), span: 6 },
    yesNo('finalInvoice', 'Final Invoice'),
    yesNo('faTransfer', 'FA Transfer'),
    yesNo('duty', 'Duty'),
    yesNo('cess', 'Cess'),
    yesNo('tax', 'Tax'),
    yesNo('charity', 'Charity'),
    yesNo('eduCess', 'Edu. Cess'),
    yesNo('hsCess', 'HS Cess'),
    yesNo('handlingCharges', 'Handling Charges'),
    { kind: 'text', name: 'declaration', label: 'Declaration', maxLength: 300, rows: 2, span: 24, hideInGrid: true, section: SPEC },

    // FA Related Details — GL accounts.
    gl('cgstAc', 'CGST A/c', true),
    gl('sgstAc', 'SGST A/c', true),
    gl('igstAc', 'IGST A/c', true),
    gl('saleAcL', 'Sales A/c Local'),
    gl('saleAcIs', 'Sales A/c Inter State'),
    gl('tcsAc', 'TCS A/c', false, TCS_SOURCE),
    gl('eConTcsAc', 'EC on TCS A/c'),
    gl('hsOnTcsAc', 'HS on TCS A/c'),
    gl('packingChargesAc', 'Packing Charges A/c'),
    gl('handAc', 'Handling Charges A/c'),
    gl('adjustmentAc', 'Adjustment A/c'),
    gl('rndoffAc', 'Round Off A/c'),
    gl('freightAc', 'Freight A/c'),
    gl('insAc', 'Insurance A/c'),
    gl('othersAc', 'Others A/c'),
    gl('itAc', 'IT A/c'),
    gl('itscAc', 'IT SC A/c'),
    gl('taxAc', 'Tax A/c'),
    gl('lscAc', 'Surcharge A/c'),
    gl('cstAc', 'CST A/c'),
    gl('cessAcL', 'Cess A/c Local'),
    gl('cessAcIs', 'Cess A/c Inter State'),
    gl('eduCessAc', 'Edu. Cess A/c'),
    gl('hsCessAc', 'HS Cess A/c'),
    gl('bedAcL', 'B.E.D A/c Local'),
    gl('bedAcIs', 'B.E.D A/c Inter State'),
    gl('aedAcL', 'A.E.D A/c Local'),
    gl('aedAcIs', 'A.E.D A/c Inter State'),
    gl('charityAcL', 'Charity A/c Local'),
    gl('charityAcIs', 'Charity A/c Inter State'),
    gl('are1Ac', 'ARE1 A/c'),
    gl('are1RgAc', 'ARE1 RG23C A/c'),
  ],
}

const provider = createSetupProvider<InvoiceTypeRow>(CONFIG.route)

export default function InvoiceTypeSetupPage() {
  return <ScrapSetupMasterPage config={CONFIG} provider={provider} />
}
