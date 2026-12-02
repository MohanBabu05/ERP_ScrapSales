import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from 'react'
import { useBlocker, useLocation, useNavigate, useParams } from 'react-router-dom'
import { Alert, Col, DatePicker, Form, Input, InputNumber, Modal, Row, Select, Spin, Tabs } from 'antd'
import {
  CloseOutlined, DeleteOutlined, EditOutlined, LogoutOutlined, PlusOutlined, PrinterOutlined, SaveOutlined, StopOutlined,
} from '@ant-design/icons'
import dayjs, { type Dayjs } from 'dayjs'
import { PRDocBand, TbBtn, TbSep } from '@/shared/components/toolbar/Toolbar'
import { ConfirmDeleteDialog } from '@/shared/components/ConfirmDeleteDialog'
import { UnsavedChangesModal } from '@/shared/components/UnsavedChangesModal'
import { notifyError, notifySuccess } from '@/shared/lib/notificationHelper'
import { useAuthStore } from '@/store/authStore'
import { errorMessage } from '@/features/scrap-sales/setup/shared/setupApi'
import { day, money } from '@/features/scrap-sales/queries/shared/format'
import {
  invoiceApi, type CodeName, type DeliveryAddress, type InvoiceCalculation, type InvoiceFields, type InvoiceRecord,
  type InvoiceSave, type InvoiceSetup, type InvoiceTotals,
} from '../shared/transactionsApi'
import { ISO, useFinancialYear } from '../shared/useFinancialYear'
import { InvoiceLinesGrid } from './InvoiceLinesGrid'
import { InvoicePrint } from './InvoicePrint'
import { InvoiceStatusTags } from './InvoiceStatus'
import { isBlank, lineOf, newLine, toInput, type LineRow } from './invoiceLines'

// Scrap Sales > Transactions > Scrap Invoice (VB6 ScrapInvoice.frm). Add, view, modify, cancel,
// delete and print one invoice. Every amount shown comes from KSP_SpinRiseScrapSales_Invoice_Save
// ('CALC'), the same procedure that saves and posts it; the rules are checked there.

const LIST = '/scrap-sales/transactions/invoice'

type Mode = 'ADD' | 'VIEW' | 'EDIT'

type Header = Omit<InvoiceFields, 'invDate' | 'lrDate' | 'delDate' | 'poDate'> & {
  lrDate: Dayjs | null; delDate: Dayjs | null; poDate: Dayjs | null
}

const PAY_MODES = [
  { value: 'D', label: 'Direct' }, { value: 'A', label: 'Demand Acceptance' }, { value: 'P', label: 'Demand Payment' },
]
const YES_NO = [{ value: 'N', label: 'No' }, { value: 'Y', label: 'Yes' }]
const date = (v: string | null) => (v ? dayjs(v) : null)
const iso = (v: Dayjs | null | undefined) => (v ? v.format(ISO) : null)
const FIELD = { marginBottom: 6 }

const headerOf = (r: InvoiceRecord): Header => ({
  ...r,
  payMode: r.payMode || 'D',
  lrDate: date(r.lrDate), delDate: date(r.delDate), poDate: date(r.poDate),
})

const snapshotOf = (header: Partial<Header>, lines: LineRow[]) =>
  JSON.stringify([
    // The Invoice No is filled by the screen, so it does not count as a change.
    Object.entries(header).filter(([k, v]) => k !== 'invNo' && v !== undefined && v !== null && v !== '')
      .map(([k, v]) => [k, dayjs.isDayjs(v) ? v.format(ISO) : v]).sort(([a], [b]) => String(a).localeCompare(String(b))),
    lines.filter((l) => !isBlank(l)).map(toInput),
  ])

// A code the lists no longer offer (an inactive record of an older invoice) still shows.
const options = (list: CodeName[], current?: string, currentName?: string) => {
  const all = list.map((o) => ({ value: o.code, label: `${o.code} - ${o.name}` }))
  if (current && !list.some((o) => o.code === current)) {
    all.unshift({ value: current, label: currentName ? `${current} - ${currentName}` : current })
  }
  return all
}

function Card({ title, extra, children }: { title: string; extra?: ReactNode; children: ReactNode }) {
  return (
    <div style={{ background: '#fff', border: '1px solid #E2E8F0', borderRadius: 8, marginBottom: 8 }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '4px 12px', borderBottom: '1px solid #EDF2F7', background: '#FAFBFD', borderRadius: '8px 8px 0 0' }}>
        <span style={{ fontSize: 11, fontWeight: 700, color: '#4A5568', textTransform: 'uppercase', letterSpacing: '0.08em' }}>{title}</span>
        {extra}
      </div>
      <div style={{ padding: '6px 12px 4px' }}>{children}</div>
    </div>
  )
}

function Figure({ label, value, strong }: { label: string; value: number | undefined; strong?: boolean }) {
  return (
    <div style={{ minWidth: 104 }}>
      <div style={{ fontSize: 11, color: '#64748B' }}>{label}</div>
      <div style={{ fontSize: strong ? 17 : 13, fontWeight: strong ? 800 : 600, color: strong ? '#173868' : '#1E293B' }}>
        {value === undefined ? '–' : money(value)}
      </div>
    </div>
  )
}

function InvoiceForm() {
  const params = useParams<{ invType: string; invNo: string }>()
  const navigate = useNavigate()
  const divCode = useAuthStore((s) => s.session?.division.divCode ?? '')
  const { processingDate } = useFinancialYear()
  const [form] = Form.useForm<Header>()
  const [mode, setMode] = useState<Mode>(params.invNo ? 'VIEW' : 'ADD')
  const [record, setRecord] = useState<InvoiceRecord | null>(null)
  const [setup, setSetup] = useState<InvoiceSetup | null>(null)
  const [addresses, setAddresses] = useState<{ party: string; list: DeliveryAddress[] } | null>(null)
  const [lines, setLines] = useState<LineRow[]>(() => [newLine()])
  const [calc, setCalc] = useState<{ key: string; result: InvoiceCalculation } | null>(null)
  const [loading, setLoading] = useState(true)
  const [saving, setSaving] = useState(false)
  const [ask, setAsk] = useState<'cancel-edit' | 'delete' | 'cancel' | 'unregistered' | null>(null)
  const [remarks, setRemarks] = useState('')
  const [printing, setPrinting] = useState(false)
  const opened = useRef('')
  const leaving = useRef(false)
  const busy = useRef(false)
  const editing = mode !== 'VIEW'
  const invDate = record ? dayjs(record.invDate).format(ISO) : processingDate

  const invType = Form.useWatch('invType', form)
  const partyCode = Form.useWatch('partyCode', form)
  const delCode = Form.useWatch('delCode', form)
  const packCharge = Form.useWatch('packCharge', form)

  useEffect(() => { document.title = 'Scrap Invoice | Spinrise ERP' }, [])

  const apply = useCallback((r: InvoiceRecord) => {
    const header = headerOf(r)
    const rows = r.lines.length ? r.lines.map(lineOf) : [newLine()]
    form.resetFields()
    form.setFieldsValue(header)
    setLines(rows)
    setCalc(null)
  }, [form])

  // The stored invoice (view / modify), then the lists as of its date.
  useEffect(() => {
    let cancelled = false
    const load = async () => {
      try {
        const stored = params.invNo ? await invoiceApi.get(params.invType!, params.invNo) : null
        const lists = await invoiceApi.setup(stored ? dayjs(stored.invDate).format(ISO) : processingDate)
        if (cancelled) return
        setRecord(stored)
        setSetup(lists)
        if (stored) {
          apply(stored)
        } else {
          const now = dayjs().format('HH:mm:ss')
          const start: Partial<Header> = {
            invType: lists.invoiceTypes.length === 1 ? lists.invoiceTypes[0].code : undefined,
            payMode: 'D', rcm: 'N', serviceInvoice: 'N', packCharge: 0, lrDate: dayjs(processingDate),
            delDate: dayjs(processingDate), prepTime: now, remTime: now,
          }
          form.setFieldsValue(start)
          opened.current = snapshotOf(start, [])
          if (!lists.parameter.defined) notifyError('Please define the Parameter of this division (House Keeping).')
        }
      } catch (e) {
        if (!cancelled) notifyError(errorMessage(e, 'The invoice could not be loaded.'))
      } finally {
        if (!cancelled) setLoading(false)
      }
    }
    void load()
    return () => { cancelled = true }
  }, [params.invType, params.invNo, processingDate, apply, form, divCode])

  // Delivery addresses of the chosen customer.
  useEffect(() => {
    if (!partyCode) return
    let cancelled = false
    invoiceApi.deliveryAddresses(partyCode)
      .then((list) => { if (!cancelled) setAddresses({ party: partyCode, list }) })
      .catch((e) => notifyError(errorMessage(e, 'The delivery addresses could not be loaded.')))
    return () => { cancelled = true }
  }, [partyCode])
  const addressList = useMemo(() => (addresses && addresses.party === partyCode ? addresses.list : []), [addresses, partyCode])

  const chooseAddress = useCallback((a: DeliveryAddress | undefined) => {
    form.setFieldsValue({
      delCode: a?.delCode,
      consAdd1: a?.add1.slice(0, 30) ?? '', consAdd2: a?.add2.slice(0, 30) ?? '',
      consAdd3: a?.city.slice(0, 30) ?? '', consAdd4: a?.add3.slice(0, 30) ?? '',
    })
  }, [form])

  // A customer with one delivery address gets it.
  useEffect(() => {
    if (editing && addressList.length === 1 && !form.getFieldValue('delCode')) chooseAddress(addressList[0])
  }, [addressList, editing, form, chooseAddress])

  const pickCustomer = (code: string) => {
    const customer = setup?.customers.find((c) => c.code === code)
    chooseAddress(undefined)
    const values = form.getFieldsValue()
    form.setFieldsValue({
      areaCode: values.areaCode || customer?.areaCode || undefined,
      carrierCode: values.carrierCode || customer?.carrierCode || undefined,
    })
    if (customer?.suppType === 'U') setAsk('unregistered')
  }

  const refuseCustomer = () => {
    setAsk(null)
    form.setFieldsValue({ partyCode: undefined, delCode: undefined })
  }

  // The number the next invoice of the type gets.
  useEffect(() => {
    if (mode !== 'ADD' || !invType || !setup) return
    let cancelled = false
    form.setFieldsValue({ invNo: '' })
    invoiceApi.nextNumber(invType, processingDate)
      .then((invNo) => { if (!cancelled) form.setFieldsValue({ invNo }) })
      .catch((e) => { if (!cancelled) notifyError(errorMessage(e, 'The next Invoice No could not be read.')) })
    return () => { cancelled = true }
  }, [mode, invType, setup, processingDate, form])

  const payload = useCallback((rows: LineRow[]): InvoiceSave => {
    const h = form.getFieldsValue(true) as Header
    const text = (v: string | undefined) => (v ?? '').trim()
    return {
      invType: h.invType ?? '', invDate,
      invNo: mode === 'ADD' && !setup?.parameter.invNoEditable ? '' : text(h.invNo),
      partyCode: h.partyCode ?? '', delCode: h.delCode ?? '', areaCode: h.areaCode ?? '', payMode: h.payMode ?? '',
      bankCode: h.bankCode ?? '', carrierCode: h.carrierCode ?? '', vehicleNo: text(h.vehicleNo), lrNo: text(h.lrNo),
      lrDate: iso(h.lrDate), delDate: iso(h.delDate), poDate: iso(h.poDate), prepTime: text(h.prepTime),
      remTime: text(h.remTime), consAdd1: text(h.consAdd1), consAdd2: text(h.consAdd2), consAdd3: text(h.consAdd3),
      consAdd4: text(h.consAdd4), bagsDetails: text(h.bagsDetails), remarks: text(h.remarks), rcm: h.rcm ?? 'N',
      serviceInvoice: h.serviceInvoice ?? 'N', packCharge: h.packCharge ?? 0,
      lines: rows.map(toInput),
    }
  }, [form, invDate, mode, setup])

  // Recalculated whenever something that changes an amount changes.
  const calcKey = JSON.stringify([invType, partyCode, delCode, packCharge ?? 0, lines.map(toInput)])
  const canCalculate = editing && !!setup && lines.some((l) => !!l.scrapCode)
  useEffect(() => {
    if (!canCalculate) return
    let cancelled = false
    const timer = setTimeout(() => {
      invoiceApi.calculate(payload(lines))
        .then((result) => { if (!cancelled) setCalc({ key: calcKey, result }) })
        .catch((e) => { if (!cancelled) { setCalc(null); notifyError(errorMessage(e, 'The invoice could not be calculated.')) } })
    }, 350)
    return () => { cancelled = true; clearTimeout(timer) }
    // payload reads the form; calcKey changes whenever an amount can change.
    // oxlint-disable-next-line react/exhaustive-deps
  }, [calcKey, canCalculate])

  const calculating = canCalculate && calc?.key !== calcKey
  const current = canCalculate ? calc?.result : undefined
  const figures = lines.map((line, i) => {
    if (!editing) return record?.lines[i]
    const f = current?.lines[i]
    return f && f.scrapCode === line.scrapCode ? f : undefined
  })
  const totals: InvoiceTotals | undefined = editing ? current : record ?? undefined

  const isChanged = useCallback(
    () => mode !== 'VIEW' && !!setup && snapshotOf(form.getFieldsValue(true) as Header, lines) !== opened.current,
    [mode, setup, form, lines])

  const blocker = useBlocker(({ currentLocation, nextLocation }) =>
    !leaving.current && currentLocation.pathname !== nextLocation.pathname && isChanged())

  const go = (to: string) => { leaving.current = true; void navigate(to) }

  const modify = () => {
    if (!record?.canModify) return
    opened.current = snapshotOf(form.getFieldsValue(true) as Header, lines)
    setMode('EDIT')
  }

  const leaveEdit = () => {
    setAsk(null)
    if (mode === 'ADD') { go(LIST); return }
    if (record) apply(record)
    setMode('VIEW')
  }
  const cancelEdit = () => { if (!editing) return; if (isChanged()) setAsk('cancel-edit'); else leaveEdit() }

  const save = async () => {
    if (!editing || busy.current || loading) return
    busy.current = true
    try {
      try {
        await form.validateFields()
      } catch (e) {
        // The marked field may be above the lines, out of sight.
        const first = (e as { errorFields?: { name: (string | number)[] }[] }).errorFields?.[0]
        if (first) form.scrollToField(first.name as never, { block: 'center' })
        notifyError('Please fill the fields marked in the invoice.')
        return
      }
      const rows = lines.filter((l) => !isBlank(l))
      if (rows.length === 0) { notifyError('Enter at least one Scrap line.'); return }
      setSaving(true)
      const values = payload(rows)
      const saved = mode === 'ADD'
        ? await invoiceApi.add(values)
        : await invoiceApi.update(record!.invType, record!.invNo, values)
      notifySuccess(`Invoice ${saved.invType} ${saved.invNo} ${mode === 'ADD' ? 'saved' : 'updated'}.`)
      if (mode === 'ADD') {
        go(`${LIST}/${saved.invType}/${saved.invNo}`)
      } else {
        const stored = await invoiceApi.get(saved.invType, saved.invNo)
        setRecord(stored)
        apply(stored)
        setMode('VIEW')
      }
    } catch (e) {
      notifyError(errorMessage(e, 'The invoice could not be saved.'))
    } finally {
      busy.current = false
      setSaving(false)
    }
  }

  const remove = async () => {
    if (!record || busy.current) return
    busy.current = true
    setSaving(true)
    try {
      await invoiceApi.remove(record.invType, record.invNo)
      notifySuccess(`Invoice ${record.invType} ${record.invNo} deleted.`)
      go(LIST)
    } catch (e) {
      notifyError(errorMessage(e, 'The invoice could not be deleted.'))
    } finally {
      busy.current = false
      setSaving(false)
      setAsk(null)
    }
  }

  const cancelInvoice = async () => {
    if (!record || busy.current) return
    if (!remarks.trim()) { notifyError('Cancellation Remarks are required.'); return }
    busy.current = true
    setSaving(true)
    try {
      await invoiceApi.cancel(record.invType, record.invNo, remarks.trim())
      notifySuccess(`Invoice ${record.invType} ${record.invNo} cancelled.`)
      setAsk(null)
      const stored = await invoiceApi.get(record.invType, record.invNo)
      setRecord(stored)
      apply(stored)
    } catch (e) {
      notifyError(errorMessage(e, 'The invoice could not be cancelled.'))
    } finally {
      busy.current = false
      setSaving(false)
    }
  }

  const canModify = !loading && mode === 'VIEW' && !!record?.canModify
  const canDelete = !loading && mode === 'VIEW' && !!record?.canDelete
  const canCancel = !loading && mode === 'VIEW' && !!record?.canCancel
  const canPrint = !loading && mode === 'VIEW' && !!record && !record.isCancelled
  const blocked = record && !record.canDelete
    ? record.isCancelled ? 'This invoice is cancelled.'
      : record.isApproved ? 'This invoice is approved in Financial Accounting: it cannot be changed.'
        : record.hasOutpass ? 'An OutPass is made for this invoice. Delete the OutPass to change the invoice.'
          : record.hasIrn ? 'This invoice has an e-invoice reference (IRN): it cannot be changed.'
            : !record.sameMonth ? 'This invoice is of an earlier GST month: it cannot be modified, deleted or cancelled. Raise a credit note.'
              : record.isPrinted ? 'This invoice is printed: it cannot be deleted. Use Cancel Invoice.' : ''
    : ''

  const exit = () => void navigate(LIST)

  const add = () => void navigate(`${LIST}/new`)

  const actions = { add, save, modify, cancelEdit, exit, canModify, canDelete, canPrint, editing, ask }
  const keys = useRef(actions)
  useEffect(() => { keys.current = actions })
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!e.ctrlKey || e.altKey || e.metaKey) return
      const s = keys.current
      const tag = (e.target as HTMLElement | null)?.tagName?.toLowerCase()
      const inField = tag === 'input' || tag === 'textarea'
      switch (e.key.toLowerCase()) {
        case 'a': if (inField) return; e.preventDefault(); if (!s.editing) s.add(); break
        case 's': e.preventDefault(); if (s.editing && !s.ask) void s.save(); break
        case 'm': e.preventDefault(); if (s.canModify) s.modify(); break
        case 'd': e.preventDefault(); if (s.canDelete) setAsk('delete'); break
        case 'p': e.preventDefault(); if (s.canPrint) setPrinting(true); break
        case 'backspace': if (inField) return; e.preventDefault(); s.cancelEdit(); break
        case 'q': e.preventDefault(); s.exit(); break
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  const customer = setup?.customers.find((c) => c.code === partyCode)
  const address = addressList.find((a) => a.delCode === delCode)
  const pad = (s: string | undefined) => (s ?? '').padStart(2, '0')
  // The one GST % the Invoice Type bills to this place of supply.
  const inter = !!address?.gstStateCode && pad(address.gstStateCode) !== pad(setup?.parameter.divisionGstState)
  const type = setup?.invoiceTypes.find((t) => t.code === invType)
  const typeRate = (inter ? type?.igstRate : type?.gstRate) ?? null
  const customerOptions = (setup?.customers ?? []).map((c) => ({ value: c.code, label: `${c.code} - ${c.name}` }))
  if (record && !customerOptions.some((o) => o.value === record.partyCode)) {
    customerOptions.unshift({ value: record.partyCode, label: `${record.partyCode} - ${record.partyName}` })
  }
  const select = { showSearch: true, optionFilterProp: 'label', popupMatchSelectWidth: false } as const
  const required = (label: string) => [{ required: true, message: `Please select ${label}` }]
  const dateInput = <DatePicker format="DD-MMM-YYYY" style={{ width: '100%' }} />

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: '1 1 0', height: 0, minHeight: 0, overflow: 'hidden' }}>
      <PRDocBand breadcrumb={['Transactions', 'Scrap Invoice', record ? record.printedNo || record.invNo : 'New']}
        mode={mode === 'VIEW' ? undefined : mode}
        trailing={record && <InvoiceStatusTags invoice={record} />} />
      <div style={{ background: '#fff', borderBottom: '1px solid #E2E2E2', display: 'flex', alignItems: 'center', gap: 4, padding: '0 12px', height: 44, flexShrink: 0, overflowX: 'auto' }}>
        <TbBtn icon={<PlusOutlined />} label="Add" onClick={add} disabled={editing} title="Add (Ctrl+A)" />
        <TbBtn icon={<EditOutlined />} label="Modify" onClick={modify} disabled={!canModify} title="Modify (Ctrl+M)" />
        <TbBtn icon={<SaveOutlined />} label="Save" onClick={() => void save()} disabled={!editing || saving || loading || !setup} title="Save (Ctrl+S)" />
        <TbBtn icon={<CloseOutlined />} label="Cancel" onClick={cancelEdit} disabled={!editing || saving} title="Cancel (Ctrl+Backspace)" />
        <TbSep />
        <TbBtn icon={<DeleteOutlined />} label="Delete" onClick={() => setAsk('delete')} disabled={!canDelete} title="Delete (Ctrl+D)" />
        <TbBtn icon={<StopOutlined />} label="Cancel Invoice" onClick={() => { setRemarks(''); setAsk('cancel') }} disabled={!canCancel} title="Cancel the invoice" />
        <TbSep />
        <TbBtn icon={<PrinterOutlined />} label="Print" onClick={() => setPrinting(true)} disabled={!canPrint} title="Print (Ctrl+P)" />
        <TbBtn icon={<LogoutOutlined />} label="Exit" onClick={exit} title="Exit (Ctrl+Q)" />
      </div>

      <div style={{ flex: 1, minHeight: 0, overflow: 'auto', background: '#F5F5F3', padding: '8px 12px' }}>
        <Spin spinning={loading || saving}>
          {mode === 'VIEW' && blocked && <Alert type="info" showIcon title={blocked} style={{ marginBottom: 8 }} />}
          {record?.isCancelled && (
            <Alert type="error" showIcon style={{ marginBottom: 8 }}
              title={`Cancelled${record.cancelDate ? ` on ${day(record.cancelDate)}` : ''}: ${record.cancelRemarks || 'no remarks'}`} />
          )}
          <Form form={form} layout="vertical" size="small" disabled={!editing || saving}>
            <Card title="Invoice">
              <Row gutter={12}>
                <Col xs={24} md={8} lg={6}>
                  <Form.Item name="invType" label="Invoice Type" style={FIELD} rules={required('Invoice Type')}>
                    <Select {...select} placeholder="Select Invoice Type…" disabled={mode !== 'ADD'}
                      options={options(setup?.invoiceTypes ?? [], record?.invType)} />
                  </Form.Item>
                </Col>
                <Col xs={12} md={8} lg={4}>
                  <Form.Item name="invNo" label="Invoice No" style={FIELD}>
                    <Input maxLength={8} disabled={!(mode === 'ADD' && setup?.parameter.invNoEditable)}
                      placeholder={mode === 'ADD' ? 'Given on Save' : undefined} />
                  </Form.Item>
                </Col>
                <Col xs={12} md={8} lg={4}>
                  <Form.Item label="Invoice Date" style={FIELD}><Input value={day(invDate)} disabled /></Form.Item>
                </Col>
                <Col xs={24} md={16} lg={7}>
                  <Form.Item name="partyCode" label="Customer" style={FIELD} rules={required('Customer')}>
                    <Select {...select} placeholder="Select Customer…" options={customerOptions} onChange={pickCustomer} />
                  </Form.Item>
                </Col>
                <Col xs={24} md={8} lg={3}>
                  <Form.Item name="payMode" label="Payment Mode" style={FIELD} rules={required('Payment Mode')}>
                    <Select options={PAY_MODES} />
                  </Form.Item>
                </Col>
                <Col xs={24} md={12} lg={10}>
                  <Form.Item name="delCode" label="Delivery Address" style={FIELD} rules={required('Delivery Address')}>
                    <Select {...select} placeholder="Select Delivery Address…" disabled={!editing || !partyCode}
                      options={options(addressList.map((a) => ({ code: a.delCode, name: `${a.companyName}, ${a.city}` })), delCode)}
                      onChange={(v: string) => chooseAddress(addressList.find((a) => a.delCode === v))} />
                  </Form.Item>
                </Col>
                <Col xs={12} md={6} lg={4}>
                  <Form.Item label="GSTIN" style={FIELD}>
                    <Input disabled value={customer?.gstinNo || (record?.partyCode === partyCode ? record?.gstinNo : '') || (customer?.suppType === 'U' ? 'Unregistered' : '')} />
                  </Form.Item>
                </Col>
                <Col xs={12} md={6} lg={3}>
                  <Form.Item label="Place of Supply" style={FIELD}>
                    <Input disabled value={address?.gstStateCode
                      ? `${address.gstStateCode} · ${address.gstStateCode.padStart(2, '0') === (setup?.parameter.divisionGstState ?? '').padStart(2, '0') ? 'CGST + SGST' : 'IGST'}`
                      : ''} />
                  </Form.Item>
                </Col>
                <Col xs={24} md={12} lg={4}>
                  <Form.Item name="areaCode" label="Despatch To" style={FIELD} rules={required('Despatch To')}>
                    <Select {...select} placeholder="Select Area…" options={options(setup?.areas ?? [], record?.areaCode, record?.areaName)} />
                  </Form.Item>
                </Col>
                <Col xs={24} md={12} lg={3}>
                  <Form.Item name="carrierCode" label="Carrier" style={FIELD} rules={required('Carrier')}>
                    <Select {...select} placeholder="Select Carrier…" options={options(setup?.carriers ?? [], record?.carrierCode)} />
                  </Form.Item>
                </Col>
              </Row>
            </Card>

            <Card title="Despatch and Other Details">
              <Tabs size="small" items={[
                {
                  key: 'despatch', label: 'Despatch', forceRender: true,
                  children: (
                    <Row gutter={12}>
                      <Col xs={12} md={4}><Form.Item name="vehicleNo" label="Vehicle No" style={FIELD}><Input maxLength={15} style={{ textTransform: 'uppercase' }} /></Form.Item></Col>
                      <Col xs={12} md={4}><Form.Item name="lrNo" label="LR No" style={FIELD}><Input maxLength={20} style={{ textTransform: 'uppercase' }} /></Form.Item></Col>
                      <Col xs={12} md={4}><Form.Item name="lrDate" label="LR Date" style={FIELD}>{dateInput}</Form.Item></Col>
                      <Col xs={12} md={4}><Form.Item name="delDate" label="Delivery Date" style={FIELD}>{dateInput}</Form.Item></Col>
                      <Col xs={12} md={4}><Form.Item name="prepTime" label="Preparation Time" style={FIELD}><Input maxLength={8} placeholder="HH:mm:ss" /></Form.Item></Col>
                      <Col xs={12} md={4}><Form.Item name="remTime" label="Removal Time" style={FIELD}><Input maxLength={8} placeholder="HH:mm:ss" /></Form.Item></Col>
                    </Row>
                  ),
                },
                {
                  key: 'consignee', label: 'Consignee Address', forceRender: true,
                  children: (
                    <Row gutter={12}>
                      <Col xs={24} md={6}><Form.Item name="consAdd1" label="Address 1" style={FIELD}><Input maxLength={30} /></Form.Item></Col>
                      <Col xs={24} md={6}><Form.Item name="consAdd2" label="Address 2" style={FIELD}><Input maxLength={30} /></Form.Item></Col>
                      <Col xs={24} md={6}><Form.Item name="consAdd4" label="Address 3" style={FIELD}><Input maxLength={30} /></Form.Item></Col>
                      <Col xs={24} md={6}><Form.Item name="consAdd3" label="City" style={FIELD}><Input maxLength={30} /></Form.Item></Col>
                    </Row>
                  ),
                },
                {
                  key: 'other', label: 'Other Details', forceRender: true,
                  children: (
                    <Row gutter={12}>
                      <Col xs={24} md={5}><Form.Item name="bankCode" label="Bank" style={FIELD}><Select {...select} allowClear placeholder="Select Bank…" options={options(setup?.banks ?? [], record?.bankCode)} /></Form.Item></Col>
                      <Col xs={12} md={4}><Form.Item name="poDate" label="PO Date" style={FIELD}>{dateInput}</Form.Item></Col>
                      <Col xs={12} md={4}><Form.Item name="bagsDetails" label="Bags Details" style={FIELD}><Input maxLength={25} /></Form.Item></Col>
                      <Col xs={24} md={5}><Form.Item name="remarks" label="Remarks" style={FIELD}><Input maxLength={50} /></Form.Item></Col>
                      <Col xs={12} md={3}><Form.Item name="rcm" label="Reverse Charge" style={FIELD}><Select options={YES_NO} /></Form.Item></Col>
                      <Col xs={12} md={3}><Form.Item name="serviceInvoice" label="Service Invoice" style={FIELD}><Select options={YES_NO} /></Form.Item></Col>
                    </Row>
                  ),
                },
              ]} />
            </Card>

            <Card title="Scrap Lines" extra={<span style={{ fontSize: 11, color: '#64748B' }}>
              {calculating ? 'Calculating…'
                : editing && current?.storedValues ? 'Stored values of the invoice; a change to the lines recalculates them.'
                  : editing && typeRate !== null ? `Invoice Type ${invType}: GST ${typeRate}%` : ''}
            </span>}>
              <InvoiceLinesGrid editable={editing && !saving} rows={lines} onChange={setLines} figures={figures} setup={setup}
                typeRate={typeRate} />
              {editing && current && current.lines.some((l, i) => l.problem && lines[i] && !isBlank(lines[i])) && (
                <div style={{ color: '#CF1322', fontSize: 12, padding: '4px 4px' }}>
                  {current.lines.map((l, i) => (l.problem && lines[i] && !isBlank(lines[i]) ? <div key={lines[i].key}>Line {i + 1}: {l.problem}</div> : null))}
                </div>
              )}
            </Card>

            <Card title="Totals">
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 18, alignItems: 'flex-end', paddingBottom: 6 }}>
                <Form.Item name="packCharge" label="Packing and Forwarding Charges" style={{ marginBottom: 0, width: 200 }}>
                  <InputNumber controls={false} min={0} max={9999999.99} precision={2} style={{ width: '100%' }} />
                </Form.Item>
                <Figure label="Material Value" value={totals?.materialValue} />
                <Figure label="Taxable Value" value={totals?.taxableValue} />
                <Figure label="CGST" value={totals?.cgst} />
                <Figure label="SGST" value={totals?.sgst} />
                <Figure label="IGST" value={totals?.igst} />
                <Figure label="TCS" value={totals?.tcs} />
                <Figure label="Others" value={totals?.others} />
                <Figure label="Round Off" value={totals?.roundOff} />
                <Figure label="Invoice Amount" value={totals?.totalAmount} strong />
              </div>
            </Card>
          </Form>
        </Spin>
      </div>

      <Modal open={ask === 'unregistered'} title="Unregistered Customer" okText="Yes" cancelText="No" width={440}
        onOk={() => setAsk(null)} onCancel={refuseCustomer}>
        The selected Customer is Unregistered. The invoice will be B2C (no e-invoice). Do you want to continue?
      </Modal>
      <ConfirmDeleteDialog open={ask === 'delete'} itemLabel={`Invoice ${record?.invType} ${record?.invNo}`} deleting={saving}
        onConfirm={() => void remove()} onCancel={() => setAsk(null)} />
      <Modal open={ask === 'cancel'} title={`Cancel Invoice ${record?.invType} ${record?.invNo}`} okText="Cancel Invoice"
        cancelText="Close" okButtonProps={{ danger: true, loading: saving }} onOk={() => void cancelInvoice()}
        onCancel={() => setAsk(null)} destroyOnHidden width={460}>
        <div style={{ fontSize: 12, color: '#64748B', marginBottom: 8 }}>
          The invoice stays in the records as Cancelled and its accounts entry is removed. This cannot be undone.
        </div>
        <label htmlFor="cancel-remarks" style={{ fontSize: 12, fontWeight: 600 }}>Cancellation Remarks *</label>
        <Input.TextArea id="cancel-remarks" rows={2} maxLength={100} value={remarks} autoFocus
          onChange={(e) => setRemarks(e.target.value)} />
      </Modal>
      {record && (
        <InvoicePrint open={printing} divCode={divCode} invType={record.invType} invNo={record.invNo}
          onClose={() => setPrinting(false)}
          onPrinted={() => void invoiceApi.get(record.invType, record.invNo).then(setRecord).catch(() => undefined)} />
      )}
      <UnsavedChangesModal open={ask === 'cancel-edit'} onStay={() => setAsk(null)} onLeave={leaveEdit} />
      <UnsavedChangesModal open={blocker.state === 'blocked'} onStay={() => blocker.reset?.()} onLeave={() => blocker.proceed?.()} />
    </div>
  )
}

// A new form for each document: moving from "new" to the saved invoice starts clean.
export default function InvoiceFormPage() {
  const { pathname } = useLocation()
  return <InvoiceForm key={pathname} />
}
