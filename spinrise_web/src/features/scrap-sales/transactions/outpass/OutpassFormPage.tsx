import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from 'react'
import { useBlocker, useLocation, useNavigate, useParams } from 'react-router-dom'
import { Checkbox, Col, DatePicker, Form, Input, InputNumber, Row, Select, Spin } from 'antd'
import {
  CloseOutlined, DeleteOutlined, EditOutlined, LogoutOutlined, PlusOutlined, PrinterOutlined, SaveOutlined,
} from '@ant-design/icons'
import dayjs, { type Dayjs } from 'dayjs'
import { PRDocBand, TbBtn, TbSep } from '@/shared/components/toolbar/Toolbar'
import { ConfirmDeleteDialog } from '@/shared/components/ConfirmDeleteDialog'
import { UnsavedChangesModal } from '@/shared/components/UnsavedChangesModal'
import { notifyError, notifySuccess } from '@/shared/lib/notificationHelper'
import { erpRowBg, erpTd, erpTh } from '@/shared/styles/erpTable'
import { useAuthStore } from '@/store/authStore'
import { errorMessage } from '@/features/scrap-sales/setup/shared/setupApi'
import { day, quantity, quantityByUnit } from '@/features/scrap-sales/queries/shared/format'
import {
  outpassApi, type CodeName, type OutpassFields, type OutpassInvoice, type OutpassLine, type OutpassRecord,
  type OutpassSave,
} from '../shared/transactionsApi'
import { ISO, useFinancialYear } from '../shared/useFinancialYear'
import { OutpassPrint } from './OutpassPrint'

// Scrap Sales > Transactions > Scrap OutPass (VB6 frmOutpass.frm). Pick the Invoice Date, tick its
// invoices; the lines are their quantities per scrap type and are not typed. The rules are in
// KSP_SpinRiseScrapSales_Outpass_Save.

const LIST = '/scrap-sales/transactions/outpass'

type Mode = 'ADD' | 'VIEW' | 'EDIT'
type Header = Omit<OutpassFields, 'docDate' | 'invDate' | 'wbNetWt'> & { invDate: Dayjs | null; wbNetWt: number | null }

const FIELD = { marginBottom: 6 }
const cell = erpTd({ whiteSpace: 'nowrap', padding: '4px 6px', fontSize: 12 })
const figure = erpTd({ whiteSpace: 'nowrap', padding: '4px 6px', fontSize: 12, textAlign: 'right' })
const idOf = (i: { invType: string; invNo: string }) => `${i.invType}/${i.invNo}`

const headerOf = (r: OutpassRecord): Header & { docNo: string } => ({
  docNo: r.docNo, invDate: r.invDate ? dayjs(r.invDate) : null, areaCode: r.areaCode, carrierCode: r.carrierCode,
  vehicleNo: r.vehicleNo, removalTime: r.removalTime, driverName: r.driverName, phoneNo: r.phoneNo, wbNetWt: r.wbNetWt,
})

const snapshotOf = (h: Partial<Header>, picked: string[]) =>
  JSON.stringify([
    Object.entries(h).filter(([, v]) => v !== undefined && v !== null && v !== '')
      .map(([k, v]) => [k, dayjs.isDayjs(v) ? v.format(ISO) : v]).sort(([a], [b]) => String(a).localeCompare(String(b))),
    [...picked].sort(),
  ])

const options = (list: CodeName[], current?: string, currentName?: string) => {
  const all = list.map((o) => ({ value: o.code, label: `${o.code} - ${o.name}` }))
  if (current && !list.some((o) => o.code === current)) {
    all.unshift({ value: current, label: currentName ? `${current} - ${currentName}` : current })
  }
  return all
}

function Card({ title, extra, children, style }: { title: string; extra?: ReactNode; children: ReactNode; style?: React.CSSProperties }) {
  return (
    <div style={{ background: '#fff', border: '1px solid #E2E8F0', borderRadius: 8, marginBottom: 8, ...style }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', padding: '4px 12px', borderBottom: '1px solid #EDF2F7', background: '#FAFBFD', borderRadius: '8px 8px 0 0' }}>
        <span style={{ fontSize: 11, fontWeight: 700, color: '#4A5568', textTransform: 'uppercase', letterSpacing: '0.08em' }}>{title}</span>
        {extra}
      </div>
      <div style={{ padding: '6px 12px 4px' }}>{children}</div>
    </div>
  )
}

function OutpassForm() {
  const params = useParams<{ docNo: string; docDate: string }>()
  const navigate = useNavigate()
  const { processingDate, fromDate } = useFinancialYear()
  const divCode = useAuthStore((s) => s.session?.division.divCode ?? '')
  const [form] = Form.useForm<Header & { docNo: string }>()
  const [mode, setMode] = useState<Mode>(params.docNo ? 'VIEW' : 'ADD')
  const [record, setRecord] = useState<OutpassRecord | null>(null)
  const [lists, setLists] = useState<{ areas: CodeName[]; carriers: CodeName[]; wbTolerancePer: number }>(
    { areas: [], carriers: [], wbTolerancePer: 1 })
  const [open, setOpen] = useState<{ date: string; list: OutpassInvoice[] } | null>(null)
  const [picked, setPicked] = useState<string[]>([])
  const [loading, setLoading] = useState(true)
  const [saving, setSaving] = useState(false)
  const [ask, setAsk] = useState<'cancel-edit' | 'delete' | null>(null)
  const [printing, setPrinting] = useState(false)
  const opened = useRef('')
  const leaving = useRef(false)
  const busy = useRef(false)
  const editing = mode !== 'VIEW'
  const docDate = record ? record.docDate.slice(0, 10) : processingDate
  const invDate = Form.useWatch('invDate', form)
  const wbNetWt = Form.useWatch('wbNetWt', form)
  const invDateText = invDate ? invDate.format(ISO) : ''

  useEffect(() => { document.title = 'Scrap OutPass | Spinrise ERP' }, [])

  const apply = useCallback((r: OutpassRecord) => {
    form.resetFields()
    form.setFieldsValue(headerOf(r))
    setPicked([...new Set(r.lines.map(idOf))])
  }, [form])

  useEffect(() => {
    let cancelled = false
    const load = async () => {
      try {
        const [setup, stored] = await Promise.all([
          outpassApi.setup(),
          params.docNo ? outpassApi.get(params.docNo, params.docDate!) : Promise.resolve(null),
        ])
        if (cancelled) return
        setLists(setup)
        setRecord(stored)
        if (stored) {
          apply(stored)
        } else {
          const start: Partial<Header> = { invDate: dayjs(processingDate), removalTime: dayjs().format('HH:mm') }
          form.setFieldsValue(start)
          opened.current = snapshotOf(start, [])
        }
      } catch (e) {
        if (!cancelled) notifyError(errorMessage(e, 'The OutPass could not be loaded.'))
      } finally {
        if (!cancelled) setLoading(false)
      }
    }
    void load()
    return () => { cancelled = true }
  }, [params.docNo, params.docDate, processingDate, apply, form])

  // The invoices of the Invoice Date that may go on this OutPass.
  useEffect(() => {
    if (!editing || !invDateText || loading) return
    let cancelled = false
    outpassApi.invoices(invDateText, record?.docNo, record ? record.docDate.slice(0, 10) : undefined)
      .then((list) => {
        if (cancelled) return
        setOpen({ date: invDateText, list })
        // Ticks of another date's invoices are dropped.
        setPicked((p) => p.filter((id) => list.some((i) => idOf(i) === id)))
      })
      .catch((e) => notifyError(errorMessage(e, 'The invoices could not be loaded.')))
    return () => { cancelled = true }
  }, [editing, invDateText, loading, record])

  const invoices = useMemo(() => (open && open.date === invDateText ? open.list : []), [open, invDateText])
  const loadingInvoices = editing && !!invDateText && open?.date !== invDateText

  const lines: OutpassLine[] = editing
    ? invoices.filter((i) => picked.includes(idOf(i)))
      .flatMap((i) => i.lines.map((l) => ({ ...l, printedNo: i.printedNo })))
    : record?.lines ?? []
  // The weighbridge weight is compared with the lines in KGS; other units are not weight.
  const weightQty = lines.filter((l) => ['KGS', 'KG'].includes(l.uom.trim().toUpperCase())).reduce((t, l) => t + l.qty, 0)

  // The first invoice ticked gives its Area, Carrier and Vehicle, where they are still blank.
  const toggle = (invoice: OutpassInvoice, on: boolean) => {
    setPicked((p) => (on ? [...p, idOf(invoice)] : p.filter((id) => id !== idOf(invoice))))
    if (!on) return
    const h = form.getFieldsValue()
    form.setFieldsValue({
      areaCode: h.areaCode || invoice.areaCode || undefined,
      carrierCode: h.carrierCode || invoice.carrierCode || undefined,
      vehicleNo: h.vehicleNo || invoice.vehicleNo.slice(0, 15),
    })
  }

  const isChanged = useCallback(
    () => mode !== 'VIEW' && !loading && snapshotOf(form.getFieldsValue(true) as Header, picked) !== opened.current,
    [mode, loading, form, picked])

  const blocker = useBlocker(({ currentLocation, nextLocation }) =>
    !leaving.current && currentLocation.pathname !== nextLocation.pathname && isChanged())

  const go = (to: string) => { leaving.current = true; void navigate(to) }

  const modify = () => {
    opened.current = snapshotOf(form.getFieldsValue(true) as Header, picked)
    setOpen(null)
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
    if (!editing || busy.current || loading || loadingInvoices) return
    busy.current = true
    try {
      try {
        await form.validateFields()
      } catch {
        notifyError('Please fill the fields marked in the OutPass.')
        return
      }
      const chosen = invoices.filter((i) => picked.includes(idOf(i)))
      if (chosen.length === 0) { notifyError('Select at least one invoice.'); return }
      const h = form.getFieldsValue(true) as Header
      const text = (v: string | undefined) => (v ?? '').trim()
      const values: OutpassSave = {
        docDate, invDate: invDateText, areaCode: h.areaCode ?? '', carrierCode: h.carrierCode ?? '',
        vehicleNo: text(h.vehicleNo), removalTime: text(h.removalTime), driverName: text(h.driverName),
        phoneNo: text(h.phoneNo), wbNetWt: h.wbNetWt ?? null,
        invoices: chosen.map(({ invType, invNo }) => ({ invType, invNo })),
      }
      setSaving(true)
      if (mode === 'ADD') {
        const docNo = await outpassApi.add(values)
        notifySuccess(`OutPass ${docNo} saved.`)
        go(`${LIST}/${docNo}/${docDate}`)
      } else {
        await outpassApi.update(record!.docNo, docDate, values)
        notifySuccess(`OutPass ${record!.docNo} updated.`)
        const stored = await outpassApi.get(record!.docNo, docDate)
        setRecord(stored)
        apply(stored)
        setMode('VIEW')
      }
    } catch (e) {
      notifyError(errorMessage(e, 'The OutPass could not be saved.'))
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
      await outpassApi.remove(record.docNo, docDate)
      notifySuccess(`OutPass ${record.docNo} deleted.`)
      go(LIST)
    } catch (e) {
      notifyError(errorMessage(e, 'The OutPass could not be deleted.'))
    } finally {
      busy.current = false
      setSaving(false)
      setAsk(null)
    }
  }

  const canModify = !loading && mode === 'VIEW' && !!record
  const add = () => void navigate(`${LIST}/new`)
  const exit = () => void navigate(LIST)

  const print = () => setPrinting(true)

  const actions = { add, save, modify, cancelEdit, exit, print, canModify, editing, ask }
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
        case 'p': e.preventDefault(); if (s.canModify) s.print(); break
        case 'd': e.preventDefault(); if (s.canModify) setAsk('delete'); break
        case 'backspace': if (inField) return; e.preventDefault(); s.cancelEdit(); break
        case 'q': e.preventDefault(); s.exit(); break
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  // In view the invoices are the ones on the stored lines.
  const shownInvoices = editing ? invoices
    : [...new Map((record?.lines ?? []).map((l) => [idOf(l), l])).values()]
      .map((l) => ({ invType: l.invType, invNo: l.invNo, printedNo: l.printedNo, partyName: l.partyName, areaCode: '', carrierCode: '', vehicleNo: '', lines: [] }))
  const select = { showSearch: true, optionFilterProp: 'label', popupMatchSelectWidth: false } as const
  const required = (label: string) => [{ required: true, message: `Please select ${label}` }]
  const difference = wbNetWt && weightQty ? weightQty - wbNetWt : null
  // A warning only: the OutPass can still be saved.
  const beyond = difference !== null && !!wbNetWt && Math.abs(difference) > (wbNetWt * lists.wbTolerancePer) / 100
  const signed = difference === null ? '' : `${difference > 0 ? '+' : ''}${quantity(difference)}`

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: '1 1 0', height: 0, minHeight: 0, overflow: 'hidden' }}>
      <PRDocBand breadcrumb={['Transactions', 'Scrap OutPass', record ? record.docNo : 'New']}
        mode={mode === 'VIEW' ? undefined : mode} />
      <div style={{ background: '#fff', borderBottom: '1px solid #E2E2E2', display: 'flex', alignItems: 'center', gap: 4, padding: '0 12px', height: 44, flexShrink: 0 }}>
        <TbBtn icon={<PlusOutlined />} label="Add" onClick={add} disabled={editing} title="Add (Ctrl+A)" />
        <TbBtn icon={<EditOutlined />} label="Modify" onClick={modify} disabled={!canModify} title="Modify (Ctrl+M)" />
        <TbBtn icon={<SaveOutlined />} label="Save" onClick={() => void save()} disabled={!editing || saving || loading} title="Save (Ctrl+S)" />
        <TbBtn icon={<CloseOutlined />} label="Cancel" onClick={cancelEdit} disabled={!editing || saving} title="Cancel (Ctrl+Backspace)" />
        <TbSep />
        <TbBtn icon={<DeleteOutlined />} label="Delete" onClick={() => setAsk('delete')} disabled={!canModify} title="Delete (Ctrl+D)" />
        <TbBtn icon={<PrinterOutlined />} label="Print" onClick={print} disabled={!canModify} title="Print (Ctrl+P)" />
        <TbSep />
        <TbBtn icon={<LogoutOutlined />} label="Exit" onClick={exit} title="Exit (Ctrl+Q)" />
      </div>

      <div style={{ flex: 1, minHeight: 0, overflow: 'auto', background: '#F5F5F3', padding: '8px 12px' }}>
        <Spin spinning={loading || saving}>
          <Form form={form} layout="vertical" size="small" disabled={!editing || saving}>
            <Card title="OutPass">
              <Row gutter={12}>
                <Col xs={12} md={6} lg={3}><Form.Item name="docNo" label="OutPass No" style={FIELD}><Input disabled placeholder="Given on Save" /></Form.Item></Col>
                <Col xs={12} md={6} lg={3}><Form.Item label="OutPass Date" style={FIELD}><Input disabled value={day(docDate)} /></Form.Item></Col>
                <Col xs={12} md={6} lg={3}>
                  <Form.Item name="invDate" label="Invoice Date" style={FIELD} rules={required('Invoice Date')}>
                    <DatePicker format="DD-MMM-YYYY" style={{ width: '100%' }} allowClear={false}
                      disabledDate={(d) => d.format(ISO) < fromDate || d.format(ISO) > docDate} />
                  </Form.Item>
                </Col>
                <Col xs={24} md={6} lg={5}>
                  <Form.Item name="areaCode" label="Area (Destination)" style={FIELD} rules={required('Area')}>
                    <Select {...select} placeholder="Select Area…" options={options(lists.areas, record?.areaCode, record?.destination)} />
                  </Form.Item>
                </Col>
                <Col xs={24} md={6} lg={5}>
                  <Form.Item name="carrierCode" label="Carrier" style={FIELD} rules={required('Carrier')}>
                    <Select {...select} placeholder="Select Carrier…" options={options(lists.carriers, record?.carrierCode)} />
                  </Form.Item>
                </Col>
                <Col xs={12} md={6} lg={3}><Form.Item name="vehicleNo" label="Vehicle No" style={FIELD}><Input maxLength={15} style={{ textTransform: 'uppercase' }} /></Form.Item></Col>
                <Col xs={12} md={6} lg={2}>
                  <Form.Item name="removalTime" label="Removal Time" style={FIELD}
                    rules={[{ pattern: /^([01]\d|2[0-3]):[0-5]\d$/, message: 'Use HH:mm' }]}>
                    <Input maxLength={5} placeholder="HH:mm" />
                  </Form.Item>
                </Col>
                <Col xs={12} md={8} lg={5}><Form.Item name="driverName" label="Driver Name" style={FIELD}><Input maxLength={50} style={{ textTransform: 'uppercase' }} /></Form.Item></Col>
                <Col xs={12} md={6} lg={4}>
                  <Form.Item name="phoneNo" label="Phone No" style={FIELD} rules={[{ pattern: /^[0-9 +()/,-]*$/, message: 'Please enter a valid Phone No' }]}>
                    <Input maxLength={15} />
                  </Form.Item>
                </Col>
                <Col xs={12} md={6} lg={4}>
                  <Form.Item name="wbNetWt" label="Weighbridge Net Weight" style={FIELD}>
                    <InputNumber controls={false} min={0} max={999999.999} precision={3} style={{ width: '100%' }} />
                  </Form.Item>
                </Col>
                <Col xs={12} md={6} lg={4}>
                  <Form.Item label="Difference (KGS − Weighbridge)" style={FIELD}
                    validateStatus={beyond ? 'warning' : undefined}
                    help={beyond ? `Beyond the tolerance of ${lists.wbTolerancePer}%` : undefined}>
                    <Input disabled value={signed} style={beyond ? { color: '#AD6800', fontWeight: 700 } : undefined} />
                  </Form.Item>
                </Col>
              </Row>
            </Card>
          </Form>

          <Row gutter={8}>
            <Col xs={24} lg={8}>
              <Card title="Invoices" extra={<span style={{ fontSize: 11, color: '#64748B' }}>{picked.length} selected</span>}>
                <div style={{ maxHeight: 330, overflow: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse' }} aria-label="Invoices">
                    <thead><tr>{['', 'Type', 'Invoice Serial', 'Customer'].map((c) => <th key={c || 'pick'} style={erpTh({ textAlign: 'left' })}>{c}</th>)}</tr></thead>
                    <tbody>
                      {shownInvoices.length === 0 ? (
                        <tr><td colSpan={4} style={erpTd({ textAlign: 'center', color: '#888', padding: 18 })}>
                          {loadingInvoices ? <Spin size="small" /> : 'No open invoices on this Invoice Date.'}
                        </td></tr>
                      ) : shownInvoices.map((i, n) => (
                        <tr key={idOf(i)} style={{ background: erpRowBg(n) }}>
                          <td style={cell}>
                            <Checkbox aria-label={`Invoice ${i.invType} ${i.invNo}`} checked={picked.includes(idOf(i))}
                              disabled={!editing || saving} onChange={(e) => toggle(i, e.target.checked)} />
                          </td>
                          <td style={cell}>{i.invType}</td>
                          <td style={{ ...cell, fontWeight: 600 }}>{i.printedNo || i.invNo}</td>
                          <td style={erpTd({ fontSize: 12 })}>{i.partyName}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </Card>
            </Col>
            <Col xs={24} lg={16}>
              <Card title="OutPass Lines">
                <div style={{ maxHeight: 330, overflow: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse' }} aria-label="OutPass lines">
                    <thead><tr>{['#', 'Invoice', 'Scrap Type ID', 'Description', 'UOM', 'Quantity'].map((c) =>
                      <th key={c} style={erpTh({ textAlign: c === 'Quantity' ? 'right' : 'left' })}>{c}</th>)}</tr></thead>
                    <tbody>
                      {lines.length === 0 ? (
                        <tr><td colSpan={6} style={erpTd({ textAlign: 'center', color: '#888', padding: 18 })}>Tick the invoices to list their scrap.</td></tr>
                      ) : lines.map((l, i) => (
                        <tr key={`${idOf(l)}/${l.scrapCode}/${i}`} style={{ background: erpRowBg(i) }}>
                          <td style={cell}>{i + 1}</td>
                          <td style={cell}>{l.printedNo || `${l.invType} ${l.invNo}`}</td>
                          <td style={cell}>{l.scrapCode}</td>
                          <td style={erpTd({ fontSize: 12 })}>{l.scrapName}</td>
                          <td style={cell}>{l.uom}</td>
                          <td style={figure}>{quantity(l.qty)}</td>
                        </tr>
                      ))}
                    </tbody>
                    {lines.length > 0 && (
                      <tfoot style={{ position: 'sticky', bottom: 0 }}>
                        <tr>
                          <td colSpan={5} style={{ ...figure, fontWeight: 700, background: '#EEF2F8' }}>Total</td>
                          {/* Quantities of different units are shown apart. */}
                          <td style={{ ...figure, fontWeight: 700, background: '#EEF2F8' }}>
                            {quantityByUnit(lines).map((t) => <div key={t}>{t}</div>)}
                          </td>
                        </tr>
                      </tfoot>
                    )}
                  </table>
                </div>
              </Card>
            </Col>
          </Row>
        </Spin>
      </div>

      {printing && record && (
        <OutpassPrint divCode={divCode} docNo={record.docNo} docDate={docDate} onClose={() => setPrinting(false)} />
      )}
      <ConfirmDeleteDialog open={ask === 'delete'} itemLabel={`OutPass ${record?.docNo}`} deleting={saving}
        onConfirm={() => void remove()} onCancel={() => setAsk(null)} />
      <UnsavedChangesModal open={ask === 'cancel-edit'} onStay={() => setAsk(null)} onLeave={leaveEdit} />
      <UnsavedChangesModal open={blocker.state === 'blocked'} onStay={() => blocker.reset?.()} onLeave={() => blocker.proceed?.()} />
    </div>
  )
}

export default function OutpassFormPage() {
  const { pathname } = useLocation()
  return <OutpassForm key={pathname} />
}
