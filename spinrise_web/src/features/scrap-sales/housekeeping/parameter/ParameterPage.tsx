import { useCallback, useEffect, useRef, useState, type ReactNode } from 'react'
import { Col, Form, Input, InputNumber, Radio, Row, Select, Spin } from 'antd'
import { CloseOutlined, EditOutlined, LogoutOutlined, PlusOutlined, SaveOutlined } from '@ant-design/icons'
import { useBlocker, useNavigate } from 'react-router-dom'
import { PRDocBand, TbBtn, TbSep } from '@/shared/components/toolbar/Toolbar'
import { UnsavedChangesModal } from '@/shared/components/UnsavedChangesModal'
import { notifyError, notifySuccess } from '@/shared/lib/notificationHelper'
import { useAuthStore } from '@/store/authStore'
import { errorMessage } from '@/features/scrap-sales/setup/shared/setupApi'
import { housekeepingApi, type ScrapParameter } from '../shared/housekeepingApi'
import './ParameterPage.css'

// Scrap Sales > House Keeping > Parameter (VB6 frmParam.frm, ModuleMenu mnuparameter, dbo.ig_wparam),
// as Spinrise's features/housekeeping/parameter: one record for each division. Add is enabled only
// while the division has none; Modify re-opens it; there is no Delete. The old levies' rounding
// (cess, BED, AED, IT, surcharge) is not on the screen and stays as stored.

type Mode = 'QUERY' | 'ADD' | 'EDIT'

// ERP 7.4 Add opened with Invoice No Editable = Yes and every rounding 0.
const NEW_VALUES: ScrapParameter = {
  invNoEdit: 'Y', assessableRound: 0, taxRound: 0, cgstRound: 0, sgstRound: 0, igstRound: 0, tcsRound: 0,
  invoiceTotalRound: 0, taxAddForTcs: 'N', taxIncludesTcs: 'N', packingForTax: 'N', packingForTcs: 'N',
  eInvoice: 'N', eInvoiceUrl: '', tcsPerNoPan: null, othersForTax: 'N', stockCheck: 'N', wbTolerancePer: null,
}

const ROUNDINGS: { name: keyof ScrapParameter; label: string }[] = [
  { name: 'assessableRound', label: 'Assessable Value' },
  { name: 'taxRound', label: 'Tax' },
  { name: 'cgstRound', label: 'CGST' },
  { name: 'sgstRound', label: 'SGST' },
  { name: 'igstRound', label: 'IGST' },
  { name: 'tcsRound', label: 'TCS' },
  { name: 'invoiceTotalRound', label: 'Invoice Total' },
]

const DECIMALS = [0, 1, 2].map((v) => ({ value: v, label: String(v) }))

const snapshot = (v: ScrapParameter) =>
  JSON.stringify({ ...v, eInvoiceUrl: (v.eInvoiceUrl ?? '').trim() }, Object.keys(NEW_VALUES))

function Card({ title, children }: { title: string; children: ReactNode }) {
  return (
    <div style={{ background: '#fff', border: '1px solid #E2E8F0', borderRadius: 8, marginBottom: 6 }}>
      <div style={{ padding: '4px 12px', borderBottom: '1px solid #EDF2F7', background: '#FAFBFD', borderRadius: '8px 8px 0 0' }}>
        <span style={{ fontSize: 11, fontWeight: 700, color: '#4A5568', textTransform: 'uppercase', letterSpacing: '0.08em' }}>{title}</span>
      </div>
      <div style={{ padding: '4px 12px 0' }}>{children}</div>
    </div>
  )
}

// Compact fields, so the whole Parameter fits the window.
const FIELD = { marginBottom: 4 }

function YesNoField({ name, label }: { name: keyof ScrapParameter; label: string }) {
  return (
    <Form.Item name={name} label={label} style={FIELD} rules={[{ required: true, message: `Please select ${label}` }]}>
      <Radio.Group options={[{ value: 'Y', label: 'Yes' }, { value: 'N', label: 'No' }]} />
    </Form.Item>
  )
}

export default function ParameterPage() {
  const navigate = useNavigate()
  const divCode = useAuthStore((s) => s.session?.division.divCode ?? '')
  const [form] = Form.useForm<ScrapParameter>()
  const [stored, setStored] = useState<ScrapParameter | null>(null)
  const [mode, setMode] = useState<Mode>('QUERY')
  const [loading, setLoading] = useState(true)
  const [loaded, setLoaded] = useState(false)
  const [saving, setSaving] = useState(false)
  const [askCancel, setAskCancel] = useState(false)
  const opened = useRef('')
  const busy = useRef(false)
  const eInvoice = Form.useWatch('eInvoice', form)
  const editing = mode !== 'QUERY'

  useEffect(() => { document.title = 'Parameter | Spinrise ERP' }, [])

  const show = useCallback((values: ScrapParameter | null) => {
    form.resetFields()
    if (values) form.setFieldsValue(values)
  }, [form])

  const read = useCallback(async () => {
    try {
      const row = await housekeepingApi.getParameter()
      setStored(row)
      show(row)
      setLoaded(true)
    } catch (e) {
      notifyError(errorMessage(e, 'The Parameter could not be loaded.'))
    } finally {
      setLoading(false)
    }
  }, [show])

  // oxlint-disable-next-line react/set-state-in-effect -- fetch on mount, state set asynchronously
  useEffect(() => { void read() }, [read, divCode])

  const isChanged = useCallback(
    () => editing && snapshot(form.getFieldsValue(true) as ScrapParameter) !== opened.current,
    [editing, form])

  const open = (next: 'ADD' | 'EDIT') => {
    const values = next === 'ADD' ? NEW_VALUES : stored!
    show(values)
    opened.current = snapshot(values)
    setMode(next)
  }

  const leaveEdit = useCallback(() => {
    setAskCancel(false)
    setMode('QUERY')
    show(stored)
  }, [show, stored])

  const cancel = () => { if (!editing) return; if (isChanged()) setAskCancel(true); else leaveEdit() }

  const save = async () => {
    if (!editing || busy.current) return
    busy.current = true
    try {
      let values: ScrapParameter
      try {
        await form.validateFields()
        values = form.getFieldsValue(true) as ScrapParameter
      } catch {
        return
      }
      setSaving(true)
      const payload = { ...values, eInvoiceUrl: (values.eInvoiceUrl ?? '').trim() }
      if (mode === 'ADD') await housekeepingApi.addParameter(payload)
      else await housekeepingApi.updateParameter(payload)
      notifySuccess(mode === 'ADD' ? 'Parameter saved.' : 'Parameter updated.')
      opened.current = snapshot(values)
      setMode('QUERY')
      setLoading(true)
      await read()
    } catch (e) {
      notifyError(errorMessage(e, 'The Parameter could not be saved.'))
    } finally {
      busy.current = false
      setSaving(false)
    }
  }

  // Leaving the screen (sidebar, Exit) with unsaved changes asks first.
  const blocker = useBlocker(({ currentLocation, nextLocation }) =>
    currentLocation.pathname !== nextLocation.pathname && isChanged())
  const exit = () => void navigate('/main')

  const canAdd = loaded && !loading && !editing && stored === null
  const canModify = loaded && !loading && !editing && stored !== null

  const keys = useRef({ canAdd, canModify, editing, saving, open, save, cancel, exit })
  useEffect(() => { keys.current = { canAdd, canModify, editing, saving, open, save, cancel, exit } })
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!e.ctrlKey || e.altKey || e.metaKey) return
      const s = keys.current
      const tag = (e.target as HTMLElement | null)?.tagName?.toLowerCase()
      const inField = tag === 'input' || tag === 'textarea'
      switch (e.key.toLowerCase()) {
        case 'a': if (inField) return; e.preventDefault(); if (s.canAdd) s.open('ADD'); break
        case 'm': e.preventDefault(); if (s.canModify) s.open('EDIT'); break
        case 's': e.preventDefault(); if (s.editing && !s.saving) void s.save(); break
        case 'backspace': if (inField) return; e.preventDefault(); s.cancel(); break
        case 'q': e.preventDefault(); s.exit(); break
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: '1 1 0', height: 0, minHeight: 0, overflow: 'hidden' }}>
      <PRDocBand breadcrumb={['House Keeping', 'Parameter']} mode={mode === 'QUERY' ? undefined : mode} />
      <div style={{ background: '#fff', borderBottom: '1px solid #E2E2E2', display: 'flex', alignItems: 'center', gap: 4, padding: '0 12px', height: 44, flexShrink: 0 }}>
        <TbBtn icon={<PlusOutlined />} label="Add" onClick={() => open('ADD')} disabled={!canAdd} title="Add (Ctrl+A)" />
        <TbBtn icon={<EditOutlined />} label="Modify" onClick={() => open('EDIT')} disabled={!canModify} title="Modify (Ctrl+M)" />
        <TbSep />
        <TbBtn icon={<SaveOutlined />} label="Save" onClick={() => void save()} disabled={!editing || saving} title="Save (Ctrl+S)" />
        <TbBtn icon={<CloseOutlined />} label="Cancel" onClick={cancel} disabled={!editing || saving} title="Cancel (Ctrl+Backspace)" />
        <TbSep />
        <TbBtn icon={<LogoutOutlined />} label="Exit" onClick={exit} title="Exit (Ctrl+Q)" />
      </div>

      <div style={{ flex: 1, minHeight: 0, overflow: 'auto', background: '#F5F5F3', padding: '8px 12px' }}>
        <Spin spinning={loading || saving}>
          {loaded && !loading && stored === null && !editing && (
            <div style={{ padding: '8px 12px', marginBottom: 10, background: '#FFF7E6', border: '1px solid #FFD591', borderRadius: 8, fontSize: 12 }}>
              No Parameter is defined for this division. Click Add to create it.
            </div>
          )}
          <Form form={form} layout="vertical" className="scrap-param" disabled={!editing || saving} style={{ maxWidth: 1200 }}>
            <Card title="Invoice">
              <Row gutter={16}>
                <Col xs={24} md={8}><YesNoField name="invNoEdit" label="Invoice No Editable" /></Col>
                <Col xs={24} md={8}>
                  <Form.Item name="tcsPerNoPan" label="TCS % for Buyer without PAN" style={FIELD}>
                    <InputNumber min={0} max={100} precision={2} style={{ width: '100%' }}
                      placeholder={editing ? 'Blank = 5; twice the rate when higher' : undefined} />
                  </Form.Item>
                </Col>
                <Col xs={24} md={8}><YesNoField name="stockCheck" label="Check Scrap Stock" /></Col>
                <Col xs={24} md={8}><YesNoField name="othersForTax" label="Others Added for Tax" /></Col>
                <Col xs={24} md={8}>
                  <Form.Item name="wbTolerancePer" label="Weighbridge Tolerance %" style={FIELD}>
                    <InputNumber min={0} max={100} precision={2} style={{ width: '100%' }} placeholder={editing ? 'Blank = 1' : undefined} />
                  </Form.Item>
                </Col>
              </Row>
            </Card>
            {/* All the roundings on one line; in a narrow window they wrap into equal columns. */}
            <Card title="Rounding (decimal places)">
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(110px, 1fr))', columnGap: 12 }}>
                {ROUNDINGS.map((r) => (
                  <Form.Item key={r.name} name={r.name} label={r.label} style={FIELD}
                    rules={[{ required: true, message: `Please select ${r.label}` }]}>
                    <Select options={DECIMALS} placeholder="Select…" />
                  </Form.Item>
                ))}
              </div>
            </Card>
            <Row gutter={8}>
              <Col xs={24} lg={12}>
                <Card title="TCS">
                  <Row gutter={12}>
                    <Col xs={24} sm={12}><YesNoField name="taxAddForTcs" label="Tax Amount to be Added for TCS" /></Col>
                    <Col xs={24} sm={12}><YesNoField name="taxIncludesTcs" label="Tax Amount Includes TCS Amount" /></Col>
                  </Row>
                </Card>
              </Col>
              <Col xs={24} lg={12}>
                <Card title="Packing Charges">
                  <Row gutter={12}>
                    <Col xs={24} sm={12}><YesNoField name="packingForTax" label="Packing Charges Added for Tax" /></Col>
                    <Col xs={24} sm={12}><YesNoField name="packingForTcs" label="Packing Charges Added for TCS" /></Col>
                  </Row>
                </Card>
              </Col>
            </Row>
            <Card title="E-Invoice">
              <Row gutter={16}>
                <Col xs={24} md={6}><YesNoField name="eInvoice" label="E-Invoice" /></Col>
                <Col xs={24} md={18}>
                  <Form.Item
                    style={FIELD}
                    name="eInvoiceUrl"
                    label="E-Invoice URL"
                    required={eInvoice === 'Y'}
                    dependencies={['eInvoice']}
                    rules={[({ getFieldValue }) => ({
                      validator: (_, value: string | undefined) => {
                        const url = (value ?? '').trim()
                        if (!url) {
                          return getFieldValue('eInvoice') === 'Y'
                            ? Promise.reject(new Error('E-Invoice URL should not be empty')) : Promise.resolve()
                        }
                        return /^https?:\/\/\S+$/i.test(url) ? Promise.resolve()
                          : Promise.reject(new Error('E-Invoice URL should start with http:// or https:// and have no spaces'))
                      },
                    })]}
                  >
                    <Input maxLength={100} placeholder={editing ? 'Enter E-Invoice URL' : undefined} onPressEnter={() => void save()} />
                  </Form.Item>
                </Col>
              </Row>
            </Card>
          </Form>
        </Spin>
      </div>

      <UnsavedChangesModal open={askCancel} onStay={() => setAskCancel(false)} onLeave={leaveEdit} />
      <UnsavedChangesModal open={blocker.state === 'blocked'} onStay={() => blocker.reset?.()} onLeave={() => blocker.proceed?.()} />
    </div>
  )
}
