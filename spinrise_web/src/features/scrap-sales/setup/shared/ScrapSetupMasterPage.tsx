import { Fragment, useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { useNavigate } from 'react-router-dom'
import { Button, Checkbox, Col, DatePicker, Form, Input, InputNumber, Modal, Pagination, Row, Select, Space, Spin, Tabs } from 'antd'
import type { FormRule } from 'antd'
import {
  CaretDownOutlined,
  CaretUpOutlined,
  DeleteOutlined,
  EditOutlined,
  FileExcelOutlined,
  LogoutOutlined,
  PlusOutlined,
  PrinterOutlined,
  ReloadOutlined,
  SearchOutlined,
} from '@ant-design/icons'
import { notifyError, notifySuccess } from '@/shared/lib/notificationHelper'
import { crystalErrorMessage, renderCrystalReport } from '@/shared/api/crystalReportApi'
import { ReportPreviewModal } from '@/shared/components/ReportPreviewModal'
import { useAuthStore } from '@/store/authStore'
import { PRDocBand, RecordCountLabel, TbBtn, TbSep } from '@/shared/components/toolbar/Toolbar'
import { ConfirmDeleteDialog } from '@/shared/components/ConfirmDeleteDialog'
import { UnsavedChangesModal } from '@/shared/components/UnsavedChangesModal'
import { erpRowBg, erpTd, erpTh } from '@/shared/styles/erpTable'
import type { LookupOption, SetupProvider } from './setupApi'
import { errorMessage, fetchLookup } from './setupApi'
import {
  cleanValue,
  formatDate,
  formValue,
  type SetupConfig,
  type SetupField,
  type SetupLookups,
  type SetupFormValues,
  type SetupRow,
  type SetupValue,
} from './setupTypes'
import './ScrapSetupMasterPage.css'

// ── Scrap Sales > Setup — one page for every master ────────────────────────
// Same layout and behaviour as Spinrise's Purchase Order Setup screens
// (features/setup/category/pages/CategoryPage.tsx, tax/TaxPage.tsx):
//   PRDocBand (breadcrumb, Add/Edit mode chip, record count) → toolbar
//   (Add, Refresh, Excel | Exit) → search strip → ERP grid with row Edit /
//   Delete and pagination → Add/Edit modal (Cancel, Save / Update) →
//   confirm-delete dialog → unsaved-changes prompt.
// Shortcuts: Ctrl+A Add, Ctrl+Q Exit. Toasts: `<Title> "<code>" created / updated / deleted.`

const PAGE_SIZE_OPTIONS = [10, 20, 50, 100]
const EXIT_ROUTE = '/main'
const DATE_FORMAT = 'DD-MMM-YYYY'

type SortState = { key: string; dir: 'asc' | 'desc' } | null
type ModalMode = 'ADD' | 'EDIT'

interface Props<T extends SetupRow> {
  config:   SetupConfig
  provider: SetupProvider<T>
}

function rawText(row: SetupRow, key: string): string {
  const v = row[key]
  return v == null ? '' : String(v)
}

function cellText(row: SetupRow, field: SetupField): string {
  if (field.gridText) return field.gridText(row)
  switch (field.kind) {
    case 'choice': {
      const v = rawText(row, field.name)
      return field.options.find((o) => o.value === v)?.label ?? v
    }
    case 'date':
      return formatDate(row[field.name])
    case 'flag':
      return row[field.name] === true || row[field.name] === 'Y' ? 'Yes' : 'No'
    default:
      return rawText(row, field.name)
  }
}

function alignOf(field: SetupField, index: number): 'left' | 'center' | 'right' {
  if (index === 0) return 'center'
  if (field.gridAlign) return field.gridAlign
  if (field.kind === 'number') return 'right'
  if (field.kind === 'flag' || field.kind === 'date') return 'center'
  return 'left'
}

function rulesFor(field: SetupField, editRow: SetupRow | null, lookups: SetupLookups): FormRule[] {
  const rules: FormRule[] = []
  const verb = field.kind === 'choice' || field.kind === 'lookup' || field.kind === 'date' ? 'select' : 'enter'
  const requiredWhen = field.requiredWhen
  if (requiredWhen) {
    rules.push(({ getFieldsValue }) => ({
      required: requiredWhen(getFieldsValue(true) as SetupFormValues, lookups),
      whitespace: field.kind === 'text',
      message: `Please ${verb} ${field.label}`,
    }))
  }
  const optionalNow = field.optionalWhenBlankOnEdit === true && editRow !== null && !editRow[field.name]
  if (field.required && !optionalNow && field.kind !== 'flag') {
    rules.push(field.kind === 'text'
      ? { required: true, whitespace: true, message: `Please enter ${field.label}` }
      : { required: true, message: `Please ${verb} ${field.label}` })
  }
  if (field.kind === 'number') {
    rules.push({
      validator: (_, value: unknown) =>
        value === null || value === undefined || (typeof value === 'number' && value >= field.min && value <= field.max)
          ? Promise.resolve()
          : Promise.reject(new Error(`${field.label} must be between ${field.min} and ${field.max}`)),
    })
  }
  if (field.kind === 'text' && field.pattern) {
    const { regex, message } = field.pattern
    rules.push({
      validator: (_, value: unknown) =>
        value == null || String(value).trim() === '' || regex.test(String(value).trim())
          ? Promise.resolve()
          : Promise.reject(new Error(message)),
    })
  }
  if (field.validate) {
    const check = field.validate
    rules.push(({ getFieldsValue }) => ({
      validator: (_, value: SetupValue) => {
        const message = check(value, getFieldsValue(true) as SetupFormValues)
        return message ? Promise.reject(new Error(message)) : Promise.resolve()
      },
    }))
  }
  return rules
}

export function ScrapSetupMasterPage<T extends SetupRow>({ config, provider }: Props<T>) {
  const navigate = useNavigate()
  const [form] = Form.useForm<SetupFormValues>()

  const [rows, setRows] = useState<T[]>([])
  const [loading, setLoading] = useState(true)
  const [exporting, setExporting] = useState(false)
  const [search, setSearch] = useState('')
  const [sort, setSort] = useState<SortState>(null)
  const [page, setPage] = useState(1)
  const [pageSize, setPageSize] = useState(10)
  // The mode and the row stay set after the popup closes, so its title, button and locked fields do
  // not change to Add while the closing animation is still showing.
  const [modalOpen, setModalOpen] = useState(false)
  const [modalMode, setModalMode] = useState<ModalMode | null>(null)
  const [editRow, setEditRow] = useState<T | null>(null)
  const [saving, setSaving] = useState(false)
  const [unsavedOpen, setUnsavedOpen] = useState(false)
  const [deleteTarget, setDeleteTarget] = useState<T | null>(null)
  const [deleting, setDeleting] = useState(false)
  const [lookups, setLookups] = useState<Record<string, LookupOption[]>>({})
  // Popup tab shown when the config puts its sections in tabs (Invoice Type).
  const firstSection = config.fields.find((f) => f.section)?.section ?? ''
  const [activeTab, setActiveTab] = useState(firstSection)
  // Print preview (Crystal listing of the VB form).
  const divCode = useAuthStore((s) => s.session?.division.divCode ?? '')
  const [preview, setPreview] = useState<{ open: boolean; loading: boolean; blobUrl: string | null; filename: string }>(
    { open: false, loading: false, blobUrl: null, filename: '' })

  const keyField = config.fields[0]
  const isEdit = modalMode === 'EDIT'
  const columns = config.columns ?? 1
  const gridFields = useMemo(() => config.fields.filter((f) => !f.hideInGrid), [config.fields])
  const rowKeyOf = useCallback((row: SetupRow) => (config.rowKey ? config.rowKey(row) : row.code), [config])
  const isLocked = (field: SetupField, index: number) =>
    field.readOnly === true || (isEdit && (index === 0 || field.lockOnEdit === true
      || (editRow !== null && field.lockOnEditIf?.(editRow) === true)))
  const isShown = (field: SetupField) => !(field.hideOnAdd && !isEdit)

  useEffect(() => { document.title = `${config.title} | Spinrise ERP` }, [config.title])

  // Fetches the list; callers that want the spinner first call setLoading(true) (see load).
  const fetchRows = useCallback(async () => {
    try {
      setRows(await provider.list())
    } catch (e) {
      notifyError(errorMessage(e, `${config.title} list could not be loaded.`))
    } finally {
      setLoading(false)
    }
  }, [provider, config.title])

  const load = useCallback(async () => {
    setLoading(true)
    await fetchRows()
  }, [fetchRows])

  // First load: `loading` already starts true; fetchRows sets state only after its await.
  // oxlint-disable-next-line react/set-state-in-effect -- fetch on mount, state set asynchronously
  useEffect(() => { void fetchRows() }, [fetchRows])

  // Dropdown lists read from the API (VB lookups), loaded once per screen.
  useEffect(() => {
    const sources = [...new Set(config.fields.flatMap((f) => (f.kind === 'lookup' ? [f.source] : [])))]
    if (sources.length === 0) return
    let cancelled = false
    Promise.all(sources.map(async (s) => [s, await fetchLookup(s, config.menu?.api)] as const))
      .then((pairs) => { if (!cancelled) setLookups(Object.fromEntries(pairs)) })
      .catch((e: unknown) => notifyError(errorMessage(e, 'Dropdown lists could not be loaded.')))
    return () => { cancelled = true }
  }, [config.fields, config.menu])

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase()
    const list = q
      ? rows.filter((r) => gridFields.some((f) => cellText(r, f).toLowerCase().includes(q)))
      : rows
    if (!sort) return list
    const field = config.fields.find((f) => f.name === sort.key)
    if (!field) return list
    const dir = sort.dir === 'asc' ? 1 : -1
    return [...list].sort((a, b) => cellText(a, field).localeCompare(cellText(b, field), undefined, { numeric: true }) * dir)
  }, [rows, search, sort, config.fields, gridFields])

  const pageItems = filtered.slice((page - 1) * pageSize, page * pageSize)
  const start = (page - 1) * pageSize

  // The popup values as they would be saved: compared on Cancel with the values it opened with.
  const openedValues = useRef('')
  const formSnapshot = useCallback(
    () => JSON.stringify(config.fields.map((f) => cleanValue(f, form.getFieldValue(f.name) as SetupValue))),
    [form, config.fields])

  const openAdd = useCallback(() => {
    form.resetFields()
    form.setFieldsValue(Object.fromEntries(config.fields.filter((f) => f.initial !== undefined).map((f) => [f.name, f.initial])))
    openedValues.current = formSnapshot()
    setEditRow(null)
    setActiveTab(firstSection)
    setModalMode('ADD')
    setModalOpen(true)
  }, [form, config.fields, firstSection, formSnapshot])

  const openEdit = (row: T) => {
    form.resetFields()
    form.setFieldsValue(Object.fromEntries(config.fields.map((f) => [f.name, formValue(f, row[f.name])])))
    openedValues.current = formSnapshot()
    setEditRow(row)
    setActiveTab(firstSection)
    setModalMode('EDIT')
    setModalOpen(true)
  }

  const closeModal = () => {
    setModalOpen(false)
    setUnsavedOpen(false)
  }

  // Cancel / X / Esc: asks first only when something was changed (Spinrise's unsaved-changes guard).
  const requestClose = () => {
    if (!modalOpen) return
    if (formSnapshot() === openedValues.current) closeModal()
    else setUnsavedOpen(true)
  }

  // One save at a time: Enter in a field submits too, and must not send the record again while
  // the first save is still running.
  const submitBusy = useRef(false)
  const submit = async () => {
    if (submitBusy.current) return
    submitBusy.current = true
    try {
      await saveRecord()
    } finally {
      submitBusy.current = false
    }
  }

  const saveRecord = async () => {
    if (!modalOpen) return   // Enter while the popup is closing
    let values: SetupFormValues
    try {
      values = await form.validateFields()
    } catch (e) {
      // With tabs, bring the first field in error into view (it may be on the other tab).
      const firstError = (e as { errorFields?: { name: (string | number)[] }[] }).errorFields?.[0]?.name?.[0]
      const section = config.fields.find((f) => f.name === firstError)?.section
      if (config.sectionsAsTabs && section) {
        setActiveTab(section)
        setTimeout(() => form.scrollToField(String(firstError), { block: 'center' }), 0)
      }
      return
    }
    const editing = isEdit && editRow !== null
    // Sent: what the user can change now. Not sent: read-only values, the IDs generated on Add,
    // and on Edit the key and the fields VB locks on Modify (the key travels in the URL).
    const fields = config.fields.filter((f, i) =>
      !f.readOnly && !(editing ? (i === 0 || f.lockOnEdit) : f.hideOnAdd))
    const payload = Object.fromEntries(fields.map((f) => [f.name, cleanValue(f, values[f.name])]))
    setSaving(true)
    try {
      if (editing) {
        await provider.update(rowKeyOf(editRow), payload)
        notifySuccess(`${config.title} "${editRow.code}" updated.`)
      } else {
        const generated = await provider.add(payload)
        const code = generated ?? String(cleanValue(keyField, values[keyField.name]))
        notifySuccess(`${config.title} "${code}" created.`)
      }
      closeModal()
      await load()
    } catch (e) {
      notifyError(errorMessage(e, `${config.title} could not be saved.`))
    } finally {
      setSaving(false)
    }
  }

  const confirmDelete = async () => {
    if (!deleteTarget) return
    setDeleting(true)
    try {
      await provider.remove(rowKeyOf(deleteTarget))
      notifySuccess(`${config.title} "${deleteTarget.code}" deleted.`)
      setDeleteTarget(null)
      await load()
    } catch (e) {
      notifyError(errorMessage(e, `${config.title} could not be deleted.`))
      setDeleteTarget(null)
    } finally {
      setDeleting(false)
    }
  }

  const exportExcel = async () => {
    setExporting(true)
    try {
      const blob = await provider.exportExcel(filtered.map(rowKeyOf))
      const url = URL.createObjectURL(blob)
      const link = document.createElement('a')
      link.href = url
      link.download = `${config.exportName}.xlsx`
      link.click()
      URL.revokeObjectURL(url)
    } catch (e) {
      notifyError(errorMessage(e, `${config.title} could not be exported.`))
    } finally {
      setExporting(false)
    }
  }

  // Print: the VB form's Crystal listing for the logged-in division, shown in the report preview
  // (VB: clsCrystal.CrystalPrint of the form's designer, ParameterFields(0) = "@Divcode;" & divcode).
  const print = async () => {
    if (!config.print) return
    setPreview({ open: true, loading: true, blobUrl: null, filename: '' })
    try {
      const { blobUrl } = await renderCrystalReport({
        reportPath: config.print.reportPath,
        parameters: { [config.print.divisionParam]: divCode },
      })
      setPreview({ open: true, loading: false, blobUrl, filename: `${config.exportName}.pdf` })
    } catch (e) {
      setPreview({ open: false, loading: false, blobUrl: null, filename: '' })
      notifyError(await crystalErrorMessage(e, `${config.title} list could not be printed.`))
    }
  }

  const closePreview = () => {
    if (preview.blobUrl) URL.revokeObjectURL(preview.blobUrl)
    setPreview({ open: false, loading: false, blobUrl: null, filename: '' })
  }

  const exit = useCallback(() => navigate(EXIT_ROUTE), [navigate])

  // Ctrl+A Add (outside an input), Ctrl+Q Exit — the Spinrise Setup-screen shortcuts. With the popup
  // open, Ctrl+A does nothing and Ctrl+Q works as Cancel, so typed values are not lost.
  const shortcuts = useRef({ openAdd, exit, popupOpen: modalOpen, cancel: requestClose })
  useEffect(() => { shortcuts.current = { openAdd, exit, popupOpen: modalOpen, cancel: requestClose } })
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!e.ctrlKey || e.altKey || e.metaKey) return
      const tag = (e.target as HTMLElement | null)?.tagName?.toLowerCase()
      const inField = tag === 'input' || tag === 'textarea'
      const key = e.key.toLowerCase()
      const { openAdd: add, exit: leave, popupOpen, cancel } = shortcuts.current
      if (key === 'a' && !inField) { e.preventDefault(); if (!popupOpen) add() }
      if (key === 'q') { e.preventDefault(); if (popupOpen) cancel(); else leave() }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  const toggleSort = (key: string) => {
    setSort((s) => (!s || s.key !== key ? { key, dir: 'asc' } : s.dir === 'asc' ? { key, dir: 'desc' } : null))
  }

  // Lookup options; on Edit a value that is no longer listed (e.g. an old customer) is still shown.
  const lookupOptions = (field: SetupField & { kind: 'lookup' }) => {
    const list = lookups[field.source] ?? []
    const options = list.map((o) => ({ value: o.code, label: `${o.code} - ${o.name}` }))
    const current = editRow ? rawText(editRow, field.name) : ''
    if (current && !list.some((o) => o.code === current)) {
      // gridText may already read "<id> - <name>"; don't repeat the ID.
      const name = field.gridText && editRow ? field.gridText(editRow) : ''
      const label = !name || name === current ? current : name.startsWith(`${current} - `) ? name : `${current} - ${name}`
      options.unshift({ value: current, label })
    }
    return options
  }

  // A lookup with `fills` copies values of the chosen option into other fields (e.g. GST % from the GST ID).
  const onLookupChange = (field: SetupField & { kind: 'lookup' }, value: unknown) => {
    if (!field.fills) return
    const option = (lookups[field.source] ?? []).find((o) => o.code === value)
    form.setFieldsValue(Object.fromEntries(
      Object.entries(field.fills).map(([target, prop]) => [target, (option?.[prop] as SetupValue) ?? null])))
  }

  const renderControl = (field: SetupField, index: number) => {
    const disabled = isLocked(field, index)
    switch (field.kind) {
      case 'number':
        return <InputNumber placeholder={disabled ? undefined : `Enter ${field.label}`} style={{ width: '100%' }} min={field.min}
          max={field.max} precision={field.precision} controls={false} disabled={disabled} />
      case 'choice':
        return <Select placeholder="Select…" options={field.options} disabled={disabled} />
      case 'lookup':
        return <Select showSearch allowClear={!field.required} optionFilterProp="label" placeholder={`Select ${field.label}…`}
          disabled={disabled} options={lookupOptions(field)} onChange={(v) => onLookupChange(field, v)} />
      case 'date':
        return <DatePicker format={DATE_FORMAT} style={{ width: '100%' }} disabled={disabled} allowClear={!field.required} />
      case 'flag':
        return <Checkbox className="spr-status-checkbox" disabled={disabled}>{field.label}</Checkbox>
      default:
        return field.rows
          ? <Input.TextArea placeholder={`Enter ${field.label}`} maxLength={field.maxLength} rows={field.rows} disabled={disabled} />
          : <Input placeholder={disabled ? undefined : `Enter ${field.label}`} maxLength={field.maxLength} disabled={disabled}
              onPressEnter={() => void submit()} />
    }
  }

  // One popup field (label, rules, control) in its grid column.
  const renderItem = (f: SetupField, i: number) => (
    <Col key={f.name} span={f.span ?? 24 / columns}>
      <Form.Item
        label={f.kind === 'flag' ? ' ' : f.label}
        name={f.name}
        // A locked value cannot be changed here, so it is not checked again.
        rules={isLocked(f, i) ? [] : rulesFor(f, isEdit ? editRow : null, lookups)}
        dependencies={f.dependencies}
        valuePropName={f.kind === 'flag' ? 'checked' : 'value'}
        normalize={f.kind === 'text' && f.upper ? (v: unknown) => (typeof v === 'string' ? v.toUpperCase() : v) : undefined}
      >
        {renderControl(f, i)}
      </Form.Item>
    </Col>
  )

  // Popup fields: grouped by section — headings one below another, or tabs (sectionsAsTabs).
  const popupFields = config.fields.map((f, i) => ({ f, i })).filter(({ f }) => isShown(f))

  return (
    <div className="ssp-page">
      <PRDocBand
        breadcrumb={[config.menu?.label ?? 'Setup', config.title]}
        mode={modalOpen ? modalMode ?? undefined : undefined}
        trailing={<RecordCountLabel total={rows.length} filtered={filtered.length} />}
      />

      {/* Toolbar */}
      <div className="ssp-toolbar">
        <TbBtn icon={<PlusOutlined />} label="Add" onClick={openAdd} title={`Add ${config.title} (Ctrl+A)`} />
        <TbBtn icon={<ReloadOutlined />} label="Refresh" onClick={() => void load()} disabled={loading} title="Refresh" />
        <TbBtn icon={<FileExcelOutlined />} label="Excel" onClick={() => void exportExcel()}
          disabled={exporting || filtered.length === 0} title="Export to Excel" />
        {config.print && (
          <TbBtn icon={<PrinterOutlined />} label="Print" onClick={() => void print()}
            disabled={preview.loading} title={`Print ${config.title} list`} />
        )}
        <TbSep />
        <TbBtn icon={<LogoutOutlined />} label="Exit" onClick={exit} title="Exit (Ctrl+Q)" />
      </div>

      {/* Search */}
      <div className="ssp-search-row">
        <Input
          prefix={<SearchOutlined style={{ color: '#888' }} />}
          placeholder={config.searchPlaceholder}
          value={search}
          onChange={(e) => { setSearch(e.target.value); setPage(1) }}
          allowClear
          style={{ width: 320, maxWidth: '50vw' }}
        />
      </div>

      {/* Table */}
      <div className="ssp-table-area">
        <div className="ssp-table-scroll">
          {loading ? (
            <div className="ssp-loading"><Spin /></div>
          ) : (
            <table className="ssp-table">
              <thead>
                <tr>
                  <th style={erpTh({ width: 56, textAlign: 'center' })}>#</th>
                  {gridFields.map((f, fi) => {
                    const active = sort?.key === f.name
                    return (
                      <th key={f.name}
                        style={erpTh({ width: f.gridWidth, textAlign: alignOf(f, fi), cursor: 'pointer', userSelect: 'none' })}
                        onClick={() => toggleSort(f.name)}
                        aria-sort={active ? (sort.dir === 'asc' ? 'ascending' : 'descending') : 'none'}>
                        <span className="ssp-th-label">
                          {f.label}
                          <span className="ssp-sort">
                            <CaretUpOutlined className={active && sort.dir === 'asc' ? 'on' : ''} />
                            <CaretDownOutlined className={active && sort.dir === 'desc' ? 'on' : ''} />
                          </span>
                        </span>
                      </th>
                    )
                  })}
                  <th style={erpTh({ width: 100, textAlign: 'center' })}>Action</th>
                </tr>
              </thead>
              <tbody>
                {pageItems.length === 0 ? (
                  <tr>
                    <td colSpan={gridFields.length + 2} style={erpTd({ textAlign: 'center', color: '#888', padding: '24px 8px' })}>
                      {search ? `No ${config.pluralTitle} match "${search}".` : `No ${config.pluralTitle} found.`}
                    </td>
                  </tr>
                ) : (
                  pageItems.map((row, idx) => (
                    <tr key={rowKeyOf(row)} className="ssp-row" style={{ background: erpRowBg(start + idx) }}>
                      <td style={erpTd({ textAlign: 'center', color: '#888' })}>{start + idx + 1}</td>
                      {gridFields.map((f, fi) => (
                        <td key={f.name} style={erpTd(fi === 0
                          ? { fontWeight: 600, textAlign: 'center' }
                          : { textAlign: alignOf(f, fi) })}>
                          {cellText(row, f)}
                        </td>
                      ))}
                      <td style={erpTd({ textAlign: 'center' })}>
                        <Space size={4}>
                          <Button type="text" size="small" icon={<EditOutlined />} title="Edit"
                            aria-label={`Edit ${row.code}`} onClick={() => openEdit(row)} />
                          <Button type="text" size="small" danger icon={<DeleteOutlined />} title="Delete"
                            aria-label={`Delete ${row.code}`} onClick={() => setDeleteTarget(row)} />
                        </Space>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          )}
        </div>

        <div className="ssp-pagination">
          <Pagination
            current={page}
            pageSize={pageSize}
            total={filtered.length}
            showSizeChanger
            pageSizeOptions={PAGE_SIZE_OPTIONS}
            showTotal={(t) => `${t} record${t !== 1 ? 's' : ''}`}
            onChange={(p, ps) => { setPage(p); setPageSize(ps) }}
          />
        </div>
      </div>

      <Modal
        title={isEdit ? `Edit ${config.title}` : `Add ${config.title}`}
        open={modalOpen}
        onCancel={requestClose}
        width={`min(95vw, ${config.modalWidth ?? 420}px)`}
        // The form stays mounted (forceRender) so openAdd / openEdit can set its values before
        // it shows; focus goes to the first editable field each time it opens.
        forceRender
        mask={{ closable: false }}
        styles={{ body: { maxHeight: 'calc(100vh - 220px)', overflowY: 'auto', overflowX: 'hidden' } }}
        afterOpenChange={(open) => {
          if (!open) return
          const first = config.fields.find((f, i) => isShown(f) && !isLocked(f, i) && f.kind !== 'flag')
          if (first) form.focusField(first.name)
        }}
        footer={[
          <Button key="cancel" onClick={requestClose} disabled={saving}>Cancel</Button>,
          <Button key="submit" type="primary" loading={saving} onClick={() => void submit()}>
            {isEdit ? 'Update' : 'Save'}
          </Button>,
        ]}
      >
        <Form form={form} layout="vertical">
          {config.sectionsAsTabs ? (
            // One tab per section (Add and Edit). Every tab is rendered up front (forceRender) so
            // Save validates and sends the fields of the tab that is not showing too.
            <Tabs
              className="ssp-tabs"
              activeKey={activeTab}
              onChange={setActiveTab}
              items={[...new Set(popupFields.map(({ f }) => f.section ?? ''))].map((section) => ({
                key: section,
                label: section,
                forceRender: true,
                children: (
                  <Row gutter={16}>
                    {popupFields.filter(({ f }) => (f.section ?? '') === section).map(({ f, i }) => renderItem(f, i))}
                  </Row>
                ),
              }))}
            />
          ) : (
            <Row gutter={16}>
              {popupFields.map(({ f, i }, n) => {
                const heading = f.section && f.section !== popupFields[n - 1]?.f.section ? f.section : null
                return (
                  <Fragment key={f.name}>
                    {heading && <Col span={24}><div className="ssp-section">{heading}</div></Col>}
                    {renderItem(f, i)}
                  </Fragment>
                )
              })}
            </Row>
          )}
        </Form>
      </Modal>

      <ConfirmDeleteDialog
        open={!!deleteTarget}
        itemLabel={deleteTarget ? `${config.title} "${deleteTarget.code}"` : ''}
        deleting={deleting}
        onConfirm={() => void confirmDelete()}
        onCancel={() => setDeleteTarget(null)}
      />

      <UnsavedChangesModal open={unsavedOpen} onStay={() => setUnsavedOpen(false)} onLeave={closeModal} />

      {config.print && (
        <ReportPreviewModal
          open={preview.open}
          blobUrl={preview.blobUrl}
          filename={preview.filename}
          loading={preview.loading}
          onClose={closePreview}
          title={`${config.title} List`}
        />
      )}
    </div>
  )
}
