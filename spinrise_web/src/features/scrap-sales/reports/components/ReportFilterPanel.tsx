import { Checkbox, Col, DatePicker, Radio, Row, Segmented, Select } from 'antd'
import {
  CalendarOutlined,
  FileTextOutlined,
  FilterOutlined,
  PrinterOutlined,
  TagsOutlined,
  TeamOutlined,
} from '@ant-design/icons'
import dayjs, { type Dayjs } from 'dayjs'
import type { ReportInvoice, ReportOption } from '../api/reportsApi'
import type { ScrapReportConfig } from '../configs/reportConfigs'
import { selectedTab, type ReportPeriodBounds, type ScrapReportFilter } from '../configs/reportRequest'
import { FieldLabel, FilterCard } from './ReportCards'

// Filter cards of the selected report (Invoice, Print Type, Period / Date, Invoice Type & Party,
// Scrap Type), as the existing ERP 7.4 report screens asked for them.

export interface ReportLookups {
  invoiceTypes: ReportOption[]
  invoices: ReportInvoice[]
  printTypes: string[]
  parties: ReportOption[]
  scrapTypes: ReportOption[]
}

interface Props {
  config: ScrapReportConfig
  filter: ScrapReportFilter
  lookups: ReportLookups
  loading: Partial<Record<keyof ReportLookups, boolean>>
  bounds: ReportPeriodBounds
  onChange: (patch: Partial<ScrapReportFilter>) => void
}

const DATE_FORMAT = 'DD-MM-YYYY'
const ISO = 'YYYY-MM-DD'
const toDay = (v: string) => (v ? dayjs(v) : null)
const fromDay = (d: Dayjs | null) => (d ? d.format(ISO) : '')

const codeName = (o: ReportOption) => ({ value: o.code, label: o.name ? `${o.code} — ${o.name}` : o.code })

export function ReportFilterPanel({ config, filter, lookups, loading, bounds, onChange }: Props) {
  const { filters } = config

  // VB: dates limited to the financial year start .. processing date.
  const disabledDate = (d: Dayjs) =>
    d.isBefore(dayjs(bounds.yearFrom), 'day') || d.isAfter(dayjs(bounds.processingDate), 'day')

  const invoiceOptions = lookups.invoices.map((i) => ({
    value: i.invNo,
    label: `${i.printedNo || i.invNo} · ${i.invNo} · ${dayjs(i.invDate).format('DD-MM-YY')} · ${i.partyName ?? ''}${i.cancelled ? ' (Cancelled)' : ''}`,
  }))
  const invoiceTypeOptions = lookups.invoiceTypes.map(codeName)
  const selectProps = { size: 'middle' as const, style: { width: '100%' }, showSearch: true, optionFilterProp: 'label' }

  return (
    <>
      {config.tabs && (
        <FilterCard icon={<FilterOutlined />} title="Report Configuration">
          <div style={{ borderBottom: '1px solid #EDF2F7', background: '#FAFBFD' }}>
            <Segmented
              block
              value={selectedTab(config, filter)?.id}
              onChange={(v) => onChange({ tab: String(v) })}
              options={config.tabs.map((t) => ({ label: t.label, value: t.id }))}
              style={{ fontSize: 12, fontWeight: 500 }}
            />
          </div>
          <div style={{ fontSize: 11, color: '#718096', lineHeight: 1.7, padding: '8px 0' }}>{config.hint}</div>
        </FilterCard>
      )}

      {filters.invoice && (
        <FilterCard icon={<FileTextOutlined />} title="Invoice">
          <Row gutter={[12, 10]}>
            <Col span={24}>
              <FieldLabel label="Invoice Type" required />
              <Select
                {...selectProps}
                placeholder="Select Invoice Type…"
                loading={loading.invoiceTypes}
                value={filter.invType ?? undefined}
                options={invoiceTypeOptions}
                onChange={(v: string) => onChange({ invType: v, invNo: null, fromInvNo: null, toInvNo: null })}
                notFoundContent="No invoices in this financial year"
              />
            </Col>
            {filters.invoice === 'single' ? (
              <Col span={24}>
                <FieldLabel label="Invoice No" required />
                <Select
                  {...selectProps}
                  placeholder={filter.invType ? 'Select Invoice No…' : 'Select the Invoice Type first'}
                  disabled={!filter.invType}
                  loading={loading.invoices}
                  value={filter.invNo ?? undefined}
                  options={invoiceOptions}
                  onChange={(v: string) => onChange({ invNo: v })}
                />
              </Col>
            ) : (
              <>
                <Col span={12}>
                  <FieldLabel label="From Invoice No" required />
                  <Select
                    {...selectProps}
                    placeholder="From…"
                    disabled={!filter.invType}
                    loading={loading.invoices}
                    value={filter.fromInvNo ?? undefined}
                    options={invoiceOptions}
                    onChange={(v: string) => onChange({ fromInvNo: v, toInvNo: filter.toInvNo && filter.toInvNo >= v ? filter.toInvNo : v })}
                  />
                </Col>
                <Col span={12}>
                  <FieldLabel label="To Invoice No" required />
                  <Select
                    {...selectProps}
                    placeholder="To…"
                    disabled={!filter.invType}
                    loading={loading.invoices}
                    value={filter.toInvNo ?? undefined}
                    options={invoiceOptions}
                    onChange={(v: string) => onChange({ toInvNo: v })}
                  />
                </Col>
              </>
            )}
          </Row>
        </FilterCard>
      )}

      {filters.printTypes && (
        <FilterCard icon={<PrinterOutlined />} title="Print Type">
          <FieldLabel label={filters.printTypes === 'multi' ? 'Print Copies' : 'Print Copy'} required />
          {filters.printTypes === 'multi' ? (
            <Checkbox.Group
              style={{ display: 'flex', flexDirection: 'column', gap: 6 }}
              value={filter.printTypes}
              onChange={(v) => onChange({ printTypes: lookups.printTypes.filter((p) => (v as string[]).includes(p)) })}
              options={lookups.printTypes.map((p) => ({ label: p, value: p }))}
            />
          ) : (
            <Radio.Group
              style={{ display: 'flex', flexDirection: 'column', gap: 6 }}
              value={filter.printTypes[0]}
              onChange={(e) => onChange({ printTypes: [e.target.value as string] })}
              options={lookups.printTypes.map((p) => ({ label: p, value: p }))}
            />
          )}
          {!loading.printTypes && lookups.printTypes.length === 0 && (
            <div style={{ fontSize: 11, color: '#A0AEC0' }}>No print types set up for this division.</div>
          )}
        </FilterCard>
      )}

      {(filters.period || filters.asOnDate) && (
        <FilterCard icon={<CalendarOutlined />} title={filters.asOnDate ? 'As on Date' : 'Period'}>
          {filters.asOnDate ? (
            <Row gutter={12}>
              <Col span={12}>
                <FieldLabel label="Date" required />
                <DatePicker
                  format={DATE_FORMAT} style={{ width: '100%' }} allowClear={false} disabledDate={disabledDate}
                  value={toDay(filter.asOnDate)} onChange={(d) => onChange({ asOnDate: fromDay(d) })}
                />
              </Col>
            </Row>
          ) : (
            <Row gutter={12}>
              <Col span={12}>
                <FieldLabel label="From Date" required />
                <DatePicker
                  format={DATE_FORMAT} style={{ width: '100%' }} allowClear={false} disabledDate={disabledDate}
                  value={toDay(filter.fromDate)} onChange={(d) => onChange({ fromDate: fromDay(d) })}
                />
              </Col>
              <Col span={12}>
                <FieldLabel label="To Date" required />
                <DatePicker
                  format={DATE_FORMAT} style={{ width: '100%' }} allowClear={false} disabledDate={disabledDate}
                  value={toDay(filter.toDate)} onChange={(d) => onChange({ toDate: fromDay(d) })}
                />
              </Col>
            </Row>
          )}
        </FilterCard>
      )}

      {filters.dayBook && (
        <>
          <FilterCard icon={<FilterOutlined />} title="Invoice Type & Status">
            <Row gutter={[12, 10]}>
              <Col span={24}>
                <FieldLabel label="Invoice Type" required />
                <Select
                  {...selectProps}
                  loading={loading.invoiceTypes}
                  value={filter.dayBookInvType}
                  options={[{ value: 'ALL', label: 'All' }, ...invoiceTypeOptions]}
                  onChange={(v: string) => onChange({ dayBookInvType: v })}
                />
              </Col>
              <Col span={24}>
                <FieldLabel label="Invoices" />
                <Radio.Group
                  value={filter.status}
                  onChange={(e) => onChange({ status: e.target.value })}
                  options={[
                    { value: 'A', label: 'All' },
                    { value: 'N', label: 'Active Invoice' },
                    { value: 'Y', label: 'Cancelled Invoice' },
                  ]}
                />
              </Col>
            </Row>
          </FilterCard>
          <FilterCard icon={<TeamOutlined />} title="Party">
            <RangeSelects
              fromLabel="From Party" toLabel="To Party"
              options={lookups.parties.map(codeName)} loading={loading.parties}
              from={filter.fromParty} to={filter.toParty}
              onChange={(fromParty, toParty) => onChange({ fromParty, toParty })}
              empty="No parties invoiced in this financial year"
            />
          </FilterCard>
        </>
      )}

      {filters.status && (
        <FilterCard icon={<FilterOutlined />} title="Invoice Status">
          <FieldLabel label="Invoices" />
          <Radio.Group
            value={filter.status}
            onChange={(e) => onChange({ status: e.target.value })}
            options={[
              { value: 'A', label: 'All' },
              { value: 'N', label: 'Active Invoice' },
              { value: 'Y', label: 'Cancelled Invoice' },
            ]}
          />
        </FilterCard>
      )}

      {filters.scrapTypes && (
        <FilterCard icon={<TagsOutlined />} title="Scrap Type">
          <RangeSelects
            fromLabel="From Scrap Type" toLabel="To Scrap Type"
            options={lookups.scrapTypes.map(codeName)} loading={loading.scrapTypes}
            from={filter.fromScrap} to={filter.toScrap}
            onChange={(fromScrap, toScrap) => onChange({ fromScrap, toScrap })}
          />
        </FilterCard>
      )}
    </>
  )
}

// From / To pair over one ordered list: picking a From after the current To moves To along.
function RangeSelects({ fromLabel, toLabel, options, loading, from, to, onChange, empty }: {
  fromLabel: string
  toLabel: string
  options: { value: string; label: string }[]
  loading?: boolean
  from: string | null
  to: string | null
  onChange: (from: string | null, to: string | null) => void
  empty?: string
}) {
  const common = { style: { width: '100%' }, showSearch: true, optionFilterProp: 'label', loading, options, notFoundContent: empty }
  return (
    <Row gutter={12}>
      <Col span={12}>
        <FieldLabel label={fromLabel} required />
        <Select {...common} placeholder="From…" value={from ?? undefined}
          onChange={(v: string) => onChange(v, to && to >= v ? to : v)} />
      </Col>
      <Col span={12}>
        <FieldLabel label={toLabel} required />
        <Select {...common} placeholder="To…" value={to ?? undefined}
          onChange={(v: string) => onChange(from, v)} />
      </Col>
    </Row>
  )
}
