import type { ReactNode } from 'react'
import { Select, Spin, Tag } from 'antd'
import {
  BarChartOutlined,
  CalendarOutlined,
  FilePdfOutlined,
  FunnelPlotOutlined,
  LoadingOutlined,
} from '@ant-design/icons'
import { REPORT_CONFIGS, type ScrapReportConfig } from '../configs/reportConfigs'

// The cards of the Reports screen — same look as Spinrise PO's features/reports/components
// (ReportModuleSelector, DynamicFilterRenderer's FilterCard / FieldLabel, SummaryBar, ReportPreview).

const CARD = '#fff'
const BORDER = '#E2E8F0'

// ── Filter card (icon + uppercase title header) and field label ─────────────
export function FilterCard({ icon, title, children }: { icon: ReactNode; title: string; children: ReactNode }) {
  return (
    <div style={{ background: CARD, border: `1px solid ${BORDER}`, borderRadius: 8 }}>
      <div style={{
        padding: '8px 14px', borderBottom: '1px solid #EDF2F7', display: 'flex', alignItems: 'center', gap: 7,
        background: '#FAFBFD', borderRadius: '8px 8px 0 0',
      }}>
        <span style={{ fontSize: 12, color: '#185FA5', display: 'flex' }}>{icon}</span>
        <span style={{ fontSize: 10, fontWeight: 700, color: '#4A5568', textTransform: 'uppercase', letterSpacing: '0.08em' }}>
          {title}
        </span>
      </div>
      <div style={{ padding: '12px 14px' }}>{children}</div>
    </div>
  )
}

export function FieldLabel({ label, required }: { label: string; required?: boolean }) {
  return (
    <label style={{ display: 'block', fontSize: 11, fontWeight: 600, color: '#4A5568', marginBottom: 4 }}>
      {label}{required && <span style={{ color: '#C53030', marginLeft: 2 }}>*</span>}
    </label>
  )
}

// ── Report Module dropdown ──────────────────────────────────────────────────
export function ReportModuleSelector({ selectedId, onChange }: { selectedId: string | null; onChange: (id: string | null) => void }) {
  return (
    <div style={{ padding: 14, background: CARD, border: `1px solid ${BORDER}`, borderRadius: 8 }}>
      <label style={{
        display: 'block', fontSize: 11, fontWeight: 600, color: '#4A5568', marginBottom: 8,
        textTransform: 'uppercase', letterSpacing: '0.07em',
      }}>
        Report Module
      </label>
      <Select
        size="small"
        placeholder="Choose a report to begin…"
        listHeight={320}   // the whole Reports list without scrolling
        value={selectedId ?? undefined}
        onChange={(v) => onChange(v ?? null)}
        allowClear
        onClear={() => onChange(null)}
        style={{ width: '100%' }}
        options={REPORT_CONFIGS.map((r) => ({ label: r.title, value: r.id }))}
        showSearch
        optionFilterProp="label"
        notFoundContent={<span style={{ fontSize: 11, color: '#A0AEC0' }}>No reports found</span>}
      />
    </div>
  )
}

// ── Summary bar (4 KPI cards) ───────────────────────────────────────────────
function KpiCard({ icon, label, value, accent }: { icon: ReactNode; label: string; value: string; accent: string }) {
  return (
    <div style={{
      flex: 1, minWidth: 0, background: CARD, border: `1px solid ${BORDER}`, borderRadius: 8,
      padding: '10px 12px', display: 'flex', alignItems: 'center', gap: 10,
    }}>
      <div style={{
        width: 34, height: 34, borderRadius: 8, flexShrink: 0, background: `${accent}1A`,
        display: 'flex', alignItems: 'center', justifyContent: 'center', color: accent, fontSize: 16,
      }}>
        {icon}
      </div>
      <div style={{ minWidth: 0 }}>
        <div style={{ fontSize: 10, fontWeight: 700, color: '#A0AEC0', textTransform: 'uppercase', letterSpacing: '0.07em', marginBottom: 2 }}>
          {label}
        </div>
        <div style={{ fontSize: 12, fontWeight: 700, color: '#1A202C', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }} title={value}>
          {value}
        </div>
      </div>
    </div>
  )
}

export function SummaryBar({ config, reportType, dateRange, filters }: {
  config: ScrapReportConfig; reportType: string; dateRange: string; filters: string
}) {
  return (
    <div style={{ display: 'flex', gap: 10 }}>
      <KpiCard icon={<CalendarOutlined />} label="Date Range" value={dateRange} accent="#185FA5" />
      <KpiCard icon={<BarChartOutlined />} label="Report Type" value={reportType} accent="#6B46C1" />
      <KpiCard icon={<FunnelPlotOutlined />} label="Filters" value={filters} accent="#B7791F" />
      <KpiCard icon={<FilePdfOutlined />} label="Output" value={config.output === 'excel' ? 'Screen · Excel' : `PDF · A4 ${config.orientation}`} accent="#C53030" />
    </div>
  )
}

// ── Report preview card ("Ready to Generate" / "Generating Report") ────────
const pdfTile = (glow: string, child: ReactNode) => (
  <div style={{
    width: 72, height: 72, borderRadius: 16, background: 'linear-gradient(135deg, #C53030 0%, #E53E3E 100%)',
    display: 'flex', alignItems: 'center', justifyContent: 'center', boxShadow: `0 4px 20px ${glow}`,
  }}>
    {child}
  </div>
)

export function ReportPreviewCard({ config, reportType, dateRange, generating }: {
  config: ScrapReportConfig; reportType: string; dateRange: string; generating: boolean
}) {
  return (
    <div style={{
      flex: 1, background: CARD, border: `1px solid ${BORDER}`, borderRadius: 10, overflow: 'hidden',
      display: 'flex', flexDirection: 'column',
    }}>
      <div style={{
        padding: '9px 16px', borderBottom: `1px solid ${BORDER}`, display: 'flex', alignItems: 'center', gap: 8,
        background: '#FAFBFD', flexShrink: 0,
      }}>
        <BarChartOutlined style={{ color: '#185FA5', fontSize: 13 }} />
        <span style={{ fontSize: 12, fontWeight: 600, color: '#2D3748' }}>Report Preview</span>
        <div style={{ flex: 1 }} />
        <Tag color="purple" style={{ fontSize: 10, margin: 0, lineHeight: '18px' }}>{reportType}</Tag>
        <Tag color="default" style={{ fontSize: 10, margin: 0, lineHeight: '18px' }}>{dateRange}</Tag>
      </div>

      <div style={{ flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', padding: 40 }}>
        {generating ? (
          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 18 }}>
            {pdfTile('rgba(197,48,48,0.3)', <Spin indicator={<LoadingOutlined style={{ fontSize: 32, color: '#fff' }} />} size="large" />)}
            <div style={{ textAlign: 'center' }}>
              <div style={{ fontSize: 15, fontWeight: 700, color: '#1A202C', marginBottom: 6 }}>Generating Report</div>
              <div style={{ fontSize: 12, color: '#718096', lineHeight: 1.8 }}>
                Building your {config.title} report from the database.
                <br />
                The preview will open automatically when ready.
              </div>
            </div>
          </div>
        ) : (
          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 16, maxWidth: 440, textAlign: 'center' }}>
            {pdfTile('rgba(197,48,48,0.2)', <FilePdfOutlined style={{ fontSize: 34, color: '#fff' }} />)}
            <div>
              <div style={{ fontSize: 16, fontWeight: 700, color: '#1A202C', marginBottom: 8 }}>Ready to Generate</div>
              <div style={{ fontSize: 12, color: '#718096', lineHeight: 1.9 }}>{config.hint}</div>
            </div>
            <div style={{ width: 48, height: 2, background: BORDER, borderRadius: 1 }} />
            <div style={{
              display: 'flex', alignItems: 'center', gap: 8, padding: '8px 16px', background: '#FFF5F5',
              border: '1px solid #FED7D7', borderRadius: 8,
            }}>
              <FilePdfOutlined style={{ color: '#C53030', fontSize: 13 }} />
              <span style={{ fontSize: 11, color: '#C53030', fontWeight: 600 }}>
                {config.output === 'excel' ? `${config.title} (.xlsx) · on screen` : `${config.title} (.pdf) · A4 · ${config.orientation}`}
              </span>
            </div>
            <div style={{ fontSize: 11, color: '#A0AEC0', marginTop: -4 }}>
              Press{' '}
              <kbd style={{
                display: 'inline-block', padding: '1px 5px', background: '#EDF2F7', border: '1px solid #CBD5E0',
                borderRadius: 4, fontFamily: 'monospace', fontSize: 10, color: '#4A5568',
              }}>
                Alt+R
              </kbd>
              {' '}to generate instantly
            </div>
          </div>
        )}
      </div>
    </div>
  )
}
