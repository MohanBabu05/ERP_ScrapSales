import type { CSSProperties, ReactElement, ReactNode } from 'react'
import {
  CheckOutlined,
  CloseOutlined,
  DeleteOutlined,
  EditOutlined,
  FileExcelOutlined,
  FilePdfOutlined,
  FileSearchOutlined,
  LogoutOutlined,
  PlusOutlined,
  PrinterOutlined,
  ReloadOutlined,
  RightOutlined,
  SaveOutlined,
  SearchOutlined,
} from '@ant-design/icons'

// Same screen chrome as Spinrise's Purchase Order screens (shared/components/toolbar/Toolbar.tsx,
// legacy skin): the dark document band (breadcrumb + mode chip + record count) and toolbar
// buttons coloured by ACTION — Add blue, Modify amber, Save green, Delete red, Refresh/Find
// cyan, Print purple, Excel green, Exit slate (CR-DAS-08), picked from the button's icon.

const GRADIENT = {
  add:     'linear-gradient(180deg, #5B8DEF 0%, #4676D7 100%)',
  modify:  'linear-gradient(180deg, #E7A74E 0%, #D98A2B 100%)',
  save:    'linear-gradient(180deg, #4DBB8A 0%, #2F9B70 100%)',
  delete:  'linear-gradient(180deg, #E56A6A 0%, #CC4B4B 100%)',
  find:    'linear-gradient(180deg, #36B7C9 0%, #238EA8 100%)',
  print:   'linear-gradient(180deg, #9B7BDB 0%, #7C59C8 100%)',
  excel:   'linear-gradient(180deg, #79B84C 0%, #5D9835 100%)',
  exit:    'linear-gradient(180deg, #66758D 0%, #475569 100%)',
  default: 'linear-gradient(180deg, #FFFFFF 0%, #F4F7FA 100%)',
}

interface BtnStyle { bg: string; ink: string; border: string; shadow: string }

const STYLE: Record<string, BtnStyle> = {
  add:     { bg: GRADIENT.add,     ink: '#FFFFFF', border: '#3F6FD0', shadow: '0 2px 6px rgba(70,118,215,0.18)' },
  modify:  { bg: GRADIENT.modify,  ink: '#FFFFFF', border: '#D98A2B', shadow: '0 2px 6px rgba(217,138,43,0.18)' },
  save:    { bg: GRADIENT.save,    ink: '#FFFFFF', border: '#2F9B70', shadow: '0 2px 6px rgba(47,155,112,0.18)' },
  delete:  { bg: GRADIENT.delete,  ink: '#FFFFFF', border: '#B53C3C', shadow: '0 2px 6px rgba(181,60,60,0.22)' },
  find:    { bg: GRADIENT.find,    ink: '#FFFFFF', border: '#0891B2', shadow: '0 3px 8px rgba(8,145,178,0.25)' },
  print:   { bg: GRADIENT.print,   ink: '#FFFFFF', border: '#7E22CE', shadow: '0 3px 8px rgba(126,34,206,0.25)' },
  excel:   { bg: GRADIENT.excel,   ink: '#FFFFFF', border: '#65A30D', shadow: '0 3px 8px rgba(101,163,13,0.25)' },
  exit:    { bg: GRADIENT.exit,    ink: '#FFFFFF', border: '#334155', shadow: '0 3px 8px rgba(51,65,85,0.25)' },
  default: { bg: GRADIENT.default, ink: '#334155', border: '#D7DEE7', shadow: '0 1px 3px rgba(15,23,42,0.05)' },
}

const ICON_STYLE = new Map<unknown, BtnStyle>([
  [PlusOutlined, STYLE.add],
  [EditOutlined, STYLE.modify],
  [SaveOutlined, STYLE.save],
  [CheckOutlined, STYLE.save],
  [DeleteOutlined, STYLE.delete],
  [SearchOutlined, STYLE.find],
  [FileSearchOutlined, STYLE.find],
  [ReloadOutlined, STYLE.find],
  [PrinterOutlined, STYLE.print],
  [FileExcelOutlined, STYLE.excel],
  [FilePdfOutlined, STYLE.excel],
  [LogoutOutlined, STYLE.exit],
  [CloseOutlined, STYLE.default],
])

interface TbBtnProps {
  icon:      ReactElement
  label?:    string
  onClick?:  () => void
  disabled?: boolean
  title?:    string
}

export function TbBtn({ icon, label, onClick, disabled = false, title }: TbBtnProps) {
  const v = ICON_STYLE.get((icon as { type?: unknown }).type) ?? STYLE.default
  const style: CSSProperties = {
    display: 'inline-flex', alignItems: 'center', gap: 6,
    padding: '7px 12px', border: `1px solid ${v.border}`, borderRadius: 7,
    background: v.bg, color: v.ink, boxShadow: v.shadow,
    fontSize: 12.5, fontWeight: 600, fontFamily: 'inherit', whiteSpace: 'nowrap',
    cursor: disabled ? 'not-allowed' : 'pointer', opacity: disabled ? 0.4 : 1,
    transition: 'filter 0.15s ease, transform 0.12s ease',
  }
  return (
    <button type="button" className="spr-tb-btn" style={style} onClick={onClick} disabled={disabled}
      title={title} aria-label={label ? undefined : title}>
      {icon}
      {label && <span>{label}</span>}
    </button>
  )
}

export function TbSep() {
  return <span style={{ width: 1, height: 22, margin: '0 6px', background: '#E2E2E2', flexShrink: 0 }} />
}

export type FormMode = 'ADD' | 'EDIT'

const MODE_STYLE: Record<FormMode, CSSProperties> = {
  ADD:  { background: '#FFFFFF', color: '#2F7D32' },
  EDIT: { background: '#FFFFFF', color: 'rgb(231, 167, 78)' },
}

/** "Total Records: N", or "Showing N of M records" while a search narrows the grid. */
export function RecordCountLabel({ total, filtered }: { total: number; filtered?: number }) {
  const text = filtered !== undefined && filtered !== total
    ? `Showing ${filtered} of ${total} record${total !== 1 ? 's' : ''}`
    : `Total Records: ${total}`
  return (
    <span style={{ fontSize: 11, fontWeight: 600, color: 'rgba(255,255,255,0.78)', letterSpacing: '0.02em', whiteSpace: 'nowrap' }}>
      {text}
    </span>
  )
}

interface PRDocBandProps {
  /** Path shown on the band; the last item is the current screen (highlighted). */
  breadcrumb: string[]
  /** Add / Edit chip while a form is open. */
  mode?:      FormMode
  /** Right-hand content, e.g. <RecordCountLabel />. */
  trailing?:  ReactNode
}

/** The dark document band at the top of every Spinrise PO screen. */
export function PRDocBand({ breadcrumb, mode, trailing }: PRDocBandProps) {
  return (
    <div style={{
      background: 'linear-gradient(135deg, #1F4170 0%, #173868 50%, #112E5A 100%)',
      padding: '10px 18px', display: 'flex', alignItems: 'center', justifyContent: 'space-between',
      gap: 12, flexShrink: 0,
    }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 12, minWidth: 0, overflow: 'hidden', whiteSpace: 'nowrap' }}>
        {breadcrumb.map((item, i) => {
          const last = i === breadcrumb.length - 1
          return (
            <span key={`${item}-${i}`} style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
              <span style={last
                ? { padding: '4px 9px', borderRadius: 6, background: 'rgba(255,255,255,0.13)', border: '1px solid rgba(255,255,255,0.12)', color: '#FFFFFF', fontWeight: 650 }
                : { padding: '3px 6px', color: 'rgba(255,255,255,0.72)', fontWeight: 500 }}>
                {item}
              </span>
              {!last && <RightOutlined style={{ fontSize: 9, color: 'rgba(255,255,255,0.38)' }} />}
            </span>
          )
        })}
      </div>
      <div style={{ display: 'flex', alignItems: 'center', gap: 12, flexShrink: 0 }}>
        {mode && (
          <span style={{ display: 'inline-block', padding: '5px 11px', borderRadius: 5, fontSize: 11, fontWeight: 700, letterSpacing: '.01em', lineHeight: '16px', ...MODE_STYLE[mode] }}>
            {mode === 'ADD' ? 'Add Mode' : 'Edit Mode'}
          </span>
        )}
        {trailing}
      </div>
    </div>
  )
}
