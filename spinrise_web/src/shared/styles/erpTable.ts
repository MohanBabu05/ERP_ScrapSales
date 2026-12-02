import type { CSSProperties } from 'react'

// Same ERP data-grid styling as Spinrise (shared/styles/erpTable.ts): dark slate header,
// compact rows, alternating row colour. Used by every Scrap Sales grid.

export const ERP_TH: CSSProperties = {
  padding: '5px 6px', fontSize: 11, fontWeight: 700, letterSpacing: '0.06em',
  color: '#F1F5F9', background: 'linear-gradient(135deg, #122D54 0%, #0D274D 50%, #091F40 100%)',
  borderBottom: '2px solid #0F172A', whiteSpace: 'normal', wordBreak: 'normal', lineHeight: 1.25,
  verticalAlign: 'middle', position: 'sticky', top: 0, zIndex: 2,
}

export const ERP_TD: CSSProperties = {
  padding: '4px 6px', verticalAlign: 'middle', borderBottom: '1px solid #f0f0f0', height: 28,
}

/** Merge ERP_TH with per-column overrides (textAlign, width, …). */
export const erpTh = (extra?: CSSProperties): CSSProperties => ({ ...ERP_TH, ...extra })

/** Merge ERP_TD with per-column overrides. */
export const erpTd = (extra?: CSSProperties): CSSProperties => ({ ...ERP_TD, ...extra })

/** Alternating row background (white / pale blue). */
export const erpRowBg = (index: number): string => (index % 2 === 0 ? '#FFFFFF' : '#F0F5FF')
