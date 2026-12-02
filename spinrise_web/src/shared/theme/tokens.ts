import type { CSSProperties } from 'react'

// ── SPINRISE design tokens — the ONE primitive layer everything else reads from ──
//
// This does NOT replace the existing per-domain constant files
// (formTokens.ts, erpTable.ts, statusTones.ts, dashboardTheme.ts,
// modalTokens.ts) — those already encode real, deliberate, screen-family-
// specific decisions (e.g. dashboardTheme.ts is explicitly scoped apart from
// app-wide theming so dashboard changes never touch buttons/inputs
// elsewhere). This file is the layer BELOW them: the handful of raw values
// (brand blue, base radii, base spacing, semantic status colors) that
// themeConfig.ts (the app-wide AntD ConfigProvider theme) and any new shared
// component should read from a single place instead of re-typing hex
// literals. Existing domain files are left exactly as they are.
//
// Values here are not invented — every one is the literal already in use
// somewhere in the app (themeConfig.ts's own token block, statusTones.ts's
// STATUS_TONES, formTokens.ts's RO_* palette), just centralized.

export const COLOR = {
  primary:       '#185FA5',
  primaryHover:  '#0C447C',
  primaryActive: '#0A3A69',
  primarySoft:   '#E6F1FB',

  bg:            '#F5F5F3',
  surface:       '#FFFFFF',
  surfaceSunken: '#F5F5F3',
  border:        '#E2E2E2',
  borderStrong:  '#C7CCD4',

  text:          '#1A1A1A',
  textSecondary: '#4A4A4A',
  textMuted:     '#6B7280',
  textInverse:   '#FFFFFF',

  // Semantic tones — identical literals to statusTones.ts's STATUS_TONES
  // (the app's "ONE palette for status presentation"), so a success Alert,
  // a success StatusBadge and a success toast are always the same green.
  success:     '#3B6D11',
  successSoft: '#EAF3DE',
  successBorder: '#C6DDA6',
  warning:     '#BA7517',
  warningSoft: '#FAEEDA',
  warningBorder: '#F0D3A0',
  error:       '#A32D2D',
  errorSoft:   '#FCEBEB',
  errorBorder: '#F3C7C7',
  info:        '#185FA5',
  infoSoft:    '#E6F1FB',
  infoBorder:  '#BFDBFE',
} as const

/** 4px base scale — matches the spacing already used ad hoc across gutter/padding/margin props app-wide. */
export const SPACE = {
  1: 4, 2: 8, 3: 12, 4: 16, 5: 20, 6: 24, 8: 32, 10: 40,
} as const

export const RADIUS = {
  sm: 6,   // inputs, buttons — themeConfig.ts token.borderRadius
  md: 8,   // cards, modals
  lg: 12,  // login card
} as const

export const SHADOW = {
  sm: '0 1px 4px rgba(0,0,0,0.06)',
  md: '0 2px 8px rgba(0,0,0,0.10), 0 8px 24px rgba(0,0,0,0.06)',
  lg: '0 2px 8px rgba(0,0,0,0.28), 0 8px 32px rgba(0,0,0,0.20)',
} as const

/** Typography scale. Font sizes only where a value is actually reused across
 *  more than one place — this is deliberately smaller than a full type
 *  system so it doesn't compete with formTokens.ts's LBL or erpTable.ts's
 *  ERP_TH, which stay authoritative for their own domains.
 *
 *  CR-GEN-03 (20-Aug-2026 CEO demo — SPINRISE-M01-CR-IMPR-20260820-v1.0):
 *  this is the "common design standard" that CR-GEN-01 (sidebar icon
 *  colour-coding), CR-GEN-02 (mandatory-field indicator weight) and
 *  CR-DAS-08 (button colour audit) read their font-weight/colour decisions
 *  from — COLOR above for palette, this block for weight/size hierarchy. */
export const TYPE = {
  pageTitle:    { fontSize: 19, fontWeight: 700, lineHeight: '26px' } satisfies CSSProperties,
  sectionTitle: { fontSize: 14, fontWeight: 700, lineHeight: '20px' } satisfies CSSProperties,
  body:         { fontSize: 13, fontWeight: 400, lineHeight: '21px' } satisfies CSSProperties,
  caption:      { fontSize: 11, fontWeight: 400, lineHeight: '14px' } satisfies CSSProperties,
} as const

export const CONTROL_HEIGHT = {
  sm: 28, md: 32, lg: 40,
} as const

/** Toolbar action-button gradients (SPINRISE-M01-CR-IMPR-20260820-v1.0
 *  toolbar standardization, 25-Aug-2026) — consumed by TbBtn's
 *  VARIANT_STYLE map (`shared/components/toolbar/Toolbar.tsx`). One vivid
 *  gradient per action TYPE (Add/Modify/Save/Delete/Find/Print/Excel/Exit),
 *  not per screen, so every toolbar in the app reads the same colour for
 *  the same action. `default` stays a light neutral surface for
 *  navigation/secondary buttons that don't carry a specific action colour. */
export const TOOLBAR_GRADIENT = {
  // Soft Blue
  add: 'linear-gradient(180deg, #5B8DEF 0%, #4676D7 100%)',

  // Soft Amber
  modify: 'linear-gradient(180deg, #E7A74E 0%, #D98A2B 100%)',

  // Soft Emerald
  save: 'linear-gradient(180deg, #4DBB8A 0%, #2F9B70 100%)',

  // Soft Coral Red
  delete: 'linear-gradient(180deg, #E56A6A 0%, #CC4B4B 100%)',

  // Soft Cyan
  find: 'linear-gradient(180deg, #36B7C9 0%, #238EA8 100%)',

  // Soft Purple
  print: 'linear-gradient(180deg, #9B7BDB 0%, #7C59C8 100%)',

  // Excel Green
  excel: 'linear-gradient(180deg, #79B84C 0%, #5D9835 100%)',

  // Soft Slate
  exit: 'linear-gradient(180deg, #66758D 0%, #475569 100%)',

  // Neutral Buttons
  default: 'linear-gradient(180deg, #FFFFFF 0%, #F4F7FA 100%)',
} as const;