import type { ThemeConfig } from 'antd'
import { COLOR, RADIUS, SHADOW, CONTROL_HEIGHT } from './tokens'

const themeConfig: ThemeConfig = {
  token: {
    colorPrimary:         COLOR.primary,
    colorPrimaryHover:    COLOR.primaryHover,
    colorBgLayout:        COLOR.bg,
    colorBgContainer:     COLOR.surface,
    colorBorder:          COLOR.border,
    colorText:            COLOR.text,
    colorTextSecondary:   COLOR.textSecondary,
    colorTextPlaceholder: '#888888',
    // AntD's own default (rgba(0,0,0,0.25)) is ~2.3:1 contrast against a
    // white surface — fails WCAG AA's 4.5:1 minimum for normal text. NINE
    // screens (Item Master, Supplier, PR Header, PO Transfer, PO Amendment,
    // PO-from-Quotation, Supplier Quotation, Parameter, GST Tax Details, PO
    // Transfer's Delivery Schedule grid) had each independently discovered
    // this and shipped their own local ConfigProvider override with the same
    // "too light to read" comment — promoted here once so every screen's
    // disabled inputs/selects/checkboxes inherit it automatically, and each
    // of those nine local overrides is being removed as dead duplication.
    colorTextDisabled:        'rgba(0,0,0,0.82)',
    colorBgContainerDisabled: '#f5f5f5',
    colorError:           COLOR.error,
    colorSuccess:         COLOR.success,
    colorWarning:         COLOR.warning,
    colorInfo:            COLOR.info,
    colorLink:            COLOR.primary,
    fontFamily:           "Inter, 'Segoe UI', system-ui, -apple-system, sans-serif",
    fontSize:             13,
    fontSizeSM:           12,
    borderRadius:         RADIUS.sm,
    borderRadiusSM:       4,
    borderRadiusLG:       RADIUS.md,
    controlHeight:        CONTROL_HEIGHT.md,
    controlHeightSM:      CONTROL_HEIGHT.sm,
    controlHeightLG:      CONTROL_HEIGHT.lg,
    boxShadow:            SHADOW.sm,
    boxShadowSecondary:   '0 1px 2px rgba(0,0,0,0.04)',
    lineWidth:            1,
    motionDurationSlow:   '0.15s',
    motionDurationMid:    '0.1s',
    motionDurationFast:   '0.08s',
  },
  components: {
    Layout: {
      headerBg: '#ffffff',
      bodyBg:   '#F5F5F3',
      siderBg:  '#ffffff',
    },
    Menu: {
      itemBg:            'transparent',
      itemSelectedBg:    '#185FA5',
      itemSelectedColor: '#ffffff',
      itemHoverBg:       '#E6F1FB',
      itemColor:         '#4A4A4A',
      itemHeight:        36,
      iconSize:          18,
    },
    Button: {
      borderRadius:      6,
      controlHeight:     32,
      contentFontSize:   13,
      contentFontSizeSM: 12,
    },
    Input: {
      borderRadius:      6,
      controlHeight:     32,
      activeBorderColor: '#185FA5',
      activeShadow:      '0 0 0 2px rgba(24,95,165,0.15)',
      errorActiveShadow: '0 0 0 2px rgba(163,45,45,0.15)',
    },
    // Checkbox audit (27-Aug-2026): same "#E2E2E2 reads as almost invisible"
    // problem Select/DatePicker already fixed below, here for the unchecked
    // box's own border. checked/hover/indeterminate all already render
    // correctly off colorPrimary with no override needed — see index.css's
    // "Checkbox — disabled+checked" block for the one thing a component
    // token genuinely cannot fix (AntD's Checkbox has no separate
    // "disabled checked background" token; it hardcodes colorBgContainerDisabled
    // for every disabled checkbox regardless of checked state).
    Checkbox: {
      colorBorder: '#C7CCD4',
    },
    // Select / DatePicker / RangePicker / TimePicker (TimePicker shares
    // DatePicker's own style registration — no separate ComponentToken key
    // exists for it) — scoped visibility pass, see index.css's matching
    // "AntD popup surfaces" section for the popup-container styling these
    // components have no typed token for (box-shadow/border on the popup
    // itself). Every field below is confirmed part of each component's own
    // typed ComponentToken (Select's own token / DatePicker's, which extends
    // Input's SharedComponentToken) or the global AliasToken it's allowed to
    // override — nothing here is global: colorBorder, colorPrimary,
    // boxShadowSecondary etc. are UNCHANGED for every other component.
    Select: {
      borderRadius:       6,
      controlHeight:      32,
      // Resting border: the app-wide colorBorder (#E2E2E2) reads as almost
      // invisible against colorBgContainer/colorBgLayout. Scoped here only —
      // Input/Card/Table keep the original #E2E2E2.
      colorBorder:        '#C7CCD4',
      optionSelectedBg:   '#E6F1FB',
      // Hover/keyboard-highlight tint for an option — deliberately a step
      // lighter than optionSelectedBg so "currently highlighted" and
      // "actually selected" never read as the same state.
      optionActiveBg:     '#F2F6FA',
      // hoverBorderColor/activeBorderColor are left at their computed
      // defaults (colorPrimaryHover / colorPrimary) — already correct, no
      // new colors. Only the focus RING needed strengthening to match the
      // one Input already has (Input's own `activeShadow` below) — Select
      // computes its own ring from a fainter auto-derived tone otherwise.
      activeOutlineColor: 'rgba(24,95,165,0.15)',
    },
    DatePicker: {
      borderRadius:      6,
      controlHeight:     32,
      colorBorder:       '#C7CCD4',
      hoverBorderColor:  '#0C447C',
      activeBorderColor: '#185FA5',
      activeShadow:      '0 0 0 2px rgba(24,95,165,0.15)',
      // Calendar cells: a calmer, clearly-visible hover than the default
      // neutral fill, and a deliberately distinct (not neon) range fill so
      // RangePicker's selected span reads clearly against a plain hover.
      cellHoverBg:            '#F2F6FA',
      cellActiveWithRangeBg:  '#DCEAF7',
    },
    Table: {
      headerBg:           '#F5F5F3',
      headerColor:        '#1A1A1A',
      headerSortActiveBg: '#E6F1FB',
      rowHoverBg:         '#E6F1FB',
      cellPaddingBlock:   8,
      cellPaddingInline:  12,
      fontSize:           12,
      headerSplitColor:   '#E2E2E2',
    },
    Card: {
      borderRadius: 8,
      paddingLG:    16,
    },
    Modal: {
      borderRadius: 8,
    },
    Tag: {
      borderRadius: 9999,
      fontSizeSM:   11,
    },
    Tooltip: {
      borderRadius:    6,
      colorBgSpotlight: '#1e293b',
      // Matches erpTable.ts's ERP_TH dark-header tone (`#1e293b`), so a
      // tooltip and the app's own dark-header ERP grids read as the same
      // "system chrome" surface rather than AntD's default near-black.
    },
    Badge: {
      borderRadius: 9999,
    },
    // Not consumed by any hand-rolled tab bar today (PillTabs.tsx and every
    // screen's own pill tabs are plain <div>/<button>, not AntD <Tabs>) —
    // themed anyway so any future screen that DOES reach for AntD's own
    // <Tabs> inherits the same brand instead of AntD's stock blue underline.
    Tabs: {
      itemColor:         '#637083',
      itemHoverColor:    COLOR.primary,
      itemSelectedColor: COLOR.primary,
      itemActiveColor:   COLOR.primaryActive,
      inkBarColor:       COLOR.primary,
      titleFontSize:     13,
      horizontalItemPadding: '8px 4px',
    },
    Dropdown: {
      borderRadiusLG:    RADIUS.md,
      controlItemBgHover: COLOR.primarySoft,
      boxShadowSecondary: SHADOW.md,
    },
    Alert: {
      borderRadiusLG:  RADIUS.sm,
      colorSuccessBg:  COLOR.successSoft,
      colorSuccessBorder: COLOR.successBorder,
      colorWarningBg:  COLOR.warningSoft,
      colorWarningBorder: COLOR.warningBorder,
      colorErrorBg:    COLOR.errorSoft,
      colorErrorBorder: COLOR.errorBorder,
      colorInfoBg:     COLOR.infoSoft,
      colorInfoBorder: COLOR.infoBorder,
    },
    // AntD Pagination is rarely used directly in this app (most list/master
    // screens use the record-stepper pattern — Toolbar.tsx's TbRecordPosition
    // — instead of paginated tables), so this is deliberately minimal: just
    // match the app's control-height scale. Active-page color already comes
    // from the global colorPrimary token above with no extra override needed.
    Pagination: {
      itemSize: CONTROL_HEIGHT.sm,
    },
  },
}

export default themeConfig
