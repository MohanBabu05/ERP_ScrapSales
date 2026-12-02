import type { ReactNode } from 'react'
import {
  AppstoreOutlined,
  BarChartOutlined,
  DatabaseOutlined,
  EyeOutlined,
  FileTextOutlined,
  FolderOutlined,
  SearchOutlined,
  SettingOutlined,
  ToolOutlined,
  TransactionOutlined,
} from '@ant-design/icons'

// Copied from Spinrise spinrise-web/src/shared/lib/menuGroupIcon.tsx: the "coloured chip per
// functional area" treatment for sidebar group headers. The colours live in index.css
// (.spr-nav-icon-*), same values as Spinrise.
function navIcon(area: string, icon: ReactNode): ReactNode {
  return <span className={`spr-nav-icon spr-nav-icon-${area}`}>{icon}</span>
}

// Keyed on the group's display label, case-insensitive, as in Spinrise.
const GROUP_ICON_BY_LABEL: Record<string, { area: string; icon: ReactNode }> = {
  masters:         { area: 'masters',      icon: <DatabaseOutlined /> },
  transactions:    { area: 'transactions', icon: <TransactionOutlined /> },
  reports:         { area: 'reports',      icon: <BarChartOutlined /> },
  queries:         { area: 'queries',      icon: <SearchOutlined /> },
  setup:           { area: 'setup',        icon: <SettingOutlined /> },
  housekeeping:    { area: 'housekeeping', icon: <ToolOutlined /> },
  'house keeping': { area: 'housekeeping', icon: <ToolOutlined /> },
  views:           { area: 'views',        icon: <EyeOutlined /> },
  windows:         { area: 'windows',      icon: <AppstoreOutlined /> },
  // SCRAP SALES ADDITION: Reports > ScrapInvoice is a sub-group (Plain Print / Pre Print); like Spinrise's other
  // sub-groups it takes the colour of the area it sits in. Merge this entry into Spinrise's GROUP_ICON_BY_LABEL.
  scrapinvoice:    { area: 'reports',      icon: <FileTextOutlined /> },
}

/** Group-header icon, matched by label. Unknown groups get a plain folder, never a guessed colour. */
export function getMenuGroupIcon(label: string): ReactNode {
  const match = GROUP_ICON_BY_LABEL[label.trim().toLowerCase()]
  return match ? navIcon(match.area, match.icon) : <FolderOutlined />
}

/** Dashboard entry icon (Spinrise gives it the blue "dashboard" chip). */
export function getDashboardIcon(icon: ReactNode): ReactNode {
  return navIcon('dashboard', icon)
}
