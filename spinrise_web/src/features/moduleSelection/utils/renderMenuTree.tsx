import type { CSSProperties } from 'react'
import { Link } from 'react-router-dom'
import { Tooltip } from 'antd'
import { FileOutlined } from '@ant-design/icons'
import type { MenuProps } from 'antd'
import { getMenuGroupIcon } from '@/shared/lib/menuGroupIcon'
import type { MenuTreeNode } from '../types'
import { getMenuRoute } from '../config/menuRouteMap'
import { LEAF_KEY_SEPARATOR } from './leafRoute'

type MenuItem = Required<MenuProps>['items'][number]

// Slim copy of Spinrise spinrise-web/src/features/moduleSelection/utils/renderMenuTree.tsx
// (no i18n, no unsaved-changes guard yet). Same output: groups become submenus with the
// coloured area icon, built leaves become router links, unbuilt leaves render visible but
// disabled with the same "Not yet available in this application" tooltip.

const WRAP_STYLE: CSSProperties = {
  lineHeight: 1.35, display: 'block', flex: '1 1 auto', minWidth: 0, whiteSpace: 'normal',
  overflowWrap: 'break-word', wordBreak: 'normal', overflow: 'hidden', maxHeight: '2.7em',
}
const wrapped = (label: string) => <span className="ant-menu-title-content" style={WRAP_STYLE} title={label}>{label}</span>

/** A leaf's route plus the label shown in the sidebar search. */
export interface MenuSearchEntry {
  route: string
  label: string
}

export function renderMenuTree(nodes: MenuTreeNode[]): MenuItem[] {
  const usedKeys = new Set<string>()
  return nodes.map((node) => renderNode(node, usedKeys))
}

/** Every built (routable) leaf, for the sidebar search box. Disabled leaves are left out, as in Spinrise. */
export function collectSearchEntries(nodes: MenuTreeNode[]): MenuSearchEntry[] {
  return nodes.flatMap((node) => {
    if (node.children.length > 0) return collectSearchEntries(node.children)
    const route = getMenuRoute(node.menuName)
    return route ? [{ route, label: node.label }] : []
  })
}

/** Keys of the groups (grp-<sno>) that lead to the leaf for `route`, outermost first; [] when none does. */
export function parentGroupKeys(nodes: MenuTreeNode[], route: string): string[] {
  for (const node of nodes) {
    if (node.children.length === 0) continue
    const hasLeaf = node.children.some((c) => c.children.length === 0 && getMenuRoute(c.menuName) === route)
    if (hasLeaf) return [`grp-${node.sno}`]
    const deeper = parentGroupKeys(node.children, route)
    if (deeper.length > 0) return [`grp-${node.sno}`, ...deeper]
  }
  return []
}

function uniqueLeafKey(route: string, sno: number, usedKeys: Set<string>): string {
  const key = usedKeys.has(route) ? `${route}${LEAF_KEY_SEPARATOR}${sno}` : route
  usedKeys.add(key)
  return key
}

function renderNode(node: MenuTreeNode, usedKeys: Set<string>): MenuItem {
  if (node.children.length > 0) {
    return {
      key: `grp-${node.sno}`,
      icon: getMenuGroupIcon(node.label),
      label: wrapped(node.label),
      children: node.children.map((c) => renderNode(c, usedKeys)),
    } as MenuItem
  }

  const route = getMenuRoute(node.menuName)
  if (!route) {
    return {
      key: `disabled-${node.sno}`,
      icon: <FileOutlined />,
      disabled: true,
      label: (
        <Tooltip title="Not yet available in this application" placement="right">
          {wrapped(node.label)}
        </Tooltip>
      ),
    } as MenuItem
  }

  return {
    key: uniqueLeafKey(route, node.sno, usedKeys),
    icon: node.collapsedGroup ? getMenuGroupIcon(node.label) : <FileOutlined />,
    label: (
      <Link
        to={route}
        style={{ display: 'flex', alignItems: 'center', flex: '1 1 auto', minWidth: 0, width: '100%', color: 'inherit', textDecoration: 'none' }}
      >
        {wrapped(node.label)}
      </Link>
    ),
  } as MenuItem
}
