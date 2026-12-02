import type { MenuLayoutNode, ModuleMenuItemDto, MenuTreeNode } from '../types'

// Menu rows that exist in ModuleMenu but must NOT appear in Spinrise's sidebar.
//
// The rows are deliberately NOT deleted from the table. The legacy VB6 GMS
// application builds its own menu from this same ModuleMenu data
// (MDIForm1.frm, and the UsersLevel forms read it for rights), and that
// application is still in daily use at the pilot site -- deleting a row would
// strip the screen from it too. Hiding is a Spinrise-side decision, so it is
// made on the Spinrise side.
//
//   Setup_Repfooter  -- Report Footer, excluded from Spinrise by the CEO.
//   Setup_Userlevels -- User Level writes PP_PASSWD, which Spinrise RBAC owns
//                       (10-Sep-2026 ruling: no parallel rights model).
//   mnuissret        -- Inventory Transactions > Material Issue Return, hidden
//                       on request 05-Oct-2026 (Mariyaiya); not ported.
//
//   GMS go-live exclusions, Sasi 12-Oct-2026 (E-0273 answer 1: "remove those
//   menus and also remove View Main menu"):
//   Views                   -- the whole "Views" main menu (group row) ...
//   Views_InwardTran, mnuvwVisitor, mnuvwstaff -- ... and its three items
//   Each name exists only under GMS (module 12) on Sivadharshini, JAT and
//   JatSpinDemo (checked read-only 12-Oct-2026), so hiding it touches no other
//   module.
//
//   Reinstated 30-Oct-2026 (IST 27-Oct, Abinandan): Change Processing Date
//   (House_ChageProcessDate) and Change Password (mnpwdchage) are back in the GMS
//   Housekeeping menu -- every module gets them, as Payroll already does. They open the
//   shared Housekeeping screens (menuRouteMap.ts).
//   Reinstated 30-Oct-2026 (IST 27-Oct point 1, Abinandan): Masters > Suppliers (Mas_supplier),
//   the shared Supplier Master screen in its GMS mode (legacy GMS rules, every creditor).
//
// Each would otherwise render visible-but-disabled, which invites a tester to
// file them as defects. Removing a screen from scope and leaving a greyed-out
// stub for it are different decisions; this is the former.
export const HIDDEN_MENU_NAMES: ReadonlySet<string> = new Set([
  'Setup_Repfooter',
  'Setup_Userlevels',
  'mnuissret',
  'Views',
  'Views_InwardTran',
  'mnuvwVisitor',
  'mnuvwstaff',
  // GMS correction 13-Oct-2026 "remove Windows menu": the empty Windows group row (sno 80 on Sivadharshini).
  // The key 'Windows' is GMS's own; other modules' Windows rows use other keys (Mnu_Window, mnuWindows, mnu_win ...).
  'Windows',
])

// Groups shown as ONE sidebar link instead of a submenu, because every item
// under them opens the same screen.
//
//   Reports -- all 23 GMS report items open the shared /gms/reports screen,
//              which has its own "Report Module" dropdown. Listing them in the
//              sidebar only duplicated that dropdown (26-Sep-2026, Abinandan).
//
// The group row still needs a route (MENU_ROUTE_MAP.Reports). Its child rows
// still decide visibility: a user with no report rows at all gets no Reports
// link, exactly as the empty group would not have been reachable before.
export const COLLAPSED_GROUP_NAMES: ReadonlySet<string> = new Set([
  'Reports',
])

export interface BuildMenuTreeOptions {
  /** When given, leaves for which it returns false are dropped, and so is any
   *  group left with nothing under it. Used for Stores Inventory (module 3):
   *  instruction of 12-Oct-2026 — "hide the menu items that only have a name
   *  and no form". Without it a leaf with no route stays visible but disabled
   *  (renderMenuTree), which is still the behaviour for the other modules. */
  isBuilt?: (menuName: string) => boolean
  /** Like `isBuilt`, but only inside ONE top-level group: that group (matched by its Menu_name) shows only built leaves and
   *  drops any sub-menu left empty, while every other group keeps its unbuilt leaves visible-but-disabled. Used for Payroll
   *  (module 2) Reports, 31-Oct-2026: 22 of its 101 report leaves are built, and the legacy tree of greyed-out stubs hid
   *  them. Ignored when `isBuilt` is given (that already covers every group). */
  builtOnlyUnder?: { groupMenuName: string; isBuilt: (menuName: string) => boolean }
  /** Nest second-level submenus the way the legacy menu does. In ModuleMenu every item of a top-level group points
   *  to the group by groupNo, and a submenu item says which sibling it belongs under by its Groups column: GMS
   *  "With PO" / "Without PO" carry Groups = 'Material Inward', the caption of sibling Tran_MaterialIn (live on
   *  Sivadharshini and JAT, 14-Oct-2026). Used for Gate Movement (module 12) only: other modules use the same
   *  encoding, but their sidebars are owned and approved as they are today. */
  nestSubgroups?: boolean
  /** Parents taken from the legacy application's own menu, keyed by lower-cased Menu_name (value = parent's key, or null
   *  for a top-level menu). Used for Payroll (module 2), whose ModuleMenu rows cannot be nested from their own columns:
   *  group_no is an ordinal shared by a group row and its children rather than the group row's Sno, and the Groups
   *  column is not a reliable parent caption (see config/payrollLegacyMenuParents.ts). A row the map does not list, or
   *  whose listed parent has no row, is placed by the ordinary rules below, so a customer whose menu has fewer rows
   *  loses nothing. Other modules do not pass it and are unaffected. */
  legacyParents?: Readonly<Record<string, string | null>>
  /** Captions for legacy menus that have children, used to create a sub-menu header that has items but no row of its
   *  own (Payroll: "User Mapping", "Customized Reports", "Allocation Entry"). Only read together with legacyParents. */
  legacyCaptions?: Readonly<Record<string, string>>
  /** A fixed order and labelling for the sidebar (Stores Inventory: the approved
   *  menu chart, config/invyMenuLayout.ts, 21-Oct-2026). It changes only order,
   *  nesting and labels: an entry still needs its ModuleMenu row (and, with
   *  `isBuilt`, a built screen) to show, and a heading needs something under it.
   *  A ModuleMenu item the layout does not list is kept, at the end of its group. */
  layout?: readonly MenuLayoutNode[]
  /** ── SCRAP SALES ADDITION (merge this option into Spinrise's buildMenuTree.ts) ──
   *  Nest every row under the row whose caption (FormName, else Menu_name) equals the row's Groups value, at any
   *  depth. Used for Scrap Sales (module 15), whose ModuleMenu rows all carry group_no = 0 (live JAT, 26-Nov-2026), so
   *  the default "child of the row whose Sno = group_no" rule finds no parent and lists all 36 rows flat. Their Groups
   *  column holds the parent's caption instead: Customer -> 'Masters', Scrap Invoice -> 'Transactions', and the third
   *  level Plain Print / Pre Print -> 'ScrapInvoice' (the caption of Reports > ScrapInvoice). Rows with
   *  Groups = 'Groups' are top-level groups, as everywhere else. */
  nestByGroupsCaption?: boolean
  /** ── SCRAP SALES ADDITION (merge with nestByGroupsCaption) ──
   *  Groups whose rows all open one screen: the group keeps its header, as Spinrise PO's Reports menu does, but lists a
   *  single entry (the screen, whose dropdown holds the reports) instead of its ModuleMenu rows. Key = the group row's
   *  Menu_name. A group with no rows under it gets no entry. Only read together with nestByGroupsCaption. */
  singleScreenGroups?: Readonly<Record<string, { menuName: string; label: string }>>
}

// SCRAP SALES ADDITION: see BuildMenuTreeOptions.singleScreenGroups.
function asSingleScreen(tree: MenuTreeNode[], groups: NonNullable<BuildMenuTreeOptions['singleScreenGroups']>): MenuTreeNode[] {
  return tree.map((node) => {
    const screen = groups[node.menuName]
    if (!screen || node.children.length === 0) return node
    return { ...node, children: [{ sno: -node.sno, menuName: screen.menuName, label: screen.label, children: [] }] }
  })
}

// SCRAP SALES ADDITION: the tree for nestByGroupsCaption (see BuildMenuTreeOptions). A row's parent is the nearest
// earlier row whose caption equals its Groups value (the legacy menu lists a submenu's items right after its header);
// a later row is used only when no earlier one exists. A row whose parent cannot be found is surfaced at the top level
// rather than dropped, the same rule the default builder follows.
function treeByGroupsCaption(rows: ModuleMenuItemDto[]): MenuTreeNode[] {
  const caption = (r: ModuleMenuItemDto) => (r.formName || r.menuName).trim().toLowerCase()
  const nodeBySno = new Map<number, MenuTreeNode>()
  for (const row of rows) {
    nodeBySno.set(row.sno, { sno: row.sno, menuName: row.menuName, label: row.formName || row.menuName, children: [] })
  }

  const roots: MenuTreeNode[] = []
  for (const row of rows) {
    const node = nodeBySno.get(row.sno)
    if (!node) continue
    const parentCaption = (row.groups ?? '').trim().toLowerCase()
    if (!parentCaption || parentCaption === 'groups') {
      roots.push(node)
      continue
    }
    const candidates = rows.filter((r) => r.sno !== row.sno && caption(r) === parentCaption)
    const before = candidates.filter((r) => r.sno < row.sno)
    const parentRow = before.length ? before[before.length - 1] : candidates[0]
    const parent = parentRow ? nodeBySno.get(parentRow.sno) : undefined
    if (parent) parent.children.push(node)
    else roots.push(node)
  }
  return roots
}

// Builds the tree from a fixed layout; see BuildMenuTreeOptions.layout.
function treeFromLayout(rows: ModuleMenuItemDto[], layout: readonly MenuLayoutNode[],
  isBuilt?: (menuName: string) => boolean): MenuTreeNode[] {
  const rowByName = new Map(rows.map((r) => [r.menuName, r]))
  const placed = new Set<string>()
  let headingSno = 0 // headings without a ModuleMenu row get negative, unique snos

  const build = (node: MenuLayoutNode): MenuTreeNode[] => {
    const row = node.key ? rowByName.get(node.key) : undefined
    if (node.key) placed.add(node.key)
    if (node.children?.length) {
      const children = node.children.flatMap(build)
      if (children.length === 0) return []
      return [{ sno: row?.sno ?? --headingSno, menuName: node.key ?? '', label: node.label, children }]
    }
    if (!row || (isBuilt && !isBuilt(row.menuName))) return []
    return [{ sno: row.sno, menuName: row.menuName, label: node.label, children: [] }]
  }
  const roots = layout.flatMap(build)

  // Items the layout does not list: never silently lost.
  for (const row of rows) {
    if (row.groups === 'Groups' || placed.has(row.menuName)) continue
    if (isBuilt && !isBuilt(row.menuName)) continue
    const leaf: MenuTreeNode = { sno: row.sno, menuName: row.menuName, label: row.formName || row.menuName, children: [] }
    const groupName = rows.find((r) => r.sno === row.groupNo && r.groups === 'Groups')?.menuName
    const group = roots.find((r) => r.menuName === groupName)
    if (group) group.children.push(leaf)
    else roots.push(leaf)
  }
  return roots
}

// The sibling a row nests under: same top-level group, not a group row, its caption equal to the row's Groups value,
// the nearest one listed before the row (the legacy menu lists a submenu's items right after its header).
function subgroupParentSno(row: ModuleMenuItemDto, rows: ModuleMenuItemDto[], groupLabel: string): number | null {
  if (!row.groups || row.groups === 'Groups' || row.groups === groupLabel) return null
  const candidates = rows.filter((r) =>
    r.sno !== row.sno && r.groupNo === row.groupNo && r.groups !== 'Groups' && (r.formName || r.menuName) === row.groups)
  if (candidates.length === 0) return null
  const before = candidates.filter((r) => r.sno < row.sno)
  return (before.length ? before[before.length - 1] : candidates[0]).sno
}

// Drops unbuilt leaves, then any group emptied by that, bottom-up.
function pruneUnbuilt(nodes: MenuTreeNode[], isBuilt: (menuName: string) => boolean): MenuTreeNode[] {
  return nodes.flatMap((node) => {
    if (node.children.length === 0) return isBuilt(node.menuName) ? [node] : []
    const children = pruneUnbuilt(node.children, isBuilt)
    return children.length > 0 ? [{ ...node, children }] : []
  })
}

// Pure function — reconstructs the per-module menu tree from ModuleMenu's
// flat adjacency-list rows. See ksp_COMMON_GetModuleMenu.sql's header
// comment and types.ts's ModuleMenuItemDto doc for the shape this reads.
//
// A row is a top-level group when groups === 'Groups' — its own `sno` is
// what its children's `groupNo` points back to, but the row itself is
// NEVER parented (its own groupNo is self-referential, per live JAT data:
// a "Masters" group row has sno=2, groupNo=2). Every other row is a child
// of the row whose sno === groupNo. Rows already arrive sorted by
// (groupNo, sno) from the SP, so insertion order below already matches
// display order — no extra sort needed.
//
// A row whose groupNo matches no other row (bad/incomplete data) is
// surfaced at the top level rather than silently dropped — a real menu
// item disappearing without a trace is worse than one showing up in the
// wrong place.
export function buildMenuTree(allRows: ModuleMenuItemDto[], options: BuildMenuTreeOptions = {}): MenuTreeNode[] {
  // Filtered before the tree is built, so a hidden row can never be picked up
  // as a parent either.
  const rows = allRows.filter((r) => !HIDDEN_MENU_NAMES.has(r.menuName))
  if (options.layout) return collapseGroups(treeFromLayout(rows, options.layout, options.isBuilt))
  // SCRAP SALES ADDITION: see BuildMenuTreeOptions.nestByGroupsCaption.
  if (options.nestByGroupsCaption) {
    const nested = treeByGroupsCaption(rows)
    const byCaption = options.singleScreenGroups ? asSingleScreen(nested, options.singleScreenGroups) : nested
    return collapseGroups(options.isBuilt ? pruneUnbuilt(byCaption, options.isBuilt) : byCaption)
  }

  const nodeBySno = new Map<number, MenuTreeNode>()
  for (const row of rows) {
    nodeBySno.set(row.sno, {
      sno: row.sno,
      menuName: row.menuName,
      label: row.formName || row.menuName,
      children: [],
    })
  }

  const nodeByName = new Map<string, MenuTreeNode>()
  for (const row of rows) {
    const node = nodeBySno.get(row.sno)
    if (node) nodeByName.set(row.menuName.toLowerCase(), node)
  }

  // Legacy-parents mode: a row's fallback home is the group row that shares its group_no (Payroll's encoding), never
  // the row whose Sno happens to equal that number.
  const groupRowByGroupNo = new Map<number, MenuTreeNode>()
  if (options.legacyParents) {
    for (const row of rows) {
      const node = nodeBySno.get(row.sno)
      if (node && row.groups === 'Groups' && !groupRowByGroupNo.has(row.groupNo)) groupRowByGroupNo.set(row.groupNo, node)
    }
  }

  const roots: MenuTreeNode[] = []

  // The node for a legacy menu key: its own row's node, or -- when the row is missing but its caption is known -- a
  // header created here (negative Sno, so it can never collide with a row), itself placed under its own legacy parent.
  let virtualSno = 0
  const ensureLegacyNode = (key: string, groupNo: number): MenuTreeNode | undefined => {
    const existing = nodeByName.get(key)
    if (existing) return existing
    const caption = options.legacyCaptions?.[key]
    if (caption === undefined) return undefined
    const header: MenuTreeNode = { sno: --virtualSno, menuName: key, label: caption, children: [] }
    nodeByName.set(key, header)
    const parentKey = options.legacyParents?.[key]
    const parent = parentKey ? ensureLegacyNode(parentKey, groupNo) : undefined
    const home = parentKey === null ? undefined : (parent ?? groupRowByGroupNo.get(groupNo))
    if (home) home.children.push(header)
    else roots.push(header)
    return header
  }

  for (const row of rows) {
    const node = nodeBySno.get(row.sno)
    if (!node) continue // unreachable — every row seeded its own node above

    const legacy = options.legacyParents?.[row.menuName.toLowerCase()]
    if (legacy === null) {
      roots.push(node)
      continue
    }
    const legacyParent = legacy !== undefined ? ensureLegacyNode(legacy, row.groupNo) : undefined
    if (legacyParent && legacyParent !== node) {
      legacyParent.children.push(node)
      continue
    }

    if (row.groups === 'Groups') {
      roots.push(node)
      continue
    }

    const group = options.legacyParents ? groupRowByGroupNo.get(row.groupNo) : nodeBySno.get(row.groupNo)
    const subSno = options.nestSubgroups && group ? subgroupParentSno(row, rows, group.label) : null
    const parent = (subSno != null ? nodeBySno.get(subSno) : undefined) ?? group
    if (parent) {
      parent.children.push(node)
    } else {
      roots.push(node)
    }
  }

  const { builtOnlyUnder } = options
  const tree = options.isBuilt
    ? pruneUnbuilt(roots, options.isBuilt)
    : builtOnlyUnder
      ? roots.flatMap((node) => (node.menuName === builtOnlyUnder.groupMenuName ? pruneUnbuilt([node], builtOnlyUnder.isBuilt) : [node]))
      : roots
  return collapseGroups(tree)
}

// Collapse after the tree is built, so the child rows still count towards
// "does this user have anything under the group?".
function collapseGroups(tree: MenuTreeNode[]): MenuTreeNode[] {
  return tree.flatMap((node) => {
    if (!COLLAPSED_GROUP_NAMES.has(node.menuName)) return [node]
    if (node.children.length === 0) return []
    return [{ ...node, children: [], collapsedGroup: true }]
  })
}
