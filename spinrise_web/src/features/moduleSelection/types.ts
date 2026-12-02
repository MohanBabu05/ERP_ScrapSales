// Copied from Spinrise spinrise-web/src/features/moduleSelection/types.ts (menu types only —
// the module-selection tile types are not needed by the standalone Scrap Sales app).

/** One row of `GET /api/v1/common/module-menu?moduleNo=N` — one entry from
 *  the legacy `ModuleMenu` table (shared across every module). Structure only,
 *  no per-item rights.
 *
 *  Tree shape: a row is a top-level group when `groups === 'Groups'`. In most
 *  modules every other row is a child of the row whose `sno === groupNo`;
 *  Scrap Sales (module 15) has groupNo = 0 everywhere and names the parent's
 *  caption in `groups` instead (buildMenuTree option nestByGroupsCaption). */
export interface ModuleMenuItemDto {
  moduleNo: number
  groups:   string
  formName: string
  menuName: string
  sno:      number
  admFlg:   string
  groupNo:  number
}

/** One entry of a fixed sidebar layout: the label to show and the
 *  ModuleMenu.Menu_name it stands for. */
export interface MenuLayoutNode {
  label:     string
  key?:      string
  children?: readonly MenuLayoutNode[]
}

/** A reconstructed node in the per-module menu tree — buildMenuTree.ts's
 *  output, consumed by renderMenuTree.tsx. */
export interface MenuTreeNode {
  sno:      number
  menuName: string
  label:    string
  children: MenuTreeNode[]
  /** A group shown as a single link to one screen instead of a submenu
   *  (see COLLAPSED_GROUP_NAMES in buildMenuTree.ts). */
  collapsedGroup?: boolean
}
