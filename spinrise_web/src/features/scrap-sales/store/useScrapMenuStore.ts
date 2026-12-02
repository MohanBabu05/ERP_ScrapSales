import { create } from 'zustand'
import { moduleMenuApi } from '@/features/moduleSelection/api/moduleMenuApi'
import { buildMenuTree } from '@/features/moduleSelection/utils/buildMenuTree'
import type { MenuTreeNode } from '@/features/moduleSelection/types'
import { SCRAP_SALES_MODULE_NO } from '@/config/moduleCodes'

type MenuStatus = 'idle' | 'loading' | 'ready' | 'error'

// ModuleMenu rows the web application does not offer: House Keeping > Help (user, 28-Nov-2026).
const NOT_OFFERED: ReadonlySet<string> = new Set(['mnu_help'])

interface ScrapMenuState {
  tree: MenuTreeNode[]
  status: MenuStatus
  /** Loads the Scrap Sales (module 15) sidebar from ModuleMenu once per session; later calls reuse it. */
  load: () => Promise<void>
}

// The sidebar tree, built from ModuleMenu the same way Spinrise's AppShell does
// (moduleMenuApi -> buildMenuTree), with the Scrap Sales nesting rule.
export const useScrapMenuStore = create<ScrapMenuState>((set, get) => ({
  tree: [],
  status: 'idle',
  load: async () => {
    if (get().status === 'loading' || get().status === 'ready') return
    set({ status: 'loading' })
    try {
      const rows = await moduleMenuApi.getModuleMenu(SCRAP_SALES_MODULE_NO)
      set({
        tree: buildMenuTree(rows.filter((r) => !NOT_OFFERED.has(r.menuName)), {
          nestByGroupsCaption: true,
          // Reports > Reports, as Spinrise PO's Reports > Daily Report: one screen with a report dropdown.
          singleScreenGroups: { MnuReports: { menuName: 'ScrapReports', label: 'Reports' } },
        }),
        status: 'ready',
      })
    } catch {
      set({ status: 'error' })
    }
  },
}))
