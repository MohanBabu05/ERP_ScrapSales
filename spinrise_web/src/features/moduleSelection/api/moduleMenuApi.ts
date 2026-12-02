import { apiHelpers } from '@/shared/api/client'
import type { ModuleMenuItemDto } from '../types'

export const moduleMenuApi = {
  getModuleMenu: (moduleNo: number) =>
    apiHelpers.get<ModuleMenuItemDto[]>(`common/module-menu?moduleNo=${moduleNo}`),
}
