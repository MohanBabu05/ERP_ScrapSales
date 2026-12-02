import axios from 'axios'
import { api, apiHelpers, type ApiResponse } from '@/shared/api/client'
import type { SetupFormValues, SetupRow } from './setupTypes'

// CRUD + Excel for one Setup master at api/v1/scrap-sales/setup/<route>
// (same shape as Spinrise's per-master data providers).
export interface SetupProvider<T extends SetupRow> {
  list:        () => Promise<T[]>
  /** Resolves to the saved ID when the server generates it (data.code), else undefined. */
  add:         (values: SetupFormValues) => Promise<string | undefined>
  /** key: the row's code, or "part1/part2/…" for a key of several parts. */
  update:      (key: string, values: SetupFormValues) => Promise<void>
  remove:      (key: string) => Promise<void>
  /** Excel of the rows with these keys, in this order (the screen's filtered, sorted list). */
  exportExcel: (keys: string[]) => Promise<Blob>
}

/** One dropdown option; some lookups carry extra values (e.g. taxPer for GST %). */
export interface LookupOption {
  code: string
  name: string
  [extra: string]: unknown
}

const SETUP_API = 'scrap-sales/setup'

// Each part of the key is URL-encoded on its own, so "S00001/202704/202803" stays three segments.
const keyPath = (key: string) => key.split('/').map(encodeURIComponent).join('/')

export function createSetupProvider<T extends SetupRow>(route: string, api_ = SETUP_API): SetupProvider<T> {
  const base = `${api_}/${route}`
  return {
    list: async () => (await apiHelpers.get<T[]>(base)) ?? [],
    add: async (values) => {
      const response = await api.post<ApiResponse<{ code?: string } | null>>(base, values)
      const code = response.data?.data?.code
      return typeof code === 'string' ? code : undefined
    },
    update: async (key, values) => { await api.put(`${base}/${keyPath(key)}`, values) },
    remove: async (key) => { await api.delete(`${base}/${keyPath(key)}`) },
    exportExcel: async (keys) => {
      const response = await api.post(`${base}/export`, { keys }, { responseType: 'blob' })
      return response.data as Blob
    },
  }
}

/** A lookup list (dropdown options) at api/v1/<menu api>/<source>. */
export async function fetchLookup(source: string, api_ = SETUP_API): Promise<LookupOption[]> {
  return (await apiHelpers.get<LookupOption[]>(`${api_}/${source}`)) ?? []
}

/** The message to show for a failed call: the API's own text when it sent one. */
export function errorMessage(error: unknown, fallback: string): string {
  if (axios.isAxiosError(error)) {
    const data = error.response?.data as Partial<ApiResponse<unknown>> | undefined
    if (data?.message) return data.message
    if (!error.response) return 'Cannot reach the Scrap Sales API. Check that it is running.'
  }
  return fallback
}
