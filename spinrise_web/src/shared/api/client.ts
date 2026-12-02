import axios, { type AxiosInstance, type AxiosRequestConfig } from 'axios'
import { useAuthStore } from '@/store/authStore'

// Same envelope and helpers as Spinrise spinrise-web/src/shared/api/client.ts, so feature
// API files (e.g. moduleMenuApi.ts) are identical on both sides. Spinrise's client also
// attaches the JWT, the X-Processing-Date header and refresh-token handling; standalone
// Scrap Sales has no JWT yet, so only the envelope and helpers are kept.
export interface ApiResponse<T> {
  success: boolean
  message: string
  data?: T
  errors?: Record<string, string[]> | object
}

export const api: AxiosInstance = axios.create({
  baseURL: import.meta.env.VITE_API_URL || '/api/v1',
  headers: { 'Content-Type': 'application/json' },
  timeout: 60000,
})

// Standalone only: the logged-in USER_ID travels in X-User-Id (saved as ig_PackType.USER_ID
// and the like) and the division in X-Div-Code (e.g. Product Type's delete check on ig_product).
// Inside Spinrise the API reads both from the JWT instead.
api.interceptors.request.use((config) => {
  const session = useAuthStore.getState().session
  if (config.headers) {
    if (session?.user.userId) config.headers['X-User-Id'] = session.user.userId
    if (session?.division.divCode) config.headers['X-Div-Code'] = session.division.divCode
  }
  return config
})

export const apiHelpers = {
  async get<T>(url: string, config?: AxiosRequestConfig): Promise<T> {
    const res = await api.get<ApiResponse<T>>(url, config)
    return res.data.data as T
  },
  async post<T>(url: string, payload: unknown, config?: AxiosRequestConfig): Promise<T> {
    const res = await api.post<ApiResponse<T>>(url, payload, config)
    return res.data.data as T
  },
  async put<T>(url: string, payload: unknown, config?: AxiosRequestConfig): Promise<T> {
    const res = await api.put<ApiResponse<T>>(url, payload, config)
    return res.data.data as T
  },
  async del<T>(url: string, config?: AxiosRequestConfig): Promise<T> {
    const res = await api.delete<ApiResponse<T>>(url, config)
    return res.data.data as T
  },
}

export default api
