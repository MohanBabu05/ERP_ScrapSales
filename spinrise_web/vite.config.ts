import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import path from 'path'

// Same conventions as Spinrise's spinrise-web: "@" = src, and the dev server
// forwards /api to the backend so the browser only ever talks to this origin.
export default defineConfig({
  plugins: [react()],
  resolve: {
    alias: {
      '@': path.resolve(__dirname, './src'),
    },
  },
  server: {
    port: 5082,
    strictPort: true,
    proxy: {
      '/api': {
        // SCRAP_API_URL lets a second copy point at another API (e.g. while one is running in VS).
        target: process.env.SCRAP_API_URL ?? 'http://localhost:5083',
        changeOrigin: true,
      },
    },
  },
})
