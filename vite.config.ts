import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

const apiPort = process.env.SMART_PAYROLL_PORT || '8787'

// https://vite.dev/config/
export default defineConfig({
  plugins: [react()],
  server: {
    host: '127.0.0.1',
    proxy: {
      '/api': `http://127.0.0.1:${apiPort}`,
    },
  },
  preview: {
    host: '127.0.0.1',
    proxy: {
      '/api': `http://127.0.0.1:${apiPort}`,
    },
  },
})
