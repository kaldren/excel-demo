import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// https://vite.dev/config/
export default defineConfig({
  plugins: [react()],
  resolve: {
    alias: {
      exceljs: 'exceljs/dist/exceljs.min.js',
    },
  },
  optimizeDeps: {
    include: ['exceljs'],
  },
})
