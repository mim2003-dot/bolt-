import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
  resolve: {
    alias: {
      exceljs: fileURLToPath(new URL('./node_modules/exceljs/dist/exceljs.min.js', import.meta.url)),
    },
  },
});
