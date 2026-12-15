import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  define: { __ITEI_CANVAS_STANDALONE__: false },
  base: process.env.VITE_BASE_PATH || './',
  plugins: [react()],
  build: {
    outDir: 'dist',
    sourcemap: false,
    target: 'es2022',
    chunkSizeWarningLimit: 1200,
    rollupOptions: {
      output: {
        manualChunks: {
          'vendor-react': ['react', 'react-dom', '@tabler/icons-react'],
          'vendor-excel': ['exceljs'],
          'vendor-ppt-zip': ['pptxgenjs', 'jszip'],
        },
      },
    },
  },
});
