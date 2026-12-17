import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import path from 'path';
import {defineConfig} from 'vite';

export default defineConfig({
  base: '/',
  plugins: [react(), tailwindcss()],
  resolve: {
    alias: {
      '@': path.resolve(__dirname, '.'),
    },
  },
  server: {
    port: 3000,
    host: '0.0.0.0',
    watch: {
      ignored: [
        '**/*.db',
        '**/*.db-wal',
        '**/*.db-shm',
        '**/*.db-journal',
        '**/scratch/**',
        '**/*.log',
        '**/*.txt',
        '**/*.pdf',
        '**/*.xlsx',
        '**/*.docx',
      ],
    },
    hmr: process.env.DISABLE_HMR !== 'true',
  },
});
