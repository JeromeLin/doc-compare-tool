import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';

export default defineConfig({
  // Keep production assets relative so dist can be hosted at any sub-path.
  base: './',
  plugins: [react(), tailwindcss()],
  worker: {
    format: 'es',
  },
});
