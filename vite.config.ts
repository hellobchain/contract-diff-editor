import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
  build: {
    // docx-editor's core must stay in one chunk: splitting it across chunks breaks
    // module initialization order at runtime. App code and other vendors are split below.
    chunkSizeWarningLimit: 6_500,
    rolldownOptions: {
      output: {
        codeSplitting: {
          groups: [
            {
              // Vite's preload helper is imported by the entry; keep it out of the
              // docx-editor chunk or the entry would statically pull 6 MB again.
              name: 'vite-preload',
              test: /preload-helper/,
              priority: 50,
            },
            {
              name: 'docx-editor',
              test: /node_modules[\\/]@docx-editor\.dev[\\/]/,
              priority: 30,
            },
            {
              name: 'react-vendor',
              test: /node_modules[\\/](react|react-dom|scheduler)[\\/]/,
              priority: 40,
            },
            {
              name: 'diff-engine',
              test: /node_modules[\\/](diff|string-similarity-js)[\\/]/,
              priority: 20,
            },
            { name: 'vendor', test: /node_modules[\\/]/, priority: 10 },
          ],
        },
      },
    },
  },
});
