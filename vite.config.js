import { defineConfig } from 'vite';

const API_TARGET = process.env.API_TARGET ?? 'http://127.0.0.1:8080';

export default defineConfig({
  server: {
    proxy: {
      // Forward document-store and task API calls to the Node backend so uploaded
      // documents survive a refresh. The backend is started separately (`npm run server`).
      '/api': { target: API_TARGET, changeOrigin: true },
    },
  },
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
