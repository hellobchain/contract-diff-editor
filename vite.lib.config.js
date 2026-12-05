import { defineConfig } from 'vite';

/**
 * Library build for third-party embedding. Produces a standalone ESM bundle of the public
 * entry (`src/index.js`) under `dist-lib/`, so a host can `npm i contract-diff-editor` and
 * `import { mountApp } from 'contract-diff-editor'` without coupling to this repo's source
 * tree or its app-side Vite pipeline.
 *
 * Node commonJS deps are externalised and shared with the host instead of being bundled, so
 * the library ships only its own logic. `@docx-editor.dev/core` is kept external and loaded
 * through its dynamic import as in the app; the host installs it transitively via this
 * package's `dependencies`.
 *
 * Keep this file separate from `vite.config.js`: the app build keeps its aggressive code
 * splitting and bundle-budget gate, which do not apply to a library output.
 */
export default defineConfig({
  build: {
    outDir: 'dist-lib',
    emptyOutDir: true,
    // The library has no static assets; don't copy the app's public/ (favicon etc.) into it.
    copyPublicDir: false,
    lib: {
      // Only the side-effect-free public entry is exported; the docx-editor core is pulled
      // in lazily by the diff engine at runtime, never at import time.
      entry: 'src/index.js',
      formats: ['es'],
      fileName: () => 'contract-diff-editor.js',
    },
    rollupOptions: {
      // The source imports `@docx-editor.dev/core` and its subpaths (`/store`, `/editor`, and
      // `/styles/*`). A bare-string external only matches the exact id, so the subpath imports
      // would otherwise pull the entire core into the library. Use a RegExp so every core
      // specifier (and the shared textual deps) stays external and is reused from the host's
      // install of this package's `dependencies`. Note: Rolldown's `external` accepts only
      // string or RegExp (no predicate function), hence the regex over the specifier.
      external: [/^@docx-editor\.dev\/core(?:\/|$)/, 'diff', 'string-similarity-js'],
      output: {
        preserveModules: false,
      },
    },
  },
});
