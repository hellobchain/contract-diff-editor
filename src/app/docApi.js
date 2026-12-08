/**
 * Client for the server-side `.doc` → `.docx` conversion. This is the only remaining doc-level
 * endpoint: side documents and records persist exclusively through the record store
 * (`/records`), so every comparison session belongs to a personal record — there is no shared
 * `/sides` store anymore.
 *
 * The endpoint can be redirected to a third-party service by passing a `base` URL, e.g.
 * `createDocApi({ base: 'https://store.example.com' })`. The default is the same-origin `/api`
 * prefix. A global default may be supplied once via `window.__CONTRACT_DIFF_API__`
 * (`{ docBase?, recordBase?, headers? }`); an explicit `options` argument wins over it.
 */
export function createDocApi(options = {}) {
  const global = typeof window !== 'undefined' ? window.__CONTRACT_DIFF_API__ : null;
  const config = {
    base: '',
    headers: {},
    ...global,
    ...options,
  };
  // Base resolution: explicit `options.base` > global `docBase` > global `base` > "/api".
  // `||` (not `??`) so an empty value falls back to "/api" instead of producing "/convert-docx…".
  const base = (config.base || config.docBase || '/api').replace(/\/+$/, '');
  const headers = config.headers ?? {};

  const convert = async (file) => {
    const form = new FormData();
    form.append('file', file, file.name);
    const response = await fetch(`${base}/convert-docx`, { method: 'POST', body: form, headers });
    if (!response.ok) {
      let message = `HTTP ${response.status}`;
      try {
        const body = await response.json();
        if (body.error) message = body.error;
      } catch {
        // Keep the status fallback.
      }
      throw new Error(message);
    }
    return response.arrayBuffer();
  };

  /** Exports a `.docx` file to PDF via the server (LibreOffice). Returns the PDF bytes. */
  const exportPdf = async (file) => {
    const form = new FormData();
    form.append('file', file, file.name);
    const response = await fetch(`${base}/export-pdf`, { method: 'POST', body: form, headers });
    if (!response.ok) {
      let message = `HTTP ${response.status}`;
      try {
        const body = await response.json();
        if (body.error) message = body.error;
      } catch {
        // Keep the status fallback.
      }
      throw new Error(message);
    }
    return response.arrayBuffer();
  };

  return { convert, exportPdf };
}
