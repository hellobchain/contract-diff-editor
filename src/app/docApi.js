/**
 * Client for the server-side document store. Every call is best-effort: when the API is
 * unreachable (e.g. the app is served without the backend), it silently no-ops so the
 * comparison still works — only the cross-refresh persistence is lost.
 *
 * The endpoints can be redirected to a third-party service by passing a `base` URL, e.g.
 * `createDocApi({ base: 'https://store.example.com' })`. The default is the same-origin
 * `/api` prefix. A global default may be supplied once via `window.__CONTRACT_DIFF_API__`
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
  // `||` (not `??`) so an empty value falls back to "/api" instead of producing "/sides…".
  const base = (config.base || config.docBase || '/api').replace(/\/+$/, '');
  const headers = config.headers ?? {};

  const docUrl = (side) => `${base}/sides/${side}`;

  const save = async (side, doc) => {
    try {
      const form = new FormData();
      form.append('file', new Blob([doc.bytes]), doc.name);
      form.append('name', doc.name);
      form.append('original', new Blob([doc.originalBytes]));
      await fetch(docUrl(side), { method: 'POST', body: form, headers });
    } catch {
      // Best-effort; ignore.
    }
  };

  const load = async (side) => {
    try {
      const response = await fetch(docUrl(side), { headers });
      if (!response.ok) return null;
      // A dev server (Vite) may fall back to index.html for unknown /api paths and still
      // answer 200. Only treat the response document when it is actually a .docx:
      // either the server's Content-Type or the ZIP magic bytes ("PK") must match.
      const contentType = response.headers.get('Content-Type') ?? '';
      if (!contentType.includes('wordprocessingml')) {
        const bytes = await response.arrayBuffer();
        const head = new Uint8Array(bytes, 0, 2);
        if (head[0] !== 0x50 || head[1] !== 0x4b) return null;
        const name = decodeURIComponent(response.headers.get('X-Doc-Name') ?? 'document.docx');
        return { name, bytes, originalBytes: bytes };
      }
      const name = decodeURIComponent(response.headers.get('X-Doc-Name') ?? 'document.docx');
      const bytes = await response.arrayBuffer();
      return { name, bytes, originalBytes: bytes };
    } catch {
      return null;
    }
  };

  const clear = async (side) => {
    try {
      await fetch(docUrl(side), { method: 'DELETE', headers });
    } catch {
      // Best-effort; ignore.
    }
  };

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

  return { save, load, clear, convert };
}