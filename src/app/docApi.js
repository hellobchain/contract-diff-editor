/**
 * Client for the server-side document store. Every call is best-effort: when the API is
 * unreachable (e.g. the app is served without the backend), it silently no-ops so the
 * comparison still works — only the cross-refresh persistence is lost.
 */
export function createDocApi() {
  const save = async (side, doc) => {
    try {
      const form = new FormData();
      form.append('file', new Blob([doc.bytes]), doc.name);
      form.append('name', doc.name);
      form.append('original', new Blob([doc.originalBytes]));
      await fetch(`/api/docs/${side}`, { method: 'POST', body: form });
    } catch {
      // Best-effort; ignore.
    }
  };

  const load = async (side) => {
    try {
      const response = await fetch(`/api/docs/${side}`);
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
      await fetch(`/api/docs/${side}`, { method: 'DELETE' });
    } catch {
      // Best-effort; ignore.
    }
  };

  const convert = async (file) => {
    const form = new FormData();
    form.append('file', file, file.name);
    const response = await fetch('/api/convert', { method: 'POST', body: form });
    if (!response.ok) {
      let message = `HTTP ${response.status}`;
      try {
        const body = (await response.json()) as { error? };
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