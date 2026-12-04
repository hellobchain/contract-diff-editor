import type { Side } from '../diff/locate';

export interface StoredDoc {
  name: string;
  bytes: ArrayBuffer;
  originalBytes: ArrayBuffer;
}

export interface DocApi {
  save(side: Side, doc: StoredDoc): Promise<void>;
  load(side: Side): Promise<StoredDoc | null>;
  clear(side: Side): Promise<void>;
  /** Converts a legacy `.doc` to `.docx` on the server; throws on failure. */
  convert(file: File): Promise<ArrayBuffer>;
}

/**
 * Client for the server-side document store. Every call is best-effort: when the API is
 * unreachable (e.g. the app is served without the backend), it silently no-ops so the
 * comparison still works — only the cross-refresh persistence is lost.
 */
export function createDocApi(): DocApi {
  const save = async (side: Side, doc: StoredDoc): Promise<void> => {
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

  const load = async (side: Side): Promise<StoredDoc | null> => {
    try {
      const response = await fetch(`/api/docs/${side}`);
      if (!response.ok) return null;
      // A dev server (Vite) may fall back to index.html for unknown /api paths and still
      // answer 200. Only treat the response as a document when it is actually a .docx:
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

  const clear = async (side: Side): Promise<void> => {
    try {
      await fetch(`/api/docs/${side}`, { method: 'DELETE' });
    } catch {
      // Best-effort; ignore.
    }
  };

  const convert = async (file: File): Promise<ArrayBuffer> => {
    const form = new FormData();
    form.append('file', file, file.name);
    const response = await fetch('/api/convert', { method: 'POST', body: form });
    if (!response.ok) {
      let message = `HTTP ${response.status}`;
      try {
        const body = (await response.json()) as { error?: string };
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