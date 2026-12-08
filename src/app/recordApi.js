export function base64ToArrayBuffer(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
}

/**
 * Client for the comparison-record store. The endpoints can be redirected to a third-party
 * service by passing a `base` URL, e.g. `createRecordApi({ base: 'https://records.example.com' })`.
 * The default is the same-origin `/api` prefix. A global default may be supplied once via
 * `window.__CONTRACT_DIFF_API__` (`{ recordBase?, headers? }`); an explicit `options` argument
 * wins over it.
 */
export function createRecordApi(options = {}) {
  const global = typeof window !== 'undefined' ? window.__CONTRACT_DIFF_API__ : null;
  const config = {
    base: '',
    headers: {},
    ...global,
    ...options,
  };
  // Base resolution: explicit `options.base` > global `recordBase` > global `base` > "/api".
  // `||` (not `??`) so an empty value falls back to "/api" instead of producing "/records…".
  const base = (config.base || config.recordBase || '/api').replace(/\/+$/, '');
  const headers = config.headers ?? {};

  const recordsUrl = (id = '') => `${base}/records${id ? `/${id}` : ''}`;

  const create = async (left, right) => {
    const form = new FormData();
    form.append('left', left, left.name);
    form.append('right', right, right.name);
    const response = await fetch(recordsUrl(), { method: 'POST', body: form, headers });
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
    return await response.json();
  };

  const list = async () => {
    const response = await fetch(recordsUrl(), { headers });
    if (!response.ok) return [];
    return await response.json();
  };

  const load = async (id) => {
    const response = await fetch(recordsUrl(id), { headers });
    if (!response.ok) return null;
    const data = await response.json();
    return {
      left: { name: data.left.name, bytes: base64ToArrayBuffer(data.left.bytes) },
      right: { name: data.right.name, bytes: base64ToArrayBuffer(data.right.bytes) },
    };
  };

  const remove = async (id) => {
    await fetch(recordsUrl(id), { method: 'DELETE', headers });
  };

  /**
   * Writes one side's current bytes back into a record's own directory, so edits made in the
   * compare view persist to this record's own directory (there is no shared side store).
   * Optional `meta` carries the freshly recomputed `similarity`/`stats` so the list page stays
   * in sync with the record's edited content.
   *
   * Optional `expect` enables the optimistic-lock guard: the write succeeds only if the
   * record's current bytes still match `expect`. On a mismatch the server answers 409 and this
   * throws an Error whose `latestBytes` field carries the server's current bytes, so callers
   * can surface a conflict-merge prompt.
   */
  const save = async (id, side, doc, meta, expect) => {
    const form = new FormData();
    form.append('file', new Blob([doc.bytes]), doc.name);
    form.append('name', doc.name);
    if (doc.originalBytes) form.append('original', new Blob([doc.originalBytes]));
    if (expect) form.append('expect', new Blob([expect]));
    if (meta) {
      if (meta.similarity) form.append('similarity', JSON.stringify(meta.similarity));
      if (meta.stats) form.append('stats', JSON.stringify(meta.stats));
    }
    const response = await fetch(`${base}/records/${id}/sides/${side}`, {
      method: 'POST',
      body: form,
      headers,
    });
    if (!response.ok) {
      let message = `HTTP ${response.status}`;
      let latestBytes;
      try {
        const body = await response.json();
        if (body.error) message = body.error;
        if (body.conflict && body.latestBytes) {
          latestBytes = base64ToArrayBuffer(body.latestBytes);
          message = 'conflict';
        }
      } catch {
        // Keep the status fallback.
      }
      const error = new Error(message);
      if (latestBytes) {
        error.latestBytes = latestBytes;
        error.isConflict = true;
      }
      throw error;
    }
  };

  return { create, list, load, remove, save };
}
