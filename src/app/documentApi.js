import { base64ToArrayBuffer } from './recordApi.js';

/**
 * Client for the single-document store (a `type:'doc'` entry that only owns the `left` side).
 * The endpoints can be redirected by passing a `base` URL; the default is the same-origin
 * `/api` prefix, and a global default may be supplied once via `window.__CONTRACT_DIFF_API__`.
 */
export function createDocumentApi(options = {}) {
  const global = typeof window !== 'undefined' ? window.__CONTRACT_DIFF_API__ : null;
  const config = {
    base: '',
    headers: {},
    ...global,
    ...options,
  };
  // Same resolution rules as the record client, so both stores agree on the endpoint.
  const base = (config.base || config.recordBase || '/api').replace(/\/+$/, '');
  const headers = config.headers ?? {};

  const documentsUrl = (id = '') => `${base}/documents${id ? `/${id}` : ''}`;

  const create = async (bytes, name) => {
    const form = new FormData();
    form.append('file', new Blob([bytes]), name);
    form.append('name', name);
    const response = await fetch(documentsUrl(), { method: 'POST', body: form, headers });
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
    const response = await fetch(documentsUrl(), { headers });
    if (!response.ok) return [];
    return await response.json();
  };

  const load = async (id) => {
    const response = await fetch(documentsUrl(id), { headers });
    if (!response.ok) return null;
    const data = await response.json();
    return {
      left: { name: data.left.name, bytes: base64ToArrayBuffer(data.left.bytes) },
    };
  };

  const remove = async (id) => {
    await fetch(documentsUrl(id), { method: 'DELETE', headers });
  };

  const listTemplates = async () => {
    const response = await fetch(`${base}/documents/templates`, { headers });
    if (!response.ok) return [];
    return await response.json();
  };

  /** Creates a standalone document from a stored template by id. */
  const createFromTemplate = async (id) => {
    const response = await fetch(`${base}/documents/templates/${id}/use`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: '{}',
    });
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

  /** Uploads a new template (docx bytes) with optional category/description. */
  const uploadTemplate = async (bytes, name, category, description) => {
    const form = new FormData();
    form.append('file', new Blob([bytes]), name);
    if (category) form.append('category', category);
    if (description) form.append('description', description);
    const response = await fetch(`${base}/documents/templates`, {
      method: 'POST',
      body: form,
      headers,
    });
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

  const deleteTemplate = async (id) => {
    await fetch(`${base}/documents/templates/${id}`, { method: 'DELETE', headers });
  };

  /**
   * Builds a compare record from a stored document (left) and an uploaded "other" version
   * (right), returning the new compare record's meta.
   */
  const startCompare = async (id, rightBytes, rightName) => {
    const form = new FormData();
    form.append('right', new Blob([rightBytes]), rightName);
    form.append('name', rightName);
    const response = await fetch(`${base}/documents/${id}/compare`, {
      method: 'POST',
      body: form,
      headers,
    });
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

  const listVersions = async (id) => {
    const response = await fetch(`${base}/documents/${id}/versions`, { headers });
    if (!response.ok) return [];
    return await response.json();
  };

  /** Records a snapshot of the given bytes as a new version, returning the version list. */
  const snapshotVersion = async (id, bytes, name, note) => {
    const form = new FormData();
    form.append('file', new Blob([bytes]), name);
    if (note) form.append('note', note);
    const response = await fetch(`${base}/documents/${id}/versions`, {
      method: 'POST',
      body: form,
      headers,
    });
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

  /** Restores a document to a stored snapshot, overwriting its current bytes. */
  const restoreVersion = async (id, versionId) => {
    const response = await fetch(`${base}/documents/${id}/restore/${versionId}`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: '{}',
    });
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

  /**
   * Builds a compare record between the document's current bytes and a stored snapshot,
   * returning the new compare record's meta (for the dual-pane diff view).
   */
  const diffVersion = async (id, versionId) => {
    const response = await fetch(`${base}/documents/${id}/diff/${versionId}`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: '{}',
    });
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

  return {
    create,
    list,
    load,
    remove,
    listTemplates,
    createFromTemplate,
    uploadTemplate,
    deleteTemplate,
    startCompare,
    listVersions,
    snapshotVersion,
    restoreVersion,
    diffVersion,
  };
}