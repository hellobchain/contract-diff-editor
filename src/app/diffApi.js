/**
 * Client for a third-party / optional remote compare service. When enabled (`diffMode ===
 * 'remote'` via `window.__CONTRACT_DIFF_API__`), the frontend posts the left/right .docx bytes
 * to `POST <base>/diff` and renders the returned result instead of running the local engine.
 *
 * The backend must return a JSON structure identical to `computeScopedDiff`'s output:
 * `{ chunks, groups, leftToRight, rightToLeft, stats }`. Because the engine hands out
 * `leftToRight`/`rightToLeft` as Maps and hosts consume them as such, this client converts the
 * flat JSON objects back into Maps before handing the result onward.
 *
 * The default base is the same-origin `/api` prefix. A global default may be supplied once via
 * `window.__CONTRACT_DIFF_API__` (`{ base?, headers? }`); an explicit `options` argument wins.
 * Whether to use this remote service is decided in `mountApp` (diffMode) and carried in
 * `ctx.state.diffMode`, not here — this client is only concerned with issuing the request.
 */
export function createDiffApi(options = {}) {
  const global = typeof window !== 'undefined' ? window.__CONTRACT_DIFF_API__ : null;
  const config = {
    base: '',
    headers: {},
    ...global,
    ...options,
  };
  // `||` (not `??`) so an empty base falls back to "/api" instead of producing "/diff…".
  const base = (config.base || config.diffBase || '/api').replace(/\/+$/, '');
  const headers = config.headers ?? {};

  const objectToMap = (object) => new Map(Object.entries(object ?? {}));

  /**
   * Asks the backend to compare two .docx byte arrays. Returns a result shaped like
   * `computeScopedDiff`'s output, or throws when the request/render contract is unsatisfied.
   */
  const compare = async (leftBytes, rightBytes, options = {}) => {
    const form = new FormData();
    form.append('left', new Blob([leftBytes]), options.leftName ?? 'left.docx');
    form.append('right', new Blob([rightBytes]), options.rightName ?? 'right.docx');
    if (options.rules) form.append('rules', JSON.stringify(options.rules));
    if (typeof options.includeHeadersFooters === 'boolean') {
      form.append('includeHeadersFooters', String(options.includeHeadersFooters));
    }
    const response = await fetch(`${base}/diff`, { method: 'POST', body: form, headers });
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
    const data = await response.json();
    if (!data || !Array.isArray(data.chunks)) {
      throw new Error('Compare result is malformed: missing chunks');
    }
    return {
      chunks: data.chunks,
      groups: Array.isArray(data.groups) ? data.groups : [],
      leftToRight: objectToMap(data.leftToRight),
      rightToLeft: objectToMap(data.rightToLeft),
      stats: data.stats ?? {
        modified: 0,
        added: 0,
        deleted: 0,
        formatted: 0,
        total: data.chunks.length,
        groups: 0,
      },
    };
  };

  return { compare };
}
