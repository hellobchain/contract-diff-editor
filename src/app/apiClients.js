import { createDiffApi } from './diffApi.js';
import { createDocApi } from './docApi.js';
import { createDocumentApi } from './documentApi.js';
import { createRecordApi } from './recordApi.js';

/**
 * Resolves the record/doc/diff data-service clients for one mounted instance.
 *
 * Priority, highest first:
 *  1. `config.api` — host-built clients, used as-is (no base/headers derivation needed).
 *  2. per-instance `config.{recordBase,docBase,diffBase,base,headers}` passed into the default
 *     clients; the clients themselves fall back to the global `window.__CONTRACT_DIFF_API__`
 *     and finally to the same-origin `/api` prefix.
 *
 * `config` is the `ctx.apiConfig` built in `mountApp`. Keeping the lookup here (instead of
 * splitting it across `actions.js` and `app.js`) makes both entry paths agree on precedence.
 */
export function createApiClients(config = {}) {
  const fromOptions = {
    base: config.base,
    recordBase: config.recordBase,
    docBase: config.docBase,
    diffBase: config.diffBase,
    headers: config.headers,
  };
  return {
    record: config.api?.record ?? createRecordApi(fromOptions),
    doc: config.api?.doc ?? createDocApi(fromOptions),
    diff: config.api?.diff ?? createDiffApi(fromOptions),
    documents: config.api?.documents ?? createDocumentApi(fromOptions),
  };
}
