/**
 * Public entry for host projects. Side-effect free: no styles are imported here, so the
 * host decides when to pull in `styles.css` (and optionally `page.css`).
 */
export { mountApp } from './app/app.js';
export { createRecordApi } from './app/recordApi.js';
export { createDocApi } from './app/docApi.js';
export { createDiffApi } from './app/diffApi.js';
