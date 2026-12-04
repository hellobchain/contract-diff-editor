/**
 * Public entry for host projects. Side-effect free: no styles are imported here, so the
 * host decides when to pull in `styles.css` (and optionally `page.css`).
 */
export { mountApp } from './app/app.js';
