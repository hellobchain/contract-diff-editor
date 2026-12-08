import { mountApp } from '../app/app.js';
import { createDocumentApi } from '../app/documentApi.js';
import { navigate } from './router.js';
import { openVersionDialog } from './versionDialog.js';

const ICON_BACK = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M19 12H5"/>
    <path d="M12 19l-7-7 7-7"/>
  </svg>`;

const ICON_HISTORY = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M3 12a9 9 0 1 0 3-6.7L3 8"/>
    <path d="M3 3v5h5"/>
    <path d="M12 7v5l3 2"/>
  </svg>`;

/**
 * Document edit page: mounts the single-document app in `edit` mode for a stored document.
 * The app loads the document's left side via `recordId` and tears down on navigation away.
 */
export function mountDoc(root, recordId) {
  const back = document.createElement('button');
  back.className = 'compare-back';
  back.innerHTML = `${ICON_BACK}<span>文件管理</span>`;
  back.addEventListener('click', () => navigate({ name: 'home' }));

  const versionsBtn = document.createElement('button');
  versionsBtn.className = 'compare-back';
  versionsBtn.innerHTML = `${ICON_HISTORY}<span>历史版本</span>`;
  versionsBtn.addEventListener('click', () => {
    void openVersionDialog({
      documents: createDocumentApi(),
      docId: recordId,
      onRestored: () => navigate({ name: 'doc', id: recordId, ts: Date.now() }),
    });
  });

  const topbar = document.createElement('div');
  topbar.className = 'compare-topbar';
  topbar.append(back, versionsBtn);

  const appHost = document.createElement('div');
  appHost.className = 'compare-app';
  root.append(topbar, appHost);

  const app = mountApp(appHost, { mode: 'edit', recordId });

  // Expose the embed API when running in dev / e2e so integrations can be verified.
  if (import.meta.env.DEV || import.meta.env.VITE_E2E === '1') {
    window.__cdApp = app;
  }

  return {
    destroy() {
      app.destroy();
      topbar.remove();
      appHost.remove();
    },
  };
}