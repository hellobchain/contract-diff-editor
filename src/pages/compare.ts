import { mountApp } from '../app/app';
import { navigate } from './router';

const ICON_BACK = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M19 12H5"/>
    <path d="M12 19l-7-7 7-7"/>
  </svg>`;

/**
 * Compare page: mounts the full comparison app for a stored record. The app loads the
 * record's left/right documents via `recordId` and tears down on navigation away.
 */
export function mountCompare(root: HTMLElement, recordId: string): { destroy(): void } {
  const back = document.createElement('button');
  back.className = 'compare-back';
  back.innerHTML = `${ICON_BACK}<span>返回列表</span>`;
  back.addEventListener('click', () => navigate({ name: 'records' }));

  const topbar = document.createElement('div');
  topbar.className = 'compare-topbar';
  topbar.append(back);

  const appHost = document.createElement('div');
  appHost.className = 'compare-app';
  root.append(topbar, appHost);

  const app = mountApp(appHost, { recordId });

  return {
    destroy(): void {
      app.destroy();
      topbar.remove();
      appHost.remove();
    },
  };
}