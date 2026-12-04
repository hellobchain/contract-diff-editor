export type Route =
  | { name: 'upload' }
  | { name: 'records' }
  | { name: 'compare'; id: string };

export function parseHash(hash: string): Route {
  const path = hash.replace(/^#/, '') || '/';
  const segments = path.split('/').filter(Boolean);
  if (segments[0] === 'records') return { name: 'records' };
  if (segments[0] === 'compare' && segments[1]) return { name: 'compare', id: segments[1] };
  return { name: 'upload' };
}

export function navigate(route: Route): void {
  const hash =
    route.name === 'records'
      ? '#/records'
      : route.name === 'compare'
        ? `#/compare/${route.id}`
        : '#/upload';
  if (window.location.hash === hash) {
    // Same route; force a re-render.
    window.dispatchEvent(new HashChangeEvent('hashchange'));
  } else {
    window.location.hash = hash;
  }
}

export interface Router {
  root: HTMLElement;
  destroy(): void;
}

/**
 * Minimal hash router that swaps between the upload, records and compare views. The
 * compare view mounts the full comparison app and tears it down on navigation away.
 */
export function createRouter(root: HTMLElement): Router {
  // Start with a sentinel route so the first render always mounts the current page.
  let current: Route = { name: 'upload' };
  let firstRender = true;
  let app: { destroy(): void } | null = null;
  let view: HTMLElement | null = null;

  const render = async (): Promise<void> => {
    const next = parseHash(window.location.hash);
    if (!firstRender && next.name === current.name && next.name !== 'compare') return;
    firstRender = false;
    current = next;

    if (app) {
      app.destroy();
      app = null;
    }
    if (view) view.remove();

    if (current.name === 'compare') {
      const { mountCompare } = await import('./compare');
      view = document.createElement('div');
      view.className = 'page page--compare';
      root.replaceChildren(view);
      app = mountCompare(view, current.id);
      return;
    }

    if (current.name === 'records') {
      const { mountRecords } = await import('./records');
      view = document.createElement('div');
      view.className = 'page page--records';
      root.replaceChildren(view);
      await mountRecords(view);
      return;
    }

    const { mountUpload } = await import('./upload');
    view = document.createElement('div');
    view.className = 'page page--upload';
    root.replaceChildren(view);
    await mountUpload(view);
  };

  const onHashChange = (): void => {
    void render();
  };
  window.addEventListener('hashchange', onHashChange);
  void render();

  return {
    root,
    destroy(): void {
      window.removeEventListener('hashchange', onHashChange);
      if (app) app.destroy();
      if (view) view.remove();
    },
  };
}