export function parseHash(hash) {
  const path = hash.replace(/^#/, '') || '/';
  const segments = path.split('/').filter(Boolean);
  if (segments[0] === 'records') return { name: 'records' };
  if (segments[0] === 'compare' && segments[1]) return { name: 'compare', id: segments[1] };
  if (segments[0] === 'doc' && segments[1]) return { name: 'doc', id: segments[1] };
  if (segments[0] === 'home' || segments.length === 0) return { name: 'home' };
  return { name: 'upload' };
}

export function navigate(route) {
  const hash =
    route.name === 'records'
      ? '#/records'
      : route.name === 'compare'
        ? `#/compare/${route.id}`
        : route.name === 'doc'
          ? `#/doc/${route.id}`
          : route.name === 'home'
            ? '#/home'
            : '#/upload';
  if (window.location.hash === hash) {
    // Same route; force a re-render.
    window.dispatchEvent(new HashChangeEvent('hashchange'));
  } else {
    window.location.hash = hash;
  }
}

/**
 * Minimal hash router that swaps between the home, upload, records, doc-edit and compare
 * views. Both the compare and doc-edit views mount the full comparison app (in compare and
 * edit mode respectively) and tear it down on navigation away.
 */
export function createRouter(root) {
  // Start with a sentinel route so the first render always mounts the current page.
  let current = { name: 'home' };
  let firstRender = true;
  let app = null;
  let view = null;

  const render = async () => {
    const next = parseHash(window.location.hash);
    if (!firstRender && next.name === current.name && next.name !== 'compare' && next.name !== 'doc') {
      return;
    }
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

    if (current.name === 'doc') {
      const { mountDoc } = await import('./doc');
      view = document.createElement('div');
      view.className = 'page page--doc';
      root.replaceChildren(view);
      app = mountDoc(view, current.id);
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

    if (current.name === 'home') {
      const { mountHome } = await import('./home');
      view = document.createElement('div');
      view.className = 'page page--home';
      root.replaceChildren(view);
      await mountHome(view);
      return;
    }

    const { mountUpload } = await import('./upload');
    view = document.createElement('div');
    view.className = 'page page--upload';
    root.replaceChildren(view);
    await mountUpload(view);
  };

  const onHashChange = () => {
    void render();
  };
  window.addEventListener('hashchange', onHashChange);
  void render();

  return {
    root,
    destroy() {
      window.removeEventListener('hashchange', onHashChange);
      if (app) app.destroy();
      if (view) view.remove();
    },
  };
}
