import { mountApp } from '../app/app.js';
import { createDocumentApi } from '../app/documentApi.js';
import { buildOutline } from '../docx/outline.js';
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

const ICON_OUTLINE = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M4 6h16M4 12h16M4 18h16"/>
    <path d="M8 6v0M8 12v0M8 18v0"/>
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

  // If another session saved this document before we did, surface a conflict and let the user
  // reconcile "my edits" against the server copy (keep / adopt / re-base).
  app.on('conflict', (payload) => {
    openConflictDialog(app, payload);
  });

  const outlineBtn = document.createElement('button');
  outlineBtn.className = 'compare-back';
  outlineBtn.innerHTML = `${ICON_OUTLINE}<span>大纲</span>`;
  outlineBtn.addEventListener('click', () => {
    void openOutlineDialog({ documents: createDocumentApi(), docId: recordId, app });
  });
  topbar.append(outlineBtn);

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

async function openOutlineDialog({ documents, docId, app }) {
  const overlay = document.createElement('div');
  overlay.className = 'version-overlay';

  const dialog = document.createElement('div');
  dialog.className = 'version-dialog outline-dialog';
  dialog.setAttribute('role', 'dialog');
  dialog.setAttribute('aria-modal', 'true');

  const head = document.createElement('div');
  head.className = 'version-dialog__head';
  const title = document.createElement('h3');
  title.textContent = '文档大纲';
  const close = document.createElement('button');
  close.className = 'version-dialog__close';
  close.textContent = '×';
  close.setAttribute('aria-label', '关闭');
  close.addEventListener('click', () => overlay.remove());
  head.append(title, close);

  const status = document.createElement('p');
  status.className = 'records-status';
  status.setAttribute('role', 'status');

  const list = document.createElement('div');
  list.className = 'version-list';

  dialog.append(head, status, list);
  overlay.append(dialog);
  document.body.append(overlay);

  overlay.addEventListener('click', (event) => {
    if (event.target === overlay) overlay.remove();
  });

  status.textContent = '加载中…';
  const loaded = await documents.load(docId);
  status.textContent = '';
  if (!loaded?.left) {
    const empty = document.createElement('p');
    empty.className = 'version-empty';
    empty.textContent = '无法读取文档内容。';
    list.append(empty);
    return;
  }

  const { outline } = buildOutline(loaded.left.bytes);
  if (outline.length === 0) {
    const empty = document.createElement('p');
    empty.className = 'version-empty';
    empty.textContent = '未检测到标题段落（Heading/标题 样式或大纲级别）。';
    list.append(empty);
    return;
  }

  for (const item of outline) {
    const row = document.createElement('button');
    row.className = 'outline-row';
    row.style.paddingLeft = `${12 + (item.level - 1) * 16}px`;
    row.textContent = item.text;
    row.title = item.text;
    row.addEventListener('click', () => {
      app.locateByBlockId(item.blockId, { side: 'left' });
      overlay.remove();
    });
    list.append(row);
  }
}

const KIND_LABEL = { modified: '修改', added: '新增', deleted: '删除' };

/**
 * Renders an optimistic-lock conflict prompt offering three resolutions. `latestBytes` (an
 * ArrayBuffer, the server's current copy) is passed back to `app.resolveConflict` so the chosen
 * action is applied inside the app's editor state.
 */
function openConflictDialog(app, payload) {
  const { side, latestBytes, summary } = payload;
  const overlay = document.createElement('div');
  overlay.className = 'version-overlay';

  const dialog = document.createElement('div');
  dialog.className = 'version-dialog conflict-dialog';
  dialog.setAttribute('role', 'alertdialog');
  dialog.setAttribute('aria-modal', 'true');

  const head = document.createElement('div');
  head.className = 'version-dialog__head';
  const title = document.createElement('h3');
  title.textContent = '保存冲突';
  head.append(title);

  const body = document.createElement('div');
  body.className = 'version-dialog__body';
  const intro = document.createElement('p');
  intro.className = 'version-empty';
  intro.textContent =
    '该文档已被他人保存了新版本。以下列出你本地编辑与服务端版本之间的差异，请选择如何处理。';

  // Compact per-chunk summary so the user can judge the scale/gist of the conflict.
  let changed = null;
  if (summary?.chunks?.length) {
    const list = document.createElement('ul');
    list.className = 'conflict-list';
    for (const chunk of summary.chunks.slice(0, 20)) {
      const li = document.createElement('li');
      const kind = document.createElement('span');
      kind.className = `conflict-kind conflict-kind--${chunk.kind}`;
      kind.textContent = KIND_LABEL[chunk.kind] ?? chunk.kind;
      const text = chunk.kind === 'deleted' ? chunk.left : chunk.right;
      const textEl = document.createElement('span');
      textEl.className = 'conflict-text';
      textEl.textContent = (text ?? '').slice(0, 80);
      li.append(kind, textEl);
      list.append(li);
    }
    changed = list;
  }
  if (summary && !pathSummary(summary)) {
    const empty = document.createElement('p');
    empty.className = 'version-empty';
    empty.textContent = '本地编辑与服务端版本内容一致，仅在保存基准上存在差异。';
    changed = empty;
  }

  const actions = document.createElement('div');
  actions.className = 'conflict-actions';

  const adopt = document.createElement('button');
  adopt.className = 'home-doc-row__action conflict-adopt';
  adopt.textContent = '采用服务端版本';
  adopt.addEventListener('click', () => {
    void app.resolveConflict(side, 'adopt', latestBytes);
    overlay.remove();
  });

  const baseline = document.createElement('button');
  baseline.className = 'home-doc-row__action';
  baseline.textContent = '以服务端为基准继续编辑';
  baseline.addEventListener('click', () => {
    void app.resolveConflict(side, 'baseline', latestBytes);
    overlay.remove();
  });

  const keep = document.createElement('button');
  keep.className = 'home-doc-row__action conflict-keep';
  keep.textContent = '保留本地，强制覆盖';
  keep.addEventListener('click', () => {
    void app.resolveConflict(side, 'keep', latestBytes);
    overlay.remove();
  });

  actions.append(adopt, baseline, keep);

  body.append(intro, changed ?? '', actions);
  dialog.append(head, body);
  overlay.append(dialog);
  document.body.append(overlay);

  overlay.addEventListener('click', (event) => {
    if (event.target === overlay) overlay.remove();
  });
}

function pathSummary(summary) {
  return summary?.stats && (summary.stats.modified > 0 || summary.stats.added > 0 || summary.stats.deleted > 0);
}