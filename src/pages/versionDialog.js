import { navigate } from './router.js';

/**
 * Shared "历史版本" dialog for a single document. Lists stored snapshots with actions to
 * diff the current bytes against a version (opens the compare view) or restore to it.
 * `onRestored` is called after a successful restore so the caller can refresh its view.
 */
export async function openVersionDialog({ documents, docId, onRestored }) {
  const overlay = document.createElement('div');
  overlay.className = 'version-overlay';

  const dialog = document.createElement('div');
  dialog.className = 'version-dialog';
  dialog.setAttribute('role', 'dialog');
  dialog.setAttribute('aria-modal', 'true');

  const head = document.createElement('div');
  head.className = 'version-dialog__head';
  const title = document.createElement('h3');
  title.textContent = '历史版本';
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
  const versions = await documents.listVersions(docId);
  status.textContent = '';

  if (versions.length === 0) {
    const empty = document.createElement('p');
    empty.className = 'version-empty';
    empty.textContent = '还没有历史版本。保存文档时若内容有变化，会自动生成版本快照。';
    list.append(empty);
    return;
  }

  for (const version of versions) {
    const row = document.createElement('div');
    row.className = 'version-row';

    const info = document.createElement('div');
    info.className = 'version-row__info';
    const time = document.createElement('span');
    time.className = 'version-row__time';
    time.textContent = formatTime(version.createdAt);
    const note = document.createElement('span');
    note.className = 'version-row__note';
    note.textContent = version.note || '自动快照';
    info.append(time, note);

    const actions = document.createElement('div');
    actions.className = 'version-row__actions';

    const diffBtn = document.createElement('button');
    diffBtn.className = 'home-doc-row__action';
    diffBtn.textContent = '与当前对比';
    diffBtn.addEventListener('click', async () => {
      diffBtn.disabled = true;
      try {
        const meta = await documents.diffVersion(docId, version.id);
        overlay.remove();
        navigate({ name: 'compare', id: meta.id });
      } catch (error) {
        status.textContent = `对比失败：${error.message}`;
        diffBtn.disabled = false;
      }
    });

    const restoreBtn = document.createElement('button');
    restoreBtn.className = 'home-doc-row__action';
    restoreBtn.textContent = '回退到此版本';
    restoreBtn.addEventListener('click', async () => {
      restoreBtn.disabled = true;
      try {
        await documents.restoreVersion(docId, version.id);
        overlay.remove();
        onRestored?.(version.id);
      } catch (error) {
        status.textContent = `回退失败：${error.message}`;
        restoreBtn.disabled = false;
      }
    });

    actions.append(diffBtn, restoreBtn);
    row.append(info, actions);
    list.append(row);
  }
}

function formatTime(iso) {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso;
  const pad = (n) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
}