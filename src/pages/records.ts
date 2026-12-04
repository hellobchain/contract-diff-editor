import { createRecordApi, type RecordMeta } from '../app/recordApi';
import { navigate } from './router';

const ICON_MARK = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M12 3l7 3v5c0 4.5-3 8.5-7 10-4-1.5-7-5.5-7-10V6z"/>
    <path d="M9 12l2 2 4-4"/>
  </svg>`;

const ICON_EMPTY = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
    <path d="M14 2v6h6"/>
    <path d="M9 13h6M9 17h6"/>
  </svg>`;

/**
 * Records page: lists all comparison records with file names, time, similarity and diff
 * stats. Clicking a row opens the compare view for that record.
 */
export async function mountRecords(root: HTMLElement): Promise<void> {
  const header = document.createElement('div');
  header.className = 'records-header';
  const titleBlock = document.createElement('div');
  const title = document.createElement('h2');
  title.className = 'records-title';
  title.textContent = '合同比对记录';
  const subtitle = document.createElement('p');
  subtitle.className = 'records-subtitle';
  subtitle.textContent = '查看历史比对结果，点击任意记录进入详情';
  titleBlock.append(title, subtitle);
  const uploadBtn = document.createElement('button');
  uploadBtn.className = 'primary';
  uploadBtn.textContent = '新建比对';
  uploadBtn.addEventListener('click', () => navigate({ name: 'upload' }));
  header.append(titleBlock, uploadBtn);

  const status = document.createElement('p');
  status.className = 'records-status';
  status.setAttribute('role', 'status');

  const listEl = document.createElement('div');
  listEl.className = 'records-list';

  const body = document.createElement('div');
  body.className = 'records-body';
  body.append(header, status, listEl);

  const page = document.createElement('div');
  page.className = 'page page--records';
  page.append(pageHead(), body);
  root.replaceChildren(page);

  status.textContent = '加载中…';
  const records = await createRecordApi().list();
  status.textContent = '';

  if (records.length === 0) {
    const empty = document.createElement('div');
    empty.className = 'records-empty';
    const icon = document.createElement('span');
    icon.className = 'records-empty__icon';
    icon.innerHTML = ICON_EMPTY;
    const emptyTitle = document.createElement('p');
    emptyTitle.className = 'records-empty__title';
    emptyTitle.textContent = '还没有比对记录';
    const emptyText = document.createElement('p');
    emptyText.className = 'records-empty__text';
    emptyText.textContent = '点击右上角"新建比对"，上传旧版与新版合同，即可开始第一次差异比对。';
    empty.append(icon, emptyTitle, emptyText);
    listEl.append(empty);
    return;
  }

  const wrap = document.createElement('div');
  wrap.className = 'records-table-wrap';
  const table = document.createElement('table');
  table.className = 'records-table';
  const thead = document.createElement('thead');
  thead.innerHTML =
    '<tr><th>左侧文件</th><th>右侧文件</th><th>上传时间</th><th>相似度</th><th>差异</th></tr>';
  table.append(thead);
  const tbody = document.createElement('tbody');
  for (const record of records) {
    tbody.append(row(record));
  }
  table.append(tbody);
  wrap.append(table);
  listEl.append(wrap);
}

function pageHead(): HTMLElement {
  const mark = document.createElement('span');
  mark.className = 'page-head__mark';
  mark.innerHTML = ICON_MARK;
  const title = document.createElement('h1');
  title.className = 'page-head__title';
  title.textContent = '合同差异性比对';
  const subtitle = document.createElement('p');
  subtitle.className = 'page-head__subtitle';
  subtitle.textContent = '双屏 DOCX 对照 · 差异定位 · 接受/拒绝闭环';
  const text = document.createElement('div');
  text.append(title, subtitle);
  const head = document.createElement('header');
  head.className = 'page-head';
  head.append(mark, text);
  return head;
}

function row(record: RecordMeta): HTMLTableRowElement {
  const tr = document.createElement('tr');
  tr.className = 'records-row';
  tr.tabIndex = 0;
  tr.addEventListener('click', () => navigate({ name: 'compare', id: record.id }));
  tr.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') navigate({ name: 'compare', id: record.id });
  });

  const left = document.createElement('td');
  left.textContent = record.leftName;
  const right = document.createElement('td');
  right.textContent = record.rightName;
  const time = document.createElement('td');
  time.className = 'records-time';
  time.textContent = formatTime(record.createdAt);

  const similarity = document.createElement('td');
  const ratio = record.similarity?.ratio ?? null;
  if (ratio !== null) {
    const sim = document.createElement('span');
    sim.className = 'records-similarity';
    const bar = document.createElement('span');
    bar.className = 'records-similarity__bar';
    const fill = document.createElement('span');
    fill.className = 'records-similarity__fill';
    fill.style.width = `${Math.round(ratio * 100)}%`;
    bar.append(fill);
    const value = document.createElement('span');
    value.textContent = `${(ratio * 100).toFixed(1)}%`;
    sim.append(bar, value);
    similarity.append(sim);
  } else {
    similarity.textContent = '—';
  }

  const stats = document.createElement('td');
  stats.className = 'records-stats';
  stats.textContent = record.stats
    ? `修改 ${record.stats.modified} · 新增 ${record.stats.added} · 删除 ${record.stats.deleted}`
    : '—';

  tr.append(left, right, time, similarity, stats);
  return tr;
}

function formatTime(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso;
  const pad = (n: number): string => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
}