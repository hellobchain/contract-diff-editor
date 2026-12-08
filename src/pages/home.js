import { blankDocumentBytes } from '@docx-editor.dev/core';
import { createDocumentApi } from '../app/documentApi.js';
import { createRecordApi } from '../app/recordApi.js';
import { navigate } from './router.js';
import { openVersionDialog } from './versionDialog.js';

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

const ICON_SUB = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M12 5v14M5 12h14"/>
  </svg>`;

const ICON_SWAP = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M8 3H5a2 2 0 0 0-2 2v3"/>
    <path d="M21 8V5a2 2 0 0 0-2-2h-3"/>
    <path d="M3 16v3a2 2 0 0 0 2 2h3"/>
    <path d="M16 21h3a2 2 0 0 0 2-2v-3"/>
    <path d="M21 12a9 9 0 0 1-9 9M12 3a9 9 0 0 1 9 9"/>
  </svg>`;

/**
 * File-management home: lists recent standalone documents and comparison records, with
 * entry points to open a document in single-window edit, start a new blank/template
 * document, and jump into a version comparison.
 */
export async function mountHome(root) {
  const documents = createDocumentApi();
  const records = createRecordApi();

  const header = document.createElement('div');
  header.className = 'records-header';
  const titleBlock = document.createElement('div');
  const title = document.createElement('h2');
  title.className = 'records-title';
  title.textContent = '文件管理';
  const subtitle = document.createElement('p');
  subtitle.className = 'records-subtitle';
  subtitle.textContent = '最近文档 · 打开编辑 · 新建空白/模板 · 随时版本比对';
  titleBlock.append(title, subtitle);
  const actions = document.createElement('div');
  actions.className = 'records-header__actions';

  const blankBtn = document.createElement('button');
  blankBtn.className = 'primary';
  blankBtn.textContent = '新建空白';
  blankBtn.addEventListener('click', () => void createBlank(documents));

  const templateBtn = document.createElement('button');
  templateBtn.className = 'ghost';
  templateBtn.innerHTML = `${ICON_SUB}<span>从模板新建</span>`;
  templateBtn.addEventListener('click', () => void pickTemplate(documents, templateBtn));

  actions.append(blankBtn, templateBtn);
  header.append(titleBlock, actions);

  const status = document.createElement('p');
  status.className = 'records-status';
  status.setAttribute('role', 'status');

  const docsSection = section('最近文档', '打开进入单窗编辑；可从任一文档随时发起版本比对');
  const recordsSection = section('比对记录', '历史比对结果，点击进入双屏详情');

  const body = document.createElement('div');
  body.className = 'records-body';
  body.append(header, status, docsSection.card, recordsSection.card);

  const page = document.createElement('div');
  // The router's `view` already carries `.page--home`; keep only `.page` here so the
  // scoped class isn't duplicated on nested elements.
  page.className = 'page';
  page.append(pageHead(), body);
  root.replaceChildren(page);

  status.textContent = '加载中…';
  const [docList, recordList] = await Promise.all([documents.list(), records.list()]);
  status.textContent = '';

  renderDocs(docsSection, docList, documents);
  renderRecords(recordsSection, recordList);
}

async function createBlank(documents) {
  const bytes = blankDocumentBytes();
  const meta = await documents.create(bytes, '空白文档.docx');
  navigate({ name: 'doc', id: meta.id });
}

async function pickTemplate(documents, button) {
  const templates = await documents.listTemplates();
  if (templates.length === 0) {
    button.textContent = '暂无模板';
    window.setTimeout(() => {
      button.innerHTML = `${ICON_SUB}<span>从模板新建</span>`;
    }, 1500);
    return;
  }
  const menu = document.createElement('div');
  menu.className = 'home-template-menu';
  for (const name of templates) {
    const item = document.createElement('button');
    item.className = 'home-template-item';
    item.textContent = name;
    item.addEventListener('click', async () => {
      menu.remove();
      const meta = await documents.createFromTemplate(name);
      navigate({ name: 'doc', id: meta.id });
    });
    menu.append(item);
  }
  button.parentElement.append(menu);
  menu.addEventListener('click', (event) => {
    if (event.target === menu) menu.remove();
  });
}

function section(title, subtitle) {
  const card = document.createElement('section');
  card.className = 'home-section';
  const heading = document.createElement('div');
  heading.className = 'home-section__head';
  const h3 = document.createElement('h3');
  h3.textContent = title;
  const p = document.createElement('p');
  p.className = 'home-section__subtitle';
  p.textContent = subtitle;
  heading.append(h3, p);
  const list = document.createElement('div');
  list.className = 'home-section__list';
  card.append(heading, list);
  return { card, list };
}

function emptyState(title, text) {
  const empty = document.createElement('div');
  empty.className = 'records-empty home-empty';
  const icon = document.createElement('span');
  icon.className = 'records-empty__icon';
  icon.innerHTML = ICON_EMPTY;
  const emptyTitle = document.createElement('p');
  emptyTitle.className = 'records-empty__title';
  emptyTitle.textContent = title;
  const emptyText = document.createElement('p');
  emptyText.className = 'records-empty__text';
  emptyText.textContent = text;
  empty.append(icon, emptyTitle, emptyText);
  return empty;
}

function renderDocs(sectionEl, docList, documents) {
  const { list } = sectionEl;
  if (docList.length === 0) {
    list.append(
      emptyState('还没有文档', '点击右上角"新建空白"或"从模板新建"，开始编辑第一份文档。'),
    );
    return;
  }
  for (const doc of docList) {
    const rowEl = document.createElement('div');
    rowEl.className = 'records-row home-doc-row';
    rowEl.tabIndex = 0;
    rowEl.addEventListener('click', () => navigate({ name: 'doc', id: doc.id }));
    rowEl.addEventListener('keydown', (event) => {
      if (event.key === 'Enter') navigate({ name: 'doc', id: doc.id });
    });

    const nameEl = document.createElement('span');
    nameEl.className = 'home-doc-row__name';
    nameEl.textContent = doc.leftName;

    const time = document.createElement('span');
    time.className = 'records-time';
    time.textContent = formatTime(doc.createdAt);

    const openBtn = document.createElement('button');
    openBtn.className = 'home-doc-row__action';
    openBtn.textContent = '打开编辑';
    openBtn.addEventListener('click', (event) => {
      event.stopPropagation();
      navigate({ name: 'doc', id: doc.id });
    });

    const compareBtn = document.createElement('button');
    compareBtn.className = 'home-doc-row__action';
    compareBtn.innerHTML = `${ICON_SWAP}<span>与版本比对</span>`;
    compareBtn.title = '为当前文档上传另一版本，进入双屏差异比对';
    compareBtn.addEventListener('click', (event) => {
      event.stopPropagation();
      void compareFromDoc(doc.id);
    });

    const versionBtn = document.createElement('button');
    versionBtn.className = 'home-doc-row__action';
    versionBtn.textContent = '历史版本';
    versionBtn.addEventListener('click', (event) => {
      event.stopPropagation();
      void openVersionDialog({ documents, docId: doc.id });
    });

    const delBtn = document.createElement('button');
    delBtn.className = 'home-doc-row__action home-doc-row__action--danger';
    delBtn.textContent = '删除';
    delBtn.addEventListener('click', async (event) => {
      event.stopPropagation();
      await documents.remove(doc.id);
      list.querySelector(`[data-doc-id="${doc.id}"]`)?.remove();
    });

    const controls = document.createElement('div');
    controls.className = 'home-doc-row__controls';
    controls.append(openBtn, compareBtn, versionBtn, delBtn);

    rowEl.dataset.docId = doc.id;
    rowEl.append(nameEl, time, controls);
    list.append(rowEl);
  }
}

async function compareFromDoc(docId) {
  // Open a file picker for the "other" version, then build a compare record that keeps the
  // stored document as the left side and the freshly chosen file as the right side.
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = '.doc,.docx';
  input.style.display = 'none';
  document.body.append(input);
  input.addEventListener('change', async () => {
    const file = input.files?.[0];
    input.remove();
    if (!file) return;
    const documents = createDocumentApi();
    let bytes;
    if (/\.doc$/i.test(file.name)) {
      const { createDocApi } = await import('../app/docApi.js');
      bytes = await createDocApi().convert(file);
    } else {
      bytes = new Uint8Array(await file.arrayBuffer());
    }
    const meta = await documents.startCompare(docId, bytes, file.name);
    navigate({ name: 'compare', id: meta.id });
  });
  input.click();
}

function renderRecords(sectionEl, recordList) {
  const { list } = sectionEl;
  if (recordList.length === 0) {
    list.append(emptyState('还没有比对记录', '在文档"与版本比对"或"新建比对"中上传两个版本，即可开始差异比对。'));
    return;
  }
  for (const record of recordList) {
    const rowEl = document.createElement('div');
    rowEl.className = 'records-row home-record-row';
    rowEl.tabIndex = 0;
    rowEl.addEventListener('click', () => navigate({ name: 'compare', id: record.id }));
    rowEl.addEventListener('keydown', (event) => {
      if (event.key === 'Enter') navigate({ name: 'compare', id: record.id });
    });

    const names = document.createElement('span');
    names.className = 'home-record-row__names';
    names.textContent = `${record.leftName} ⇄ ${record.rightName}`;

    const time = document.createElement('span');
    time.className = 'records-time';
    time.textContent = formatTime(record.createdAt);

    const similarity = document.createElement('span');
    similarity.className = 'records-similarity';
    const ratio = record.similarity?.ratio ?? null;
    if (ratio !== null) similarity.textContent = `${(ratio * 100).toFixed(1)}%`;
    else similarity.textContent = '—';

    const openBtn = document.createElement('button');
    openBtn.className = 'home-doc-row__action';
    openBtn.textContent = '打开比对';
    openBtn.addEventListener('click', (event) => {
      event.stopPropagation();
      navigate({ name: 'compare', id: record.id });
    });

    rowEl.append(names, time, similarity, openBtn);
    list.append(rowEl);
  }
}

function pageHead() {
  const mark = document.createElement('span');
  mark.className = 'page-head__mark';
  mark.innerHTML = ICON_MARK;
  const title = document.createElement('h1');
  title.className = 'page-head__title';
  title.textContent = '合同差异性比对';
  const subtitle = document.createElement('p');
  subtitle.className = 'page-head__subtitle';
  subtitle.textContent = '单文档编辑 · 排版 · 批注 · 双屏差异比对';
  const text = document.createElement('div');
  text.append(title, subtitle);
  const head = document.createElement('header');
  head.className = 'page-head';
  head.append(mark, text);
  return head;
}

function formatTime(iso) {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso;
  const pad = (n) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
}