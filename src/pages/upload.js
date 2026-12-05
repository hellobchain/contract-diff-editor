import { createDocApi } from '../app/docApi.js';
import { createRecordApi } from '../app/recordApi.js';
import { navigate } from './router.js';

const ICON_MARK = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M12 3l7 3v5c0 4.5-3 8.5-7 10-4-1.5-7-5.5-7-10V6z"/>
    <path d="M9 12l2 2 4-4"/>
  </svg>`;

const ICON_UPLOAD = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M12 16V4"/>
    <path d="M7 9l5-5 5 5"/>
    <path d="M4 17v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/>
  </svg>`;

const ICON_FILE = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
    <path d="M14 2v6h6"/>
    <path d="M9 13h6M9 17h6"/>
  </svg>`;

const ICON_CHECK = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M20 6L9 17l-5-5"/>
  </svg>`;

const ICON_SCALE = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M12 3v18"/>
    <path d="M5 7h14"/>
    <path d="M5 7l-2 6a3 3 0 0 0 6 0L7 7"/>
    <path d="M19 7l-2 6a3 3 0 0 0 6 0l-2-6"/>
    <path d="M12 21a2 2 0 0 0 2-2h-4a2 2 0 0 0 2 2z"/>
  </svg>`;

const ICON_DIFF = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M8 6h8M8 12h8M8 18h5"/>
    <path d="M17 3l4 4-4 4"/>
  </svg>`;

const ICON_LOCK = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <rect x="4" y="11" width="16" height="10" rx="2"/>
    <path d="M8 11V7a4 4 0 0 1 8 0v4"/>
  </svg>`;

/**
 * Upload page: pick the left and right documents, then create a comparison record and
 * jump straight into the compare view.
 */
export async function mountUpload(root) {
  const leftInput = document.createElement('input');
  leftInput.type = 'file';
  leftInput.accept = '.docx,.doc';
  const rightInput = document.createElement('input');
  rightInput.type = 'file';
  rightInput.accept = '.docx,.doc';

  const leftName = document.createElement('span');
  leftName.className = 'upload-file-name';
  const rightName = document.createElement('span');
  rightName.className = 'upload-file-name';

  const status = document.createElement('p');
  status.className = 'upload-status';
  status.setAttribute('role', 'status');

  const submit = document.createElement('button');
  submit.className = 'primary upload-submit';
  submit.textContent = '开始比对';
  submit.disabled = true;

  const leftField = field('左侧 · 旧版', '拖拽或点击选择旧版合同', leftInput, leftName);
  const rightField = field('右侧 · 新版', '拖拽或点击选择新版合同', rightInput, rightName);

  const update = () => {
    leftName.textContent = leftInput.files?.[0]?.name ?? '';
    rightName.textContent = rightInput.files?.[0]?.name ?? '';
    leftField.classList.toggle('has-file', Boolean(leftInput.files?.[0]));
    rightField.classList.toggle('has-file', Boolean(rightInput.files?.[0]));
    submit.disabled = !leftInput.files?.[0] || !rightInput.files?.[0];
  };
  leftInput.addEventListener('change', update);
  rightInput.addEventListener('change', update);

  submit.addEventListener('click', async () => {
    const left = leftInput.files?.[0];
    const right = rightInput.files?.[0];
    if (!left || !right) return;
    submit.disabled = true;
    status.textContent = '正在上传并比对…';
    status.className = 'upload-status';
    try {
      // Legacy .doc uploads are converted to .docx first (server-side /api/convert-docx, or a
      // third-party service when docBase is configured); the record store only accepts .docx.
      const docApi = createDocApi();
      const [leftDocx, rightDocx] = await Promise.all([
        ensureDocx(docApi, left),
        ensureDocx(docApi, right),
      ]);
      const record = await createRecordApi().create(leftDocx, rightDocx);
      navigate({ name: 'compare', id: record.id });
    } catch (error) {
      status.textContent = `上传失败：${error instanceof Error ? error.message : String(error)}`;
      status.className = 'upload-status upload-status--error';
      submit.disabled = false;
    }
  });

  const zones = document.createElement('div');
  zones.className = 'upload-zones';
  zones.append(leftField, vsBadge(), rightField);

  const card = document.createElement('div');
  card.className = 'upload-card';
  card.append(
    h('div', 'upload-card__head', [
      h('h2', 'upload-title', '上传合同文件'),
      h('p', 'upload-subtitle', '选择旧版与新版合同，系统将自动进行差异比对'),
    ]),
    zones,
    submit,
    status,
  );

  const page = document.createElement('div');
  page.className = 'page page--upload';
  page.append(pageHead(), card, featureStrip());
  root.replaceChildren(page);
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
  subtitle.textContent = '双屏 DOCX 对照 · 差异定位 · 接受/拒绝闭环';
  const text = document.createElement('div');
  text.append(title, subtitle);
  const recordsBtn = document.createElement('button');
  recordsBtn.className = 'page-head__action';
  recordsBtn.textContent = '比对记录';
  recordsBtn.addEventListener('click', () => navigate({ name: 'records' }));
  const head = document.createElement('header');
  head.className = 'page-head';
  head.append(mark, text, recordsBtn);
  return head;
}

function vsBadge() {
  const badge = document.createElement('div');
  badge.className = 'upload-vs';
  badge.setAttribute('aria-hidden', 'true');
  badge.textContent = 'VS';
  return badge;
}

function featureStrip() {
  const items = [
    { icon: ICON_SCALE, title: '逐段比对', text: '智能定位修改、新增与删除' },
    { icon: ICON_DIFF, title: '格式检测', text: '识别加粗、字号等格式差异' },
    { icon: ICON_LOCK, title: '本地安全', text: '文档仅用于本次比对，不上传云端' },
  ];
  const strip = document.createElement('div');
  strip.className = 'upload-features';
  for (const item of items) {
    const icon = document.createElement('span');
    icon.className = 'upload-feature__icon';
    icon.innerHTML = item.icon;
    const title = document.createElement('span');
    title.className = 'upload-feature__title';
    title.textContent = item.title;
    const text = document.createElement('span');
    text.className = 'upload-feature__text';
    text.textContent = item.text;
    const cell = document.createElement('div');
    cell.className = 'upload-feature';
    cell.append(icon, title, text);
    strip.append(cell);
  }
  return strip;
}

/**
 * Returns a .docx File for upload: legacy .doc files are converted via the doc API
 * (server-side /api/convert-docx, or a third-party service when docBase is configured).
 */
async function ensureDocx(docApi, file) {
  if (!/\.doc$/i.test(file.name)) return file;
  const bytes = await docApi.convert(file);
  const name = file.name.replace(/\.doc$/i, '.docx');
  return new File([bytes], name, {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

function h(
  tag,
  className,
  children,
) {
  const el = document.createElement(tag);
  el.className = className;
  const list = Array.isArray(children) ? children : [children];
  for (const child of list) {
    el.append(child instanceof HTMLElement ? child : document.createTextNode(child));
  }
  return el;
}

function field(
  label,
  hint,
  input,
  name,
) {
  const icon = document.createElement('span');
  icon.className = 'upload-field__icon';
  icon.innerHTML = ICON_UPLOAD;
  const labelText = document.createElement('span');
  labelText.className = 'upload-field-label';
  labelText.textContent = label;
  const hintText = document.createElement('span');
  hintText.className = 'upload-field__hint';
  hintText.textContent = hint;
  const top = document.createElement('div');
  top.className = 'upload-field__top';
  top.append(icon, labelText);

  const fileIcon = document.createElement('span');
  fileIcon.className = 'upload-field__fileicon';
  fileIcon.innerHTML = ICON_FILE;
  const checkIcon = document.createElement('span');
  checkIcon.className = 'upload-field__check';
  checkIcon.innerHTML = ICON_CHECK;

  const wrap = document.createElement('label');
  wrap.className = 'upload-field';
  wrap.append(top, hintText, fileIcon, checkIcon, input, name);

  // Drag & drop support.
  const onDragOver = (event) => {
    event.preventDefault();
    wrap.classList.add('upload-field--dragover');
  };
  const onDragLeave = () => wrap.classList.remove('upload-field--dragover');
  const onDrop = (event) => {
    event.preventDefault();
    wrap.classList.remove('upload-field--dragover');
    const file = event.dataTransfer?.files?.[0];
    if (!file) return;
    const transfer = new DataTransfer();
    transfer.items.add(file);
    input.files = transfer.files;
    input.dispatchEvent(new Event('change', { bubbles: true }));
  };
  wrap.addEventListener('dragover', onDragOver);
  wrap.addEventListener('dragleave', onDragLeave);
  wrap.addEventListener('drop', onDrop);

  return wrap;
}