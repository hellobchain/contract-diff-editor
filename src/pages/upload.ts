import { createRecordApi } from '../app/recordApi';
import { navigate } from './router';

const ICON_DOC = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
    <path d="M14 2v6h6"/>
    <path d="M9 13h6M9 17h6"/>
  </svg>`;

const ICON_MARK = `
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    <path d="M12 3l7 3v5c0 4.5-3 8.5-7 10-4-1.5-7-5.5-7-10V6z"/>
    <path d="M9 12l2 2 4-4"/>
  </svg>`;

/**
 * Upload page: pick the left and right documents, then create a comparison record and
 * jump straight into the compare view.
 */
export async function mountUpload(root: HTMLElement): Promise<void> {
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

  const update = (): void => {
    leftName.textContent = leftInput.files?.[0]?.name ?? '';
    rightName.textContent = rightInput.files?.[0]?.name ?? '';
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
      const record = await createRecordApi().create(left, right);
      navigate({ name: 'compare', id: record.id });
    } catch (error) {
      status.textContent = `上传失败：${error instanceof Error ? error.message : String(error)}`;
      status.className = 'upload-status upload-status--error';
      submit.disabled = false;
    }
  });

  const card = document.createElement('div');
  card.className = 'upload-card';
  card.append(
    h('div', 'upload-card__head', [
      h('h2', 'upload-title', '上传合同文件'),
      h('p', 'upload-subtitle', '选择旧版与新版合同，系统将自动进行差异比对'),
    ]),
    field('左侧（旧版）', '选择旧版合同文件', leftInput, leftName),
    field('右侧（新版）', '选择新版合同文件', rightInput, rightName),
    submit,
    status,
  );

  const page = document.createElement('div');
  page.className = 'page page--upload';
  page.append(pageHead(), card);
  root.replaceChildren(page);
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

function h(
  tag: string,
  className: string,
  children: string | HTMLElement | (string | HTMLElement)[],
): HTMLElement {
  const el = document.createElement(tag);
  el.className = className;
  const list = Array.isArray(children) ? children : [children];
  for (const child of list) {
    el.append(child instanceof HTMLElement ? child : document.createTextNode(child));
  }
  return el;
}

function field(
  label: string,
  hint: string,
  input: HTMLInputElement,
  name: HTMLElement,
): HTMLElement {
  const icon = document.createElement('span');
  icon.className = 'upload-field__icon';
  icon.innerHTML = ICON_DOC;
  const labelText = document.createElement('span');
  labelText.className = 'upload-field-label';
  labelText.textContent = label;
  const hintText = document.createElement('span');
  hintText.className = 'upload-field__hint';
  hintText.textContent = hint;
  const top = document.createElement('div');
  top.className = 'upload-field__top';
  top.append(icon, labelText);

  const wrap = document.createElement('label');
  wrap.className = 'upload-field';
  wrap.append(top, hintText, input, name);
  return wrap;
}