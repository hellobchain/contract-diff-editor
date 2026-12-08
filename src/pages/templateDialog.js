import { navigate } from './router.js';

/**
 * Shared "从模板新建" dialog for the contract-clause template library. Lists templates
 * grouped by category with actions to create a document from one, delete it, or upload a
 * new template.
 */
export async function openTemplateDialog({ documents }) {
  const overlay = document.createElement('div');
  overlay.className = 'version-overlay';

  const dialog = document.createElement('div');
  dialog.className = 'version-dialog template-dialog';
  dialog.setAttribute('role', 'dialog');
  dialog.setAttribute('aria-modal', 'true');

  const head = document.createElement('div');
  head.className = 'version-dialog__head';
  const title = document.createElement('h3');
  title.textContent = '从模板新建';
  const close = document.createElement('button');
  close.className = 'version-dialog__close';
  close.textContent = '×';
  close.setAttribute('aria-label', '关闭');
  close.addEventListener('click', () => overlay.remove());
  head.append(title, close);

  const status = document.createElement('p');
  status.className = 'records-status';
  status.setAttribute('role', 'status');

  const uploadBtn = document.createElement('button');
  uploadBtn.className = 'home-doc-row__action';
  uploadBtn.textContent = '上传模板';
  uploadBtn.addEventListener('click', () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.doc,.docx';
    input.style.display = 'none';
    document.body.append(input);
    input.addEventListener('change', async () => {
      const file = input.files?.[0];
      input.remove();
      if (!file) return;
      let bytes;
      if (/\.doc$/i.test(file.name)) {
        const { createDocApi } = await import('../app/docApi.js');
        bytes = await createDocApi().convert(file);
      } else {
        bytes = new Uint8Array(await file.arrayBuffer());
      }
      const category = window.prompt('模板分类（可选）', '自定义') ?? '';
      const description = window.prompt('模板说明（可选）', '') ?? '';
      try {
        await documents.uploadTemplate(bytes, file.name, category, description);
        status.textContent = '已上传，刷新列表…';
        list.replaceChildren();
        await render();
      } catch (error) {
        status.textContent = `上传失败：${error.message}`;
      }
    });
    input.click();
  });

  const list = document.createElement('div');
  list.className = 'version-list';

  dialog.append(head, uploadBtn, status, list);
  overlay.append(dialog);
  document.body.append(overlay);

  overlay.addEventListener('click', (event) => {
    if (event.target === overlay) overlay.remove();
  });

  const render = async () => {
    status.textContent = '加载中…';
    const templates = await documents.listTemplates();
    status.textContent = '';

    if (templates.length === 0) {
      const empty = document.createElement('p');
      empty.className = 'version-empty';
      empty.textContent = '模板库为空。点击"上传模板"添加合同条款模板。';
      list.append(empty);
      return;
    }

    // Group by category, preserving insertion order.
    const groups = new Map();
    for (const template of templates) {
      const category = template.category || '未分类';
      if (!groups.has(category)) groups.set(category, []);
      groups.get(category).push(template);
    }

    for (const [category, items] of groups) {
      const groupTitle = document.createElement('div');
      groupTitle.className = 'template-group__title';
      groupTitle.textContent = category;
      list.append(groupTitle);

      for (const template of items) {
        const row = document.createElement('div');
        row.className = 'version-row';

        const info = document.createElement('div');
        info.className = 'version-row__info';
        const name = document.createElement('span');
        name.className = 'version-row__time';
        name.textContent = template.leftName;
        const desc = document.createElement('span');
        desc.className = 'version-row__note';
        desc.textContent = template.description || formatTime(template.createdAt);
        info.append(name, desc);

        const actions = document.createElement('div');
        actions.className = 'version-row__actions';

        const useBtn = document.createElement('button');
        useBtn.className = 'home-doc-row__action';
        useBtn.textContent = '新建';
        useBtn.addEventListener('click', async () => {
          useBtn.disabled = true;
          try {
            const meta = await documents.createFromTemplate(template.id);
            overlay.remove();
            navigate({ name: 'doc', id: meta.id });
          } catch (error) {
            status.textContent = `新建失败：${error.message}`;
            useBtn.disabled = false;
          }
        });

        const delBtn = document.createElement('button');
        delBtn.className = 'home-doc-row__action home-doc-row__action--danger';
        delBtn.textContent = '删除';
        delBtn.addEventListener('click', async () => {
          delBtn.disabled = true;
          try {
            await documents.deleteTemplate(template.id);
            row.remove();
          } catch (error) {
            status.textContent = `删除失败：${error.message}`;
            delBtn.disabled = false;
          }
        });

        actions.append(useBtn, delBtn);
        row.append(info, actions);
        list.append(row);
      }
    }
  };

  await render();
}

function formatTime(iso) {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso;
  const pad = (n) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
}