import { readFileSync } from 'node:fs';
import path from 'node:path';
import { chromium } from 'playwright-core';
import { APP_URL, ROOT, ensureDevServer, findChrome } from './shared.mjs';

const SAMPLE_DOCX = readFileSync(path.join(ROOT, 'samples', 'complex-new.docx'));

const checks = [];
function check(name, ok, detail = '') {
  checks.push({ name, ok: Boolean(ok), detail });
}

const server = await ensureDevServer();
let browser;
let failure = null;
try {
  // ---- API-level document store CRUD (server /api/documents) ----
  const form = new FormData();
  form.append('file', new Blob([SAMPLE_DOCX]), 'crud.docx');
  const createdResponse = await fetch(`${APP_URL}api/documents`, {
    method: 'POST',
    body: form,
  });
  const created = await createdResponse.json();
  check('POST /api/documents 创建单文档记录', createdResponse.status === 201 && Boolean(created.id));
  check('创建的文档默认 type=doc', created.type === 'doc', `type=${created.type}`);
  check('创建的文档带文件名', created.leftName === 'crud.docx', created.leftName);

  const listResponse = await fetch(`${APP_URL}api/documents`);
  const docList = await listResponse.json();
  check(
    'GET /api/documents 列出单文档',
    Array.isArray(docList) && docList.some((d) => d.id === created.id),
    `${docList.length} docs`,
  );

  const loadedResponse = await fetch(`${APP_URL}api/documents/${created.id}`);
  const loaded = await loadedResponse.json();
  check(
    'GET /api/documents/:id 读取 left 侧字节',
    loadedResponse.status === 200 && loaded.left?.name === 'crud.docx' && Boolean(loaded.left.bytes),
  );
  check('单文档 load 无 right 侧', loaded.right === undefined);

  const templatesResponse = await fetch(`${APP_URL}api/documents/templates`);
  const templates = await templatesResponse.json();
  check(
    'GET /api/documents/templates 列出模板元数据',
    Array.isArray(templates) && templates.length > 0 && 'id' in templates[0],
    `${templates.length} templates`,
  );

  const fromTemplateResponse = await fetch(`${APP_URL}api/documents/templates/${templates[0].id}/use`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: '{}',
  });
  const templateDoc = await fromTemplateResponse.json();
  check(
    'POST /api/documents/templates/:id/use 从模板新建',
    fromTemplateResponse.status === 201 && Boolean(templateDoc.id) && templateDoc.type === 'doc',
    `template=${templates[0].leftName}`,
  );

  // Delete the CRUD-invalid doc; the template doc (valid bytes) is opened via the UI below.
  await fetch(`${APP_URL}api/documents/${created.id}`, { method: 'DELETE' });
  const afterDelete = await fetch(`${APP_URL}api/documents`);
  check(
    'DELETE /api/documents/:id 删除记录',
    !(await afterDelete.json()).some((d) => d.id === created.id),
  );

  // ---- Browser: home page lists docs; new blank → edit mode; back → recent list; delete ----
  browser = await chromium.launch({ executablePath: findChrome(), headless: true });
  const page = await browser.newPage({ viewport: { width: 1700, height: 1000 } });
  const consoleErrors = [];
  page.on('console', (message) => {
    if (message.type() !== 'error') return;
    if (message.text().includes('Failed to load resource')) return;
    consoleErrors.push(message.text());
  });
  page.on('pageerror', (error) => consoleErrors.push(String(error)));

  await page.goto(APP_URL);
  await page.locator('.page--home').first().waitFor({ state: 'visible', timeout: 30_000 });
  await page.locator('.home-doc-row').first().waitFor({ state: 'attached', timeout: 15_000 });
  check(
    '入口页(home)渲染最近文档',
    (await page.locator('.home-doc-row').count()) >= 1,
  );
  check('入口页渲染比对记录栏', (await page.locator('.home-section').count()) >= 2);

  // "新建空白" → creates a blank doc server-side → navigates into single-window edit.
  await page.getByRole('button', { name: '新建空白' }).click();
  const leftPane = page.locator('.compare-app .pane[data-side="left"]');
  await leftPane.first().waitFor({ state: 'visible', timeout: 30_000 });
  check('新建空白后进入 edit 模式', (await page.locator('.compare-app .pane').count()) === 1);
  check(
    'edit 模式只挂左窗(right data-side 不存在)',
    (await page.locator('.compare-app .pane[data-side="right"]').count()) === 0,
  );
  await leftPane.locator('.pane-badge--ready').waitFor({ state: 'visible', timeout: 60_000 });
  check('edit 模式左窗已装载文档', (await leftPane.locator('.pane-badge--ready').count()) >= 1);

  // Version library UI: open the dialog from the doc topbar; a fresh blank doc has no versions.
  await page.locator('.compare-back', { hasText: '历史版本' }).click();
  await page.locator('.version-dialog').waitFor({ state: 'visible', timeout: 15_000 });
  check('历史版本弹层打开', (await page.locator('.version-dialog').count()) === 1);
  await page.locator('.version-empty').waitFor({ state: 'visible', timeout: 15_000 });
  check('新文档历史版本为空态', (await page.locator('.version-empty').count()) === 1);
  await page.locator('.version-dialog__close').click();
  await page.locator('.version-dialog').waitFor({ state: 'detached', timeout: 15_000 });
  check('历史版本弹层可关闭', (await page.locator('.version-dialog').count()) === 0);

  // Back to the file-management home.
  await page.locator('.compare-back', { hasText: '文件管理' }).click();
  await page.locator('.page--home').first().waitFor({ state: 'visible', timeout: 30_000 });
  check('从编辑页返回文件管理', (await page.locator('.page--home').count()) >= 1);

  // The freshly created blank doc shows in "最近文档".
  const blankRow = page.locator('.home-doc-row', { hasText: '空白文档.docx' }).first();
  await blankRow.waitFor({ state: 'attached', timeout: 15_000 });
  check('回到首页看到新建的空白文档', (await blankRow.count()) === 1);
  check(
    '首页文档行有历史版本入口',
    (await blankRow.locator('.home-doc-row__action', { hasText: '历史版本' }).count()) === 1,
  );

  // Delete the blank doc from the home page row.
  const before = await blankRow.count();
  await blankRow.locator('.home-doc-row__action', { hasText: '删除' }).click();
  await page.waitForFunction(() => {
    const rows = Array.from(document.querySelectorAll('.home-doc-row'));
    return rows.every((r) => r.textContent?.includes('空白文档.docx') === false);
  });
  check('首页删除文档后行消失', before === 1 && (await page.locator('.home-doc-row', { hasText: '空白文档.docx' }).count()) === 0);

  check('无控制台错误', consoleErrors.length === 0, consoleErrors.join(' | '));

  // Cleanup the remaining template doc.
  await fetch(`${APP_URL}api/documents/${templateDoc.id}`, { method: 'DELETE' });
} catch (error) {
  failure = error;
} finally {
  if (browser) await browser.close();
  if (server) server.kill();
}

for (const result of checks) {
  console.log(
    `${result.ok ? 'PASS' : 'FAIL'} ${result.name}${result.detail ? ` :: ${result.detail}` : ''}`,
  );
}
const failed = checks.filter((result) => !result.ok);
if (failure) {
  console.error(failure);
  process.exitCode = 1;
} else if (failed.length > 0) {
  console.error(`${failed.length} 项检查失败`);
  process.exitCode = 1;
} else {
  console.log(`全部 ${checks.length} 项文档管理 E2E 检查通过`);
}