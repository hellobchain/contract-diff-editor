import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { inflateRawSync } from 'node:zlib';
import { chromium } from 'playwright-core';
import { APP_URL, ROOT, ensureDevServer, findChrome } from './shared.mjs';

const OLD_DOCX = path.join(ROOT, 'samples', 'complex-old.docx');
const NEW_DOCX = path.join(ROOT, 'samples', 'complex-new.docx');

function readZipEntry(archive, entryName) {
  let eocd = -1;
  const end = Math.max(0, archive.length - 65_557);
  for (let offset = archive.length - 22; offset >= end; offset -= 1) {
    if (archive.readUInt32LE(offset) === 0x06054b50) {
      eocd = offset;
      break;
    }
  }
  if (eocd < 0) throw new Error('ZIP end record not found');
  const count = archive.readUInt16LE(eocd + 10);
  let cursor = archive.readUInt32LE(eocd + 16);
  for (let index = 0; index < count; index += 1) {
    if (archive.readUInt32LE(cursor) !== 0x02014b50) throw new Error('Bad zip');
    const method = archive.readUInt16LE(cursor + 10);
    const compressedSize = archive.readUInt32LE(cursor + 20);
    const nameLength = archive.readUInt16LE(cursor + 28);
    const extraLength = archive.readUInt16LE(cursor + 30);
    const commentLength = archive.readUInt16LE(cursor + 32);
    const localOffset = archive.readUInt32LE(cursor + 42);
    const name = archive.subarray(cursor + 46, cursor + 46 + nameLength).toString('utf8');
    if (name === entryName) {
      const ln = archive.readUInt16LE(localOffset + 26);
      const le = archive.readUInt16LE(localOffset + 28);
      const start = localOffset + 30 + ln + le;
      const data = archive.subarray(start, start + compressedSize);
      if (method === 0) return data;
      if (method === 8) return inflateRawSync(data);
      throw new Error(`Unsupported zip method ${method}`);
    }
    cursor += 46 + nameLength + extraLength + commentLength;
  }
  throw new Error(`ZIP entry not found: ${entryName}`);
}

const checks = [];
function check(name, ok, detail = '') {
  checks.push({ name, ok: Boolean(ok), detail });
}

const server = await ensureDevServer();
let browser;
let failure = null;
try {
  browser = await chromium.launch({ executablePath: findChrome(), headless: true });
  const page = await browser.newPage({ viewport: { width: 1700, height: 1000 } });
  const consoleErrors = [];
  page.on('console', (message) => {
    if (message.type() !== 'error') return;
    if (message.text().includes('Failed to load resource')) return;
    consoleErrors.push(message.text());
  });
  page.on('pageerror', (error) => consoleErrors.push(String(error)));

  await page.goto(`${APP_URL}#/upload`);
  const inputs = page.locator('input[type=file]');
  await inputs.first().waitFor({ state: 'visible', timeout: 30_000 });
  await inputs.nth(0).setInputFiles(OLD_DOCX);
  await inputs.nth(1).setInputFiles(NEW_DOCX);
  await page.getByRole('button', { name: '开始比对' }).click();
  await page.waitForFunction(
    () =>
      document.querySelectorAll('.pane-badge--ready').length === 2 && Boolean(window.__cd?.left),
    null,
    { timeout: 90_000 },
  );
  await page.waitForTimeout(1200);

  // Select one plain Chinese paragraph in the left editor so addComment has a valid anchor.
  const sel = await page.evaluate(() => {
    const left = window.__cd.left;
    left.exec({ type: 'selectAll' });
    const scope = left.getSelectionRange()?.scope ?? null;
    if (!scope) return { ok: false };
    const paras = left.getParagraphs();
    const target =
      paras.find((p) => /[一-龥]/.test(p.acceptedText ?? '') && (p.acceptedText ?? '').length > 8) ??
      paras.find((p) => (p.acceptedText ?? '').length > 0);
    if (!target) return { ok: false };
    const len = target.acceptedText.length;
    const result = left.exec({
      type: 'setSelection',
      range: {
        anchor: { blockId: target.blockId, offset: 0 },
        head: { blockId: target.blockId, offset: len },
        scope,
      },
    });
    return { ok: result.ok !== false, text: target.acceptedText };
  });
  check('选中一段中文文本作为批注锚点', sel.ok, sel.text ?? '');

  // Open the comments panel and add a comment through the UI. The panel is hidden by default
  // (to keep the editor tall), so reveal it via the header toggle first.
  check('批注面板默认隐藏', (await page.getByTestId('comments-panel').isVisible()) === false);
  await page.locator('.panel-toggle').nth(1).click();
  await page.waitForTimeout(150);
  check('批注面板显示', (await page.getByTestId('comments-panel').isVisible()) === true);
  check('批注面板默认收起', (await page.locator('.cm-panel--open').count()) === 0);
  await page.locator('.cm-toggle').click();
  await page.waitForTimeout(150);
  check('打开批注面板', (await page.locator('.cm-panel--open').count()) === 1);

  await page.locator('.cm-add-input').fill('这是一条E2E批注');
  await page.locator('.cm-add-btn').click();
  // The add-comment flow reloads the editor + re-renders the panel.
  await page.waitForTimeout(1500);

  const items = await page.locator('.cm-item').count();
  check('批注面板出现 1 条批注', items === 1, `items=${items}`);

  const commentText = await page.locator('.cm-item').first().locator('.cm-item__text').textContent();
  check('批注文本正确', commentText?.trim() === '这是一条E2E批注', commentText ?? '');

  check('无控制台错误', consoleErrors.length === 0, consoleErrors.join(' | '));

  // Export the left document; the comments must survive (stripRevisions keeps them).
  const downloadDir = mkdtempSync(path.join(tmpdir(), 'contract-diff-cm-'));
  const downloadPromise = page.waitForEvent('download', { timeout: 40_000 });
  await page.getByRole('button', { name: '导出左文档', exact: true }).click();
  const download = await downloadPromise;
  const exportPath = path.join(downloadDir, download.suggestedFilename());
  await download.saveAs(exportPath);
  const archive = readFileSync(exportPath);
  const documentXml = readZipEntry(archive, 'word/document.xml').toString('utf8');
  let commentsXml = '';
  try {
    commentsXml = readZipEntry(archive, 'word/comments.xml').toString('utf8');
  } catch {
    /* missing is reported below */
  }
  check(
    '导出 DOCX 含批注标记（commentRangeStart + reference）',
    documentXml.includes('commentRangeStart') && documentXml.includes('commentReference'),
  );
  check(
    '导出 DOCX 含 comments.xml 且含批注文本',
    commentsXml.includes('w:comment') && commentsXml.includes('这是一条E2E批注'),
  );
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
  console.log(`全部 ${checks.length} 项批注 E2E 检查通过`);
}