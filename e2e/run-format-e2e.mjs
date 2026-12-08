import { mkdtempSync, readFileSync, statSync } from 'node:fs';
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
    if (archive.readUInt32LE(cursor) !== 0x02014b50) {
      throw new Error('Bad ZIP central directory');
    }
    const method = archive.readUInt16LE(cursor + 10);
    const compressedSize = archive.readUInt32LE(cursor + 20);
    const nameLength = archive.readUInt16LE(cursor + 28);
    const extraLength = archive.readUInt16LE(cursor + 30);
    const commentLength = archive.readUInt16LE(cursor + 32);
    const localOffset = archive.readUInt32LE(cursor + 42);
    const name = archive
      .subarray(cursor + 46, cursor + 46 + nameLength)
      .toString('utf8');
    if (name === entryName) {
      const localNameLength = archive.readUInt16LE(localOffset + 26);
      const localExtraLength = archive.readUInt16LE(localOffset + 28);
      const start = localOffset + 30 + localNameLength + localExtraLength;
      const data = archive.subarray(start, start + compressedSize);
      if (method === 0) return data;
      if (method === 8) return inflateRawSync(data);
      throw new Error(`Unsupported ZIP method ${method}`);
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
  page.on('response', (response) => {
    if (response.status() === 404 && /\/api\/docs\//.test(response.url())) return;
    if (response.status() >= 400) {
      consoleErrors.push(`HTTP ${response.status()} ${response.url()}`);
    }
  });
  page.on('pageerror', (error) => consoleErrors.push(String(error)));

  // Mount an editor pair via the upload+compare flow so both surface editors are live.
  await page.goto(`${APP_URL}#/upload`);
  const inputs = page.locator('input[type=file]');
  await inputs.first().waitFor({ state: 'visible', timeout: 30_000 });
  await inputs.nth(0).setInputFiles(OLD_DOCX);
  await inputs.nth(1).setInputFiles(NEW_DOCX);
  await page.getByRole('button', { name: '开始比对' }).click();
  await page.waitForFunction(
    () => document.querySelectorAll('.pane-badge--ready').length === 2 && Boolean(window.__cd?.left),
    null,
    { timeout: 90_000 },
  );
  await page.waitForTimeout(1200);

  // The formatting panel renders in both modes; verify it exists and toggles open. It is hidden
  // by default (to keep the editor tall), so reveal it via the header toggle first.
  const panel = page.getByTestId('formatting-panel');
  check('排版面板渲染', (await panel.count()) === 1);
  check('排版面板默认隐藏', (await panel.isVisible()) === false);
  await page.locator('.panel-toggle').first().click();
  await page.waitForTimeout(150);
  check('排版面板显示', (await panel.isVisible()) === true);
  check('排版面板默认收起', (await page.locator('.fmt-panel--open').count()) === 0);
  await page.locator('.fmt-toggle').click();
  await page.waitForTimeout(150);
  check('打开排版面板', (await page.locator('.fmt-panel--open').count()) === 1);
  check(
    '面板含字符/字体/段落/列表分组',
    (await page.locator('.fmt-group').count()) === 4,
  );

  // Select a single plain body paragraph deterministically: reuse the engine's own scope so we
  // never hand-build a ViewScope, then place a per-paragraph range covering its full text. A
  // single uniform paragraph is the cleanest target for character formatting to persist.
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
    return { ok: result.ok !== false, blockId: target.blockId, text: target.acceptedText };
  });
  check('单选一个中文段落作为排版目标', sel.ok, sel.blockId ?? '');
  await page.waitForTimeout(300);

  // Bold via the panel UI (the first button in the character group).
  await page.locator('.fmt-group').first().locator('.fmt-btn').nth(0).click();
  await page.waitForTimeout(400);
  const bold = await page.evaluate(() => {
    const left = window.__cd.left;
    let active = false;
    let changed = null;
    try {
      active = left.isActive({ type: 'toggleMark', mark: 'bold' });
      changed = left.query({ type: 'selectionFormatting' })?.bold ?? null;
    } catch (error) {
      return { error: String(error) };
    }
    return { active, changed };
  });
  check(
    '加粗生效（isActive 与 selectionFormatting）',
    bold.active === true && bold.changed === true,
    JSON.stringify(bold),
  );
  check(
    '加粗按钮呈按下高亮',
    (await page.locator('.fmt-group').first().locator('.fmt-btn').nth(0).getAttribute('aria-pressed')) === 'true',
  );

  // Font size via the size select.
  await page.locator('.fmt-select--size').selectOption('16');
  await page.waitForTimeout(400);
  const size = await page.evaluate(() => {
    const left = window.__cd.left;
    const fmt = left.query({ type: 'selectionFormatting' });
    return fmt ? fmt.fontSizePt ?? null : null;
  });
  check('字号设为 16pt', size === 16, String(size));

  // Color via the color input.
  await page.locator('.fmt-color').evaluate((el) => {
    el.value = '#C00000';
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(400);

  // Center alignment via the paragraph group.
  await page.locator('.fmt-group').nth(2).locator('.fmt-btn[data-align="center"]').click();
  await page.waitForTimeout(400);
  const align = await page.evaluate(() => {
    const left = window.__cd.left;
    let active = false;
    let fmtAlign = null;
    try {
      active = left.isActive({ type: 'setAlignment', align: 'center' });
      fmtAlign = left.query({ type: 'selectionFormatting' })?.alignment ?? null;
    } catch (error) {
      return { error: String(error) };
    }
    return { active, fmtAlign };
  });
  check(
    '段落居中生效',
    align.active === true || align.fmtAlign === 'center' || align.fmtAlign === 'both',
    JSON.stringify(align),
  );

  // Bulleted list via the list group.
  await page.locator('.fmt-group').nth(3).locator('.fmt-btn').nth(0).click();
  await page.waitForTimeout(400);

  // Export the left document and confirm bold + size + color landed in the OOXML.
  const downloadDir = mkdtempSync(path.join(tmpdir(), 'contract-diff-fmt-'));
  const downloadPromise = page.waitForEvent('download', { timeout: 30_000 });
  await page.getByRole('button', { name: '导出左文档', exact: true }).click();
  const download = await downloadPromise;
  const exportPath = path.join(downloadDir, download.suggestedFilename());
  await download.saveAs(exportPath);
  const archive = readFileSync(exportPath);
  const xml = readZipEntry(archive, 'word/document.xml').toString('utf8');
  check(
    '导出 DOCX 有效且含加粗',
    archive.subarray(0, 2).toString('latin1') === 'PK' && xml.includes('<w:b/>') && statSync(exportPath).size > 10_000,
    `${archive.length}B`,
  );
  check(
    '导出保留字号 16',
    /<w:sz w:val="32"\/?>/i.test(xml),
    'expects <w:sz w:val="32"/> (16pt in half-points)',
  );
  const colorMatch = xml.match(/<w:color[^>]*w:val="([^"]+)"/i);
  check(
    '导出保留颜色 #C00000',
    Boolean(colorMatch) && /c00000/i.test(colorMatch[1]),
    Boolean(colorMatch) ? `w:color=${colorMatch[1]}` : 'w:color missing',
  );

  check('无控制台错误', consoleErrors.length === 0, consoleErrors.join(' | '));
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
  console.log(`全部 ${checks.length} 项排版 E2E 检查通过`);
}