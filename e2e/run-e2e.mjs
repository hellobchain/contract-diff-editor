import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright-core';

const ROOT = fileURLToPath(new URL('..', import.meta.url));
const APP_URL = process.env.APP_URL ?? 'http://127.0.0.1:5173/';
const OLD_DOCX = path.join(ROOT, 'samples', 'complex-old.docx');
const NEW_DOCX = path.join(ROOT, 'samples', 'complex-new.docx');

const CHROME_CANDIDATES = [
  process.env.CHROME_PATH,
  'C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/usr/bin/google-chrome',
  '/usr/bin/chromium',
].filter(Boolean);

function findChrome() {
  const found = CHROME_CANDIDATES.find((candidate) => existsSync(candidate));
  if (!found) {
    throw new Error('未找到 Chrome，请通过 CHROME_PATH 环境变量指定可执行文件');
  }
  return found;
}

async function reachable(url) {
  try {
    const response = await fetch(url, { signal: AbortSignal.timeout(1500) });
    return response.ok;
  } catch {
    return false;
  }
}

async function ensureDevServer() {
  if (await reachable(APP_URL)) return null;
  const viteBin = path.join(ROOT, 'node_modules', 'vite', 'bin', 'vite.js');
  if (!existsSync(viteBin)) {
    throw new Error('未安装依赖：请先运行 npm install');
  }
  const child = spawn(
    process.execPath,
    [viteBin, '--host', '127.0.0.1', '--port', '5173'],
    { cwd: ROOT, stdio: 'ignore' },
  );
  const deadline = Date.now() + 60_000;
  while (Date.now() < deadline) {
    if (await reachable(APP_URL)) return child;
    await new Promise((resolve) => setTimeout(resolve, 500));
  }
  child.kill();
  throw new Error('开发服务器启动超时');
}

const checks = [];
function check(name, ok, detail = '') {
  checks.push({ name, ok: Boolean(ok), detail });
}

function detailText(page, selector) {
  return page.locator(selector).textContent();
}

async function seekChunk(page, predicate, maxSteps = 40) {
  for (let step = 0; step < maxSteps; step += 1) {
    if (await predicate()) return true;
    await page.getByRole('button', { name: '下一处' }).click();
    await page.waitForTimeout(120);
  }
  return false;
}

const server = await ensureDevServer();
let browser;
let failure = null;
try {
  browser = await chromium.launch({ executablePath: findChrome(), headless: true });
  const page = await browser.newPage({ viewport: { width: 1700, height: 1000 } });
  const consoleErrors = [];
  page.on('console', (message) => {
    if (message.type() === 'error') consoleErrors.push(message.text());
  });
  page.on('pageerror', (error) => consoleErrors.push(String(error)));

  await page.goto(APP_URL);
  const inputs = page.locator('input[type=file]');
  await inputs.nth(0).setInputFiles(OLD_DOCX);
  await inputs.nth(1).setInputFiles(NEW_DOCX);
  await page.waitForFunction(
    () => document.querySelectorAll('.pane-badge--ready').length === 2,
    { timeout: 90_000 },
  );
  await page.waitForTimeout(1200);

  const initial = await page.evaluate(() => {
    const diff = window.__cd?.diff;
    return diff
      ? {
          stats: diff.stats,
          chunks: diff.chunks.map((chunk) => ({
            kind: chunk.kind,
            left: chunk.left?.text ?? null,
            right: chunk.right?.text ?? null,
            formatChanged: chunk.formatChanged,
            formatSummary: chunk.formatSummary,
            edits: chunk.edits.length,
          })),
          highlightFormat: document.querySelectorAll('.cd-diff-format').length,
          scrolls: Array.from(
            document.querySelectorAll('.docx-editor__scroll-container'),
          ).map((el) => el.scrollTop),
        }
      : null;
  });
  check('双屏就绪并完成比对', initial !== null);
  if (initial) {
    const { stats, chunks } = initial;
    check('统计：修改 8 / 新增 2 / 删除 2 / 格式 1', 
      stats.modified === 8 && stats.added === 2 && stats.deleted === 2 && stats.formatted === 1,
      JSON.stringify(stats));
    check(
      '页眉页脚不参与比对',
      chunks.every(
        (chunk) =>
          !chunk.left?.includes('合同编号：HX-2026-001 · 法务部存档') &&
          !chunk.right?.includes('合同编号：HX-2026-001 · 法务部存档'),
      ),
    );
    check(
      '移动段落（以下无正文）被抵消',
      chunks.every((chunk) => !chunk.left?.includes('以下无正文') && !chunk.right?.includes('以下无正文')),
    );
    check(
      '表格单元格短数值配对为修改',
      chunks.some((chunk) => chunk.left === '10' && chunk.right === '12') &&
        chunks.some((chunk) => chunk.left === '5' && chunk.right === '6'),
    );
    check(
      '检测到仅格式差异',
      chunks.some(
        (chunk) =>
          chunk.formatChanged &&
          chunk.edits === 0 &&
          chunk.formatSummary.includes('加粗') &&
          chunk.formatSummary.includes('字号'),
      ),
    );
    check('格式差异高亮已渲染', initial.highlightFormat >= 2, String(initial.highlightFormat));

    const beforeScroll = initial.scrolls;
    await page.getByRole('button', { name: '下一处' }).click();
    await page.waitForTimeout(900);
    const afterScroll = await page.evaluate(() =>
      Array.from(document.querySelectorAll('.docx-editor__scroll-container')).map((el) => el.scrollTop),
    );
    check(
      '差异导航触发滚动',
      afterScroll.some((value, index) => value !== beforeScroll[index]),
      JSON.stringify({ beforeScroll, afterScroll }),
    );
  }

  const foundCell = await seekChunk(page, async () => {
    const text = (await detailText(page, '.detail-left'))?.replace(/\s+/g, ' ').trim();
    return text === '左 10';
  });
  check('导航到表格单元格差异', foundCell);

  const totalBefore = await page.evaluate(() => window.__cd.diff.stats.total);
  if (foundCell) {
    await page.getByRole('button', { name: '接受右侧' }).click();
    await page.waitForTimeout(1500);
    const accepted = await page.evaluate(() =>
      window.__cd.left.getParagraphs().some((para) => para.text === '12'),
    );
    check('接受右侧后左侧表格单元格更新为 12', accepted);
    const totalAfter = await page.evaluate(() => window.__cd.diff.stats.total);
    check('接受后重新比对且差异数减少', totalAfter === totalBefore - 1, `${totalBefore} -> ${totalAfter}`);
  }

  const foundFormat = await seekChunk(page, async () => {
    const label = await detailText(page, '.detail-kind');
    return Boolean(label && label.includes('格式'));
  });
  check('导航到格式差异', foundFormat);
  if (foundFormat) {
    await page.getByRole('button', { name: '接受右侧' }).click();
    await page.waitForTimeout(600);
    const message = (await detailText(page, '.status-message')) ?? '';
    check('仅格式差异拒绝自动接受', message.includes('暂不支持自动接受'), message);
  }

  const downloadDir = mkdtempSync(path.join(tmpdir(), 'contract-diff-e2e-'));
  const downloadPromise = page.waitForEvent('download', { timeout: 30_000 });
  await page.getByRole('button', { name: '导出左文档' }).click();
  const download = await downloadPromise;
  const exportPath = path.join(downloadDir, download.suggestedFilename());
  await download.saveAs(exportPath);
  const header = readFileSync(exportPath).subarray(0, 2).toString('latin1');
  check(
    '导出 DOCX 文件有效',
    header === 'PK' && statSync(exportPath).size > 10_000,
    `${header} ${statSync(exportPath).size}B`,
  );

  check('无控制台错误', consoleErrors.length === 0, consoleErrors.join(' | '));
} catch (error) {
  failure = error;
} finally {
  if (browser) await browser.close();
  if (server) server.kill();
}

for (const result of checks) {
  console.log(`${result.ok ? 'PASS' : 'FAIL'} ${result.name}${result.detail ? ` :: ${result.detail}` : ''}`);
}
const failed = checks.filter((result) => !result.ok);
if (failure) {
  console.error(failure);
  process.exitCode = 1;
} else if (failed.length > 0) {
  console.error(`${failed.length} 项检查失败`);
  process.exitCode = 1;
} else {
  console.log(`全部 ${checks.length} 项 E2E 检查通过`);
}
