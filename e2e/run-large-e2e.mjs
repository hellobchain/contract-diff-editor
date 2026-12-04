import path from 'node:path';
import { chromium } from 'playwright-core';
import { APP_URL, ROOT, ensureDevServer, findChrome } from './shared.mjs';

const HUGE = process.argv.includes('huge');
const SAMPLE = HUGE ? 'huge' : 'large';
const OLD_DOCX = path.join(ROOT, 'samples', `${SAMPLE}-old.docx`);
const NEW_DOCX = path.join(ROOT, 'samples', `${SAMPLE}-new.docx`);
const MIN_PARAGRAPHS = HUGE ? 5000 : 800;
// Exact counts guard alignment quality: a clause body paragraph that is treated as a
// heading, or a table cell that loses its structural pairing, inflates these numbers.
const EXPECTED_STATS = HUGE
  ? { modified: 501, added: 12, deleted: 16 }
  : { modified: 81, added: 4, deleted: 5 };
const READY_TIMEOUT_MS = HUGE ? 300_000 : 180_000;
const LOAD_BUDGET_MS = HUGE ? 240_000 : 120_000;

const checks = [];
function check(name, ok, detail = '') {
  checks.push({ name, ok: Boolean(ok), detail });
}

const server = await ensureDevServer();
let browser;
let failure = null;
const started = Date.now();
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
    (min) => {
      const diff = window.__cd?.diff;
      if (!diff || diff.chunks.length === 0) return false;
      if (document.querySelectorAll('.pane-badge--ready').length !== 2) return false;
      const bodyCount = (editor) =>
        editor
          .getParagraphs()
          .filter((para) => para.blockId.startsWith('/word/document.xml#')).length;
      return bodyCount(window.__cd.left) >= min && bodyCount(window.__cd.right) >= min;
    },
    MIN_PARAGRAPHS,
    { timeout: READY_TIMEOUT_MS },
  );
  await page.waitForTimeout(1000);
  const loadMs = Date.now() - started;

  const state = await page.evaluate(() => {
    const bodyCount = (editor) =>
      editor.getParagraphs().filter((para) => para.blockId.startsWith('/word/document.xml#')).length;
    return {
      stats: window.__cd.diff.stats,
      paragraphs: { left: bodyCount(window.__cd.left), right: bodyCount(window.__cd.right) },
      scrolls: Array.from(document.querySelectorAll('.docx-editor__scroll-container')).map(
        (el) => el.scrollTop,
      ),
    };
  });

  check(`${SAMPLE} 双屏加载与比对完成`, true, `${loadMs} ms`);
  check(
    `左文档段落数不少于 ${MIN_PARAGRAPHS}`,
    state.paragraphs.left >= MIN_PARAGRAPHS,
    String(state.paragraphs.left),
  );
  check(
    `右文档段落数不少于 ${MIN_PARAGRAPHS}`,
    state.paragraphs.right >= MIN_PARAGRAPHS,
    String(state.paragraphs.right),
  );
  check(
    '差异统计与大文档改动一致',
    state.stats.modified === EXPECTED_STATS.modified &&
      state.stats.added === EXPECTED_STATS.added &&
      state.stats.deleted === EXPECTED_STATS.deleted,
    JSON.stringify(state.stats),
  );
  check('加载与比对耗时在预算内', loadMs < LOAD_BUDGET_MS, `${loadMs} ms`);

  await page.getByRole('button', { name: '下一处' }).click();
  await page.waitForTimeout(900);
  const afterScroll = await page.evaluate(() =>
    Array.from(document.querySelectorAll('.docx-editor__scroll-container')).map(
      (el) => el.scrollTop,
    ),
  );
  check(
    '大文档差异导航触发滚动',
    afterScroll.some((value, index) => value !== state.scrolls[index]),
    JSON.stringify({ before: state.scrolls, after: afterScroll }),
  );
  check('无控制台错误', consoleErrors.length === 0, consoleErrors.slice(0, 3).join(' | '));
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
  console.log(`全部 ${checks.length} 项大文档压测检查通过`);
}
