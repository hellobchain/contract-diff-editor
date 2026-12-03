import path from 'node:path';
import { chromium } from 'playwright-core';
import { APP_URL, ROOT, ensureDevServer, findChrome } from './shared.mjs';

const LARGE_OLD = path.join(ROOT, 'samples', 'large-old.docx');
const LARGE_NEW = path.join(ROOT, 'samples', 'large-new.docx');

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
  await inputs.nth(0).setInputFiles(LARGE_OLD);
  await inputs.nth(1).setInputFiles(LARGE_NEW);
  await page.waitForFunction(
    () => {
      const diff = window.__cd?.diff;
      if (!diff || diff.chunks.length === 0) return false;
      if (document.querySelectorAll('.pane-badge--ready').length !== 2) return false;
      const bodyCount = (editor) =>
        editor
          .getParagraphs()
          .filter((para) => para.blockId.startsWith('/word/document.xml#')).length;
      return bodyCount(window.__cd.left) >= 800 && bodyCount(window.__cd.right) >= 800;
    },
    null,
    { timeout: 180_000 },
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

  check('大文档双屏加载与比对完成', true, `${loadMs} ms`);
  check('左文档段落数不少于 800', state.paragraphs.left >= 800, String(state.paragraphs.left));
  check('右文档段落数不少于 800', state.paragraphs.right >= 800, String(state.paragraphs.right));
  check(
    '差异统计覆盖大文档',
    state.stats.modified >= 60 && state.stats.added >= 4 && state.stats.deleted >= 5,
    JSON.stringify(state.stats),
  );
  check('加载与比对耗时在预算内', loadMs < 120_000, `${loadMs} ms`);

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
