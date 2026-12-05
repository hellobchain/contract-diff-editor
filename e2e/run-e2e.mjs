import { mkdtempSync, readFileSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { inflateRawSync } from 'node:zlib';
import { chromium } from 'playwright-core';
import { APP_URL, ROOT, ensureDevServer, findChrome } from './shared.mjs';

const OLD_DOCX = path.join(ROOT, 'samples', 'complex-old.docx');
const NEW_DOCX = path.join(ROOT, 'samples', 'complex-new.docx');
const REV_OLD_DOCX = path.join(ROOT, 'samples', 'revision-old.docx');
const REV_NEW_DOCX = path.join(ROOT, 'samples', 'revision-new.docx');

function plainXml(xml) {
  return xml.replace(/<[^>]+>/g, '');
}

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
    const name = archive.subarray(cursor + 46, cursor + 46 + nameLength).toString('utf8');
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

function detailText(page, selector) {
  return page.evaluate((sel) => document.querySelector(sel)?.textContent ?? null, selector);
}

async function seekChunk(page, predicate, maxSteps = 40) {
  for (let step = 0; step < maxSteps; step += 1) {
    if (await predicate()) return true;
    await page.getByRole('button', { name: '下一处', exact: true }).click();
    await page.waitForTimeout(120);
  }
  return false;
}

/** Navigates to the upload page, uploads both files and waits for the compare view. */
async function uploadAndCompare(page, left, right) {
  await page.goto(`${APP_URL}#/upload`);
  const inputs = page.locator('input[type=file]');
  await inputs.first().waitFor({ state: 'visible', timeout: 30_000 });
  await inputs.nth(0).setInputFiles(left);
  await inputs.nth(1).setInputFiles(right);
  await page.getByRole('button', { name: '开始比对' }).click();
  await page.waitForFunction(
    () => document.querySelectorAll('.pane-badge--ready').length === 2,
    null,
    { timeout: 90_000 },
  );
  await page.waitForTimeout(600);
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
    // "Failed to load resource" is the browser's duplicate of an HTTP error that the
    // response handler below already accounts for (and filters for /api/docs).
    if (message.text().includes('Failed to load resource')) return;
    consoleErrors.push(message.text());
  });
  page.on('response', (response) => {
    // A 404 for /api/docs is the expected "no stored document yet" path of the
    // cross-refresh persistence feature, not a code error. Ignore it.
    if (response.status() === 404 && /\/api\/docs\//.test(response.url())) return;
    if (response.status() >= 400) {
      consoleErrors.push(`HTTP ${response.status()} ${response.url()}`);
    }
  });
  page.on('pageerror', (error) => consoleErrors.push(String(error)));

  await page.goto(APP_URL);
  // The app now opens on the upload page: pick both files and submit to create a record,
  // which navigates to the compare view.
  const inputs = page.locator('input[type=file]');
  await inputs.first().waitFor({ state: 'visible', timeout: 30_000 });
  await inputs.nth(0).setInputFiles(OLD_DOCX);
  await inputs.nth(1).setInputFiles(NEW_DOCX);
  await page.getByRole('button', { name: '开始比对' }).click();
  await page.waitForFunction(
    () => document.querySelectorAll('.pane-badge--ready').length === 2,
    null,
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
      '页眉页脚默认不参与比对',
      chunks.every(
        (chunk) =>
          !chunk.left?.includes('合同编号：HX-2026-001 · 法务部存档') &&
          !chunk.right?.includes('合同编号：HX-2026-001 · 法务部存档') &&
          !chunk.left?.includes('第二版') &&
          !chunk.right?.includes('第二版'),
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
    await page.getByRole('button', { name: '下一处', exact: true }).click();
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

  // --- embed API: getDiffState / on('diff') / locateByBlockId / non-invasive destroy ---
  const embed = await page.evaluate(() => {
    const app = window.__cdApp;
    const plain = app.getDiffState();
    const raw = window.__cd.diff;
    const leftBlockIds = new Set(raw.chunks.flatMap((chunk) => (chunk.left ? [chunk.left.blockId] : [])));
    const sampleLeft = raw.chunks.find((chunk) => chunk.left && chunk.right)?.left.blockId ?? null;
    const flashCount = () =>
      document.querySelectorAll('.app [data-paragraph-id].cd-locate-flash').length;
    // The `locate` event is triggered synchronously by locateByBlockId, making it a reliable
    // check that on/emit/off wiring works (the `diff` event needs an external recompute).
    const locateEvents = [];
    const offLocate = app.on('locate', (data) => locateEvents.push(data));
    // Locate to a known paired paragraph, then back out of highlighting.
    if (sampleLeft) app.locateByBlockId(sampleLeft, { side: 'left', highlight: true });
    const firedOnce = locateEvents.length === 1;
    offLocate();
    const afterOff = locateEvents.length;
    if (sampleLeft) app.locateByBlockId(sampleLeft, { side: 'left', highlight: true });
    const stayedAfterOff = locateEvents.length === afterOff;
    return new Promise((resolve) => {
      setTimeout(() => {
        const mapped = plain.leftToRight[sampleLeft];
        const reciprocal = plain.rightToLeft[mapped];
        resolve({
          hasApi: ['getDiffState', 'locateByBlockId', 'on', 'off', 'destroy'].every(
            (k) => typeof app[k] === 'function',
          ),
          hasFields: ['chunks', 'groups', 'leftToRight', 'rightToLeft', 'stats'].every(
            (k) => Array.isArray(plain[k]) || typeof plain[k] === 'object',
          ),
          samplesFields: plain && Array.isArray(plain.chunks) && typeof plain.stats === 'object',
          chunksMatch: plain && plain.chunks.length === raw.chunks.length,
          statsMatch: plain && plain.chunks.length === raw.stats.total,
          leftToRightIsObject: plain && !(plain.leftToRight instanceof Map) && typeof plain.leftToRight === 'object',
          rightToLeftIsObject: plain && typeof plain.rightToLeft === 'object',
          mappingValid: Boolean(sampleLeft && mapped && mapped === reciprocal),
          located: sampleLeft === null || flashCount() > 0,
          locateFired: firedOnce,
          offStops: stayedAfterOff,
          sampleLeft,
        });
      }, 200);
    });
  });
  check('嵌入 API 暴露 getDiffState/locateByBlockId/on/off/destroy', embed.hasApi);
  check('getDiffState 返回完整结构（chunks/groups/映射/stats）', embed.hasFields);
  check('getDiffState 返回普通对象映射（非 Map，.get 需用下标）', embed.leftToRightIsObject && embed.rightToLeftIsObject);
  check('getDiffState 与内部 diff 的块数一致', embed.chunksMatch);
  check('getDiffState 统计与内部 diff 一致', embed.statsMatch);
  check('leftToRight / rightToLeft 双向映射闭合', embed.mappingValid, String(embed.sampleLeft));
  check('locateByBlockId 触发暂态高亮', embed.located);
  check('on(locate) 事件被触发', embed.locateFired);
  check('off 解除订阅后不再触发', embed.offStops);

  const a11y = await page.evaluate(() => {
    const status = document.querySelector('.status-message');
    return {
      role: status?.getAttribute('role') ?? '',
      live: status?.getAttribute('aria-live') ?? '',
    };
  });
  check(
    '状态栏提供 aria-live 播报',
    a11y.role === 'status' && a11y.live === 'polite',
    JSON.stringify(a11y),
  );

  const keyboardBefore = await detailText(page, '.nav-count');
  await page.evaluate(() => {
    const button = Array.from(document.querySelectorAll('.nav-group button')).find((el) =>
      (el.textContent ?? '').includes('下一处'),
    );
    button?.focus();
  });
  await page.keyboard.press('Enter');
  await page.waitForTimeout(400);
  const keyboardAfter = await detailText(page, '.nav-count');
  check(
    '键盘 Enter 触发差异导航',
    Boolean(keyboardBefore) && keyboardBefore !== keyboardAfter,
    `${keyboardBefore} -> ${keyboardAfter}`,
  );

  // --- clicking a diff in one pane links the other pane and shows a card on both sides ---
  const closeCards = async () => {
    const close = page.locator('.diff-card__close').first();
    if ((await close.count()) > 0) {
      await close.click();
      await page.waitForTimeout(250);
    }
  };

  const readCards = () =>
    page.evaluate(() => {
      const read = (side) => {
        const card = document.querySelector(`.diff-card--${side}`);
        if (!card) return null;
        const box = card.getBoundingClientRect();
        const pane = document.querySelector(`.pane[data-side="${side}"]`)?.getBoundingClientRect();
        return {
          text: card.querySelector('.diff-card__text')?.textContent ?? null,
          empty: card.querySelector('.diff-card__empty')?.textContent ?? null,
          changed: card.querySelectorAll('.diff-card__seg--changed').length,
          insidePane: Boolean(
            pane && box.left >= pane.left - 1 && box.right <= pane.right + 1 && box.top >= pane.top - 1,
          ),
        };
      };
      const focusVisible = (side) => {
        const pane = document.querySelector(`.pane[data-side="${side}"]`);
        const el = pane?.querySelector('.cd-diff-focus');
        if (!pane || !el) return null;
        const box = el.getBoundingClientRect();
        const paneBox = pane.getBoundingClientRect();
        return box.bottom > paneBox.top && box.top < paneBox.bottom;
      };
      return {
        count: document.querySelectorAll('.diff-card').length,
        left: read('left'),
        right: read('right'),
        focusLeft: focusVisible('left'),
        focusRight: focusVisible('right'),
      };
    });

  const foundPayment = await seekChunk(page, async () => {
    const text = (await detailText(page, '.detail-left'))?.replace(/\s+/g, ' ').trim();
    return Boolean(text && text.includes('30 日内'));
  });
  check('导航到付款条款差异', foundPayment);
  await page.waitForTimeout(800);
  await closeCards();
  check('关闭后两侧卡片消失', (await page.locator('.diff-card').count()) === 0);

  await page
    .locator('.pane[data-side="left"] [data-paragraph-id]')
    .filter({ hasText: '30 日内' })
    .first()
    .click();
  await page.waitForTimeout(900);
  const leftClick = await readCards();
  check(
    '点击左侧差异后两侧都显示差异卡片',
    leftClick.count === 2 && leftClick.left !== null && leftClick.right !== null,
    JSON.stringify(leftClick),
  );
  check(
    '左侧卡片输出旧版差异内容',
    Boolean(leftClick.left?.text?.includes('30 日内')) &&
      Boolean(leftClick.left?.text?.includes('50%')) &&
      (leftClick.left?.changed ?? 0) >= 1,
    leftClick.left?.text ?? '',
  );
  check(
    '右侧卡片输出新版差异内容',
    Boolean(leftClick.right?.text?.includes('45 日内')) &&
      Boolean(leftClick.right?.text?.includes('60%')) &&
      (leftClick.right?.changed ?? 0) >= 1,
    leftClick.right?.text ?? '',
  );
  check(
    '卡片落在各自窗格内',
    leftClick.left?.insidePane === true && leftClick.right?.insidePane === true,
    JSON.stringify({ left: leftClick.left?.insidePane, right: leftClick.right?.insidePane }),
  );
  check(
    '另一侧联动定位并聚焦高亮',
    leftClick.focusLeft === true && leftClick.focusRight === true,
    JSON.stringify({ focusLeft: leftClick.focusLeft, focusRight: leftClick.focusRight }),
  );

  const foundAdded = await seekChunk(page, async () => {
    const text = (await detailText(page, '.detail-right'))?.replace(/\s+/g, ' ').trim();
    return Boolean(text && text.includes('争议'));
  });
  check('导航到新增的争议解决条款', foundAdded);
  await page.waitForTimeout(800);
  await closeCards();

  await page
    .locator('.pane[data-side="right"] [data-paragraph-id]')
    .filter({ hasText: '提交甲方所在地人民法院' })
    .first()
    .click();
  await page.waitForTimeout(900);
  const rightClick = await readCards();
  check(
    '点击右侧新增段落后左侧卡片提示无对应段落',
    rightClick.count === 2 && Boolean(rightClick.left?.empty?.includes('此侧没有对应段落')),
    JSON.stringify(rightClick),
  );
  check(
    '右侧卡片输出新增段落全文',
    Boolean(rightClick.right?.text?.includes('友好协商')) &&
      Boolean(rightClick.right?.text?.includes('诉讼解决')),
    rightClick.right?.text ?? '',
  );

  await closeCards();
  await page
    .locator('.pane[data-side="left"] [data-paragraph-id]')
    .filter({ hasText: '甲方：华信科技有限公司' })
    .first()
    .click();
  await page.waitForTimeout(500);
  check('点击无差异段落不出卡片', (await page.locator('.diff-card').count()) === 0);

  const reportDir = mkdtempSync(path.join(tmpdir(), 'contract-diff-report-'));
  const reportPromise = page.waitForEvent('download', { timeout: 30_000 });
  await page.getByRole('button', { name: '导出报告' }).click();
  const reportDownload = await reportPromise;
  const reportPath = path.join(reportDir, reportDownload.suggestedFilename());
  await reportDownload.saveAs(reportPath);
  const reportHtml = readFileSync(reportPath, 'utf8');
  check(
    '导出差异报告（HTML）',
    reportDownload.suggestedFilename().endsWith('.html') &&
      reportHtml.includes('合同差异报告') &&
      reportHtml.includes('complex-old.docx') &&
      reportHtml.includes('差异明细') &&
      reportHtml.includes('<table'),
    reportDownload.suggestedFilename(),
  );

  // --- header/footer comparison scope ---
  const scopeBaseline = await page.evaluate(() => window.__cd.diff.stats.total);
  await page.getByRole('checkbox', { name: '比较页眉页脚' }).check();
  await page.waitForFunction(
    (base) => window.__cd?.diff?.stats.total === base + 1,
    scopeBaseline,
    { timeout: 15_000 },
  );
  const scopeOn = await page.evaluate(() => ({
    total: window.__cd.diff.stats.total,
    header: window.__cd.diff.chunks
      .filter((chunk) => (chunk.left?.blockId ?? chunk.right?.blockId ?? '').startsWith('/word/header'))
      .map((chunk) => ({
        kind: chunk.kind,
        left: chunk.left?.text ?? null,
        right: chunk.right?.text ?? null,
      })),
  }));
  check(
    '开启后纳入页眉差异',
    scopeOn.total === scopeBaseline + 1 &&
      scopeOn.header.length === 1 &&
      scopeOn.header[0].kind === 'modified' &&
      Boolean(scopeOn.header[0].left?.includes('机密')) &&
      Boolean(scopeOn.header[0].right?.includes('第二版')),
    JSON.stringify(scopeOn),
  );

  const foundHeader = await seekChunk(page, async () => {
    const label = await detailText(page, '.detail-kind');
    return Boolean(label && label.includes('页眉'));
  });
  check('导航到页眉差异并标注范围', foundHeader);
  if (foundHeader) {
    const guardBefore = await page.evaluate(() => window.__cd.diff.stats.total);
    await page.getByRole('button', { name: '接受右侧' }).click();
    await page.waitForTimeout(400);
    const guardMessage = (await detailText(page, '.status-message')) ?? '';
    const guardAfter = await page.evaluate(() => window.__cd.diff.stats.total);
    check(
      '页眉差异阻止自动接受并提示手动调整',
      guardMessage.includes('页眉') &&
        guardMessage.includes('手动调整') &&
        guardAfter === guardBefore,
      `${guardMessage} | ${guardBefore} -> ${guardAfter}`,
    );
  }

  await page.getByRole('checkbox', { name: '比较页眉页脚' }).uncheck();
  await page.waitForFunction(
    (base) => window.__cd?.diff?.stats.total === base,
    scopeBaseline,
    { timeout: 15_000 },
  );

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

  const batchBefore = await page.evaluate(() => window.__cd.diff.stats.total);
  await page.getByRole('button', { name: '全部接受' }).click();
  await page.waitForFunction(() => window.__cd?.diff?.stats.total === 1, null, {
    timeout: 30_000,
  });
  await page.waitForTimeout(400);
  const batchState = await page.evaluate(() => ({
    stats: window.__cd.diff.stats,
    message: document.querySelector('.status-message')?.textContent ?? '',
  }));
  check(
    '批量接受清除文本与结构差异并恢复格式检测',
    batchBefore > 1 &&
      batchState.stats.modified === 1 &&
      batchState.stats.formatted === 1 &&
      batchState.stats.added === 0 &&
      batchState.stats.deleted === 0,
    `${batchBefore} -> ${JSON.stringify(batchState.stats)}`,
  );
  check(
    '批量接受报告跳过的格式差异',
    batchState.message.includes('批量接受右侧') &&
      batchState.message.includes('跳过 1 处仅格式差异'),
    batchState.message,
  );

  const downloadDir = mkdtempSync(path.join(tmpdir(), 'contract-diff-e2e-'));
  const downloadPromise = page.waitForEvent('download', { timeout: 30_000 });
  await page.getByRole('button', { name: '导出左文档', exact: true }).click();
  const download = await downloadPromise;
  const exportPath = path.join(downloadDir, download.suggestedFilename());
  await download.saveAs(exportPath);
  const header = readFileSync(exportPath).subarray(0, 2).toString('latin1');
  check(
    '导出 DOCX 文件有效',
    header === 'PK' && statSync(exportPath).size > 10_000,
    `${header} ${statSync(exportPath).size}B`,
  );

  const rightDownloadPromise = page.waitForEvent('download', { timeout: 30_000 });
  await page.getByRole('button', { name: '导出右文档', exact: true }).click();
  const rightDownload = await rightDownloadPromise;
  const rightExportPath = path.join(downloadDir, `right-${rightDownload.suggestedFilename()}`);
  await rightDownload.saveAs(rightExportPath);
  const rightHeader = readFileSync(rightExportPath).subarray(0, 2).toString('latin1');
  const rightMessage = await page.evaluate(
    () => document.querySelector('.status-message')?.textContent ?? '',
  );
  check(
    '可导出右侧文档',
    rightHeader === 'PK' &&
      statSync(rightExportPath).size > 10_000 &&
      rightMessage.includes('已导出右文档'),
    `${rightHeader} ${statSync(rightExportPath).size}B ${rightMessage}`,
  );

  // --- header/footer differences stay out of batch accept ---
  await page.getByRole('checkbox', { name: '比较页眉页脚' }).check();
  await page.waitForFunction(() => window.__cd?.diff?.stats.total === 2, null, {
    timeout: 15_000,
  });
  await page.getByRole('button', { name: '全部接受' }).click();
  await page.waitForTimeout(600);
  const storyBatch = await page.evaluate(() => ({
    total: window.__cd.diff.stats.total,
    message: document.querySelector('.status-message')?.textContent ?? '',
  }));
  check(
    '批量接受跳过页眉页脚差异',
    storyBatch.total === 2 && storyBatch.message.includes('页眉/页脚'),
    JSON.stringify(storyBatch),
  );
  await page.getByRole('checkbox', { name: '比较页眉页脚' }).uncheck();
  await page.waitForFunction(() => window.__cd?.diff?.stats.total === 1, null, {
    timeout: 15_000,
  });

  // --- mobile tab scroll preservation ---
  await page.setViewportSize({ width: 480, height: 900 });
  await page.waitForTimeout(500);
  const scrolledTop = await page.evaluate(() => {
    const visible = Array.from(document.querySelectorAll('.pane')).find(
      (el) => getComputedStyle(el).display !== 'none',
    );
    const container = visible?.querySelector('.docx-editor__scroll-container');
    if (!container) return null;
    const range = container.scrollHeight - container.clientHeight;
    container.scrollTop = Math.min(400, Math.max(0, range));
    return { top: container.scrollTop, range };
  });
  check(
    '移动端窗格可滚动',
    scrolledTop !== null && scrolledTop.range > 50 && scrolledTop.top > 50,
    JSON.stringify(scrolledTop),
  );
  await page.locator('.mobile-pane-tabs button').nth(1).click();
  await page.waitForTimeout(400);
  await page.locator('.mobile-pane-tabs button').nth(0).click();
  await page.waitForTimeout(400);
  const restoredTop = await page.evaluate(() => {
    const visible = Array.from(document.querySelectorAll('.pane')).find(
      (el) => getComputedStyle(el).display !== 'none',
    );
    return visible?.querySelector('.docx-editor__scroll-container')?.scrollTop ?? null;
  });
  check(
    '标签切换后恢复滚动位置',
    restoredTop !== null &&
      scrolledTop !== null &&
      Math.abs(restoredTop - scrolledTop.top) < 5,
    `${scrolledTop?.top} -> ${restoredTop}`,
  );
  await page.setViewportSize({ width: 1700, height: 1000 });
  await page.waitForTimeout(500);

  // --- revision + comment scenario: compare the final text and export cleanly ---
  await uploadAndCompare(page, REV_OLD_DOCX, REV_NEW_DOCX);
  await page.waitForFunction(
    () => {
      const diff = window.__cd?.diff;
      const files = Array.from(document.querySelectorAll('.pane-file')).map((el) => el.textContent ?? '');
      return (
        files.some((name) => name.includes('revision-old')) &&
        files.some((name) => name.includes('revision-new')) &&
        document.querySelectorAll('.pane-review').length >= 1 &&
        document.querySelectorAll('.pane-badge--ready').length === 2 &&
        Boolean(diff) &&
        diff.stats.modified === 4
      );
    },
    null,
    { timeout: 90_000 },
  );
  await page.waitForTimeout(600);

  const revision = await page.evaluate(() => {
    const diff = window.__cd?.diff;
    return {
      stats: diff?.stats ?? null,
      chunks: (diff?.chunks ?? []).map((chunk) => ({
        kind: chunk.kind,
        left: chunk.left?.text ?? null,
        right: chunk.right?.text ?? null,
      })),
      chips: Array.from(document.querySelectorAll('.pane-review')).map(
        (el) => el.textContent ?? '',
      ),
      message: document.querySelector('.status-message')?.textContent ?? '',
    };
  });
  check(
    '修订文档按最终稿比对（修改 4，无增删）',
    revision.stats &&
      revision.stats.modified === 4 &&
      revision.stats.added === 0 &&
      revision.stats.deleted === 0,
    JSON.stringify(revision.stats),
  );
  check(
    '修订按最终稿读取（30日 → 45日）',
    revision.chunks.some(
      (chunk) =>
        chunk.left?.includes('30日') &&
        chunk.right?.includes('45日') &&
        !chunk.right.includes('30日'),
    ),
    JSON.stringify(revision.chunks.map((chunk) => [chunk.left, chunk.right])),
  );
  check(
    '窗格展示修订与批注数量',
    revision.chips.some((chip) => chip.includes('修订') && chip.includes('批注 1')),
    revision.chips.join(' | '),
  );
  check(
    '加载提示说明修订比对口径',
    revision.message.includes('含修订') && revision.message.includes('格式检测已暂停'),
    revision.message,
  );
  check('含修订时暂停格式检测', revision.stats?.formatted === 0, String(revision.stats?.formatted));

  const foundRevisionPayment = await seekChunk(page, async () => {
    const text = (await detailText(page, '.detail-left'))?.replace(/\s+/g, ' ').trim();
    return Boolean(text?.includes('30日'));
  });
  check('导航到修订后的付款条款', foundRevisionPayment);
  if (foundRevisionPayment) {
    await page.getByRole('button', { name: '接受右侧' }).click();
    await page.waitForTimeout(1500);
    const accepted = await page.evaluate(() =>
      window.__cd.left
        .getParagraphs()
        .some(
          (para) => para.acceptedText.includes('45日') && !para.acceptedText.includes('30日'),
        ),
    );
    check('接受右侧把最终稿写回左文档', accepted);
  }

  await page.getByRole('button', { name: '全部保留' }).click();
  await page.waitForTimeout(400);
  const keepAll = await page.evaluate(() => ({
    chip: document.querySelector('.chip--kept')?.textContent ?? '',
    message: document.querySelector('.status-message')?.textContent ?? '',
  }));
  check(
    '批量保留左版标记剩余差异',
    keepAll.chip.includes('已保留左版') && keepAll.message.includes('已全部保留'),
    `${keepAll.chip} | ${keepAll.message}`,
  );

  await uploadAndCompare(page, REV_NEW_DOCX, REV_NEW_DOCX);
  await page.waitForFunction(
    () => {
      const diff = window.__cd?.diff;
      const files = Array.from(document.querySelectorAll('.pane-file')).map(
        (el) => el.textContent ?? '',
      );
      return (
        files.filter((name) => name.includes('revision-new')).length >= 2 &&
        document.querySelectorAll('.pane-review').length >= 2 &&
        Boolean(diff) &&
        diff.chunks.length === 0
      );
    },
    null,
    { timeout: 90_000 },
  );
  await page.waitForTimeout(600);

  // --- track-changes mode toggle, revision navigation, and revision export ---
  const trackButtons = page.locator('.pane-track');
  const trackInitial = await page.evaluate(() =>
    Array.from(document.querySelectorAll('.pane-track')).map((el) => ({
      text: el.textContent ?? '',
      pressed: el.getAttribute('aria-pressed'),
    })),
  );
  check(
    '修订模式默认开启',
    trackInitial.length === 2 &&
      trackInitial.every((entry) => entry.text.includes('开') && entry.pressed === 'true'),
    JSON.stringify(trackInitial),
  );
  await trackButtons.nth(0).click();
  await page.waitForTimeout(200);
  const trackAfter = await page.evaluate(() =>
    Array.from(document.querySelectorAll('.pane-track')).map((el) => ({
      text: el.textContent ?? '',
      pressed: el.getAttribute('aria-pressed'),
    })),
  );
  check(
    '关闭左侧修订模式',
    trackAfter[0].text.includes('关') &&
      trackAfter[0].pressed === 'false' &&
      trackAfter[1].text.includes('开') &&
      trackAfter[1].pressed === 'true',
    JSON.stringify(trackAfter),
  );
  await trackButtons.nth(0).click();
  await page.waitForTimeout(200);

  // Revision navigation: both sides hold revision-new.docx (5 revisions).
  const revCountBefore = await page.evaluate(() =>
    Array.from(document.querySelectorAll('.pane-rev-count')).map((el) => el.textContent ?? ''),
  );
  check(
    '修订导航显示计数',
    revCountBefore.length === 2 && revCountBefore.every((text) => text.includes('/')),
    JSON.stringify(revCountBefore),
  );
  await page.locator('.pane').nth(0).locator('.pane-rev-nav').nth(1).click();
  await page.waitForTimeout(200);
  const revStepMessage = await page.evaluate(
    () => document.querySelector('.status-message')?.textContent ?? '',
  );
  check('修订导航更新状态提示', revStepMessage.includes('修订'), revStepMessage);

  // Export with revisions keeps the tracked-change markers.
  const revDownloadPromise = page.waitForEvent('download', { timeout: 30_000 });
  await page.getByRole('button', { name: '导出左文档(含修订)' }).click();
  const revDownload = await revDownloadPromise;
  const revPath = path.join(downloadDir, 'revision-with-revisions.docx');
  await revDownload.saveAs(revPath);
  await page.waitForTimeout(400);
  const revArchive = readFileSync(revPath);
  const revXml = readZipEntry(revArchive, 'word/document.xml').toString('utf8');
  check(
    '含修订导出保留修订标记',
    revXml.includes('<w:ins') || revXml.includes('<w:del'),
  );

  // --- export generates revisions by comparing edited vs original ---
  await uploadAndCompare(page, OLD_DOCX, REV_NEW_DOCX);
  await page.waitForFunction(
    () => {
      const files = Array.from(document.querySelectorAll('.pane-file')).map((el) => el.textContent ?? '');
      return files.some((name) => name.includes('complex-old')) && window.__cd?.left;
    },
    null,
    { timeout: 90_000 },
  );
  await page.waitForTimeout(600);
  // Edit a paragraph in the left document to create a difference vs the original.
  const edited = await page.evaluate(() => {
    const left = window.__cd.left;
    const paras = left.getParagraphs();
    const target = paras.find((p) => p.acceptedText.includes('乙方：恒远设备制造有限公司'));
    if (!target) return false;
    const result = left.exec({
      type: 'replaceAcceptedText',
      match: { blockId: target.blockId, start: 0, length: target.acceptedText.length, expectedText: target.acceptedText },
      text: '乙方：恒远智能装备有限公司',
    });
    return result.ok;
  });
  check('编辑左侧文档文本', edited);
  await page.waitForTimeout(800);

  // --- manual save: dirty marker appears, save persists to the server store ---
  const dirtyAfterEdit = await page.evaluate(() => {
    const dirty = document.querySelector('.pane[data-side="left"] .pane-dirty');
    const saveBtn = document.querySelector('.pane[data-side="left"] .pane-save');
    return {
      dirtyVisible: dirty ? getComputedStyle(dirty).display !== 'none' : false,
      saveDisabled: saveBtn ? saveBtn.disabled : true,
    };
  });
  check(
    '编辑后显示未保存标记且保存按钮可用',
    dirtyAfterEdit.dirtyVisible === true && dirtyAfterEdit.saveDisabled === false,
    JSON.stringify(dirtyAfterEdit),
  );

  await page.locator('.pane[data-side="left"] .pane-save').click();
  await page.waitForTimeout(600);
  const savedState = await page.evaluate(() => {
    const dirty = document.querySelector('.pane[data-side="left"] .pane-dirty');
    const message = document.querySelector('.status-message')?.textContent ?? '';
    return {
      dirtyHidden: dirty ? getComputedStyle(dirty).display === 'none' : true,
      message,
    };
  });
  check(
    '手动保存后未保存标记消失且提示已保存',
    savedState.dirtyHidden === true && savedState.message.includes('已保存'),
    JSON.stringify(savedState),
  );

  // The server store should now hold the edited bytes.
  const savedDoc = await fetch(`${APP_URL}api/docs/left`);
  const savedBytes = Buffer.from(await savedDoc.arrayBuffer());
  const savedXml = readZipEntry(savedBytes, 'word/document.xml').toString('utf8');
  check(
    '服务端文档已更新为编辑后的内容',
    savedDoc.status === 200 && savedXml.includes('恒远智能装备有限公司'),
    `${savedDoc.status} ${savedXml.includes('恒远智能装备有限公司')}`,
  );

  // --- autosave: edit again, wait past the debounce, server updates without clicking save ---
  const editedAgain = await page.evaluate(() => {
    const left = window.__cd.left;
    const paras = left.getParagraphs();
    const target = paras.find((p) => p.acceptedText.includes('乙方：恒远智能装备有限公司'));
    if (!target) return false;
    const result = left.exec({
      type: 'replaceAcceptedText',
      match: { blockId: target.blockId, start: 0, length: target.acceptedText.length, expectedText: target.acceptedText },
      text: '乙方：恒远智能科技有限公司',
    });
    return result.ok;
  });
  check('再次编辑左侧文档文本', editedAgain);
  // Wait past the 2s autosave debounce.
  await page.waitForTimeout(2600);
  const autosavedDoc = await fetch(`${APP_URL}api/docs/left`);
  const autosavedBytes = Buffer.from(await autosavedDoc.arrayBuffer());
  const autosavedXml = readZipEntry(autosavedBytes, 'word/document.xml').toString('utf8');
  check(
    '自动保存后服务端文档已更新',
    autosavedDoc.status === 200 && autosavedXml.includes('恒远智能科技有限公司'),
    `${autosavedDoc.status} ${autosavedXml.includes('恒远智能科技有限公司')}`,
  );

  const genDownloadPromise = page.waitForEvent('download', { timeout: 30_000 });
  await page.getByRole('button', { name: '导出左文档(含修订)' }).click();
  const genDownload = await genDownloadPromise;
  const genPath = path.join(downloadDir, 'generated-revisions.docx');
  await genDownload.saveAs(genPath);
  await page.waitForTimeout(400);
  const genArchive = readFileSync(genPath);
  const genXml = readZipEntry(genArchive, 'word/document.xml').toString('utf8');
  check(
    '导出对比生成修订标记',
    genXml.includes('<w:ins') && genXml.includes('<w:del'),
  );

  // Restore the left document to revision-new.docx for the following clean-export checks.
  await uploadAndCompare(page, REV_NEW_DOCX, REV_NEW_DOCX);
  await page.waitForFunction(
    () => {
      const files = Array.from(document.querySelectorAll('.pane-file')).map((el) => el.textContent ?? '');
      return files.some((name) => name.includes('revision-new')) && window.__cd?.left;
    },
    null,
    { timeout: 90_000 },
  );
  await page.waitForTimeout(600);

  const cleanDownloadPromise = page.waitForEvent('download', { timeout: 30_000 });
  await page.getByRole('button', { name: '导出左文档', exact: true }).click();
  const cleanDownload = await cleanDownloadPromise;
  const cleanPath = path.join(downloadDir, 'revision-clean-export.docx');
  await cleanDownload.saveAs(cleanPath);
  await page.waitForTimeout(400);

  const cleanArchive = readFileSync(cleanPath);
  const exportedXml = readZipEntry(cleanArchive, 'word/document.xml').toString('utf8');
  const exportedText = plainXml(exportedXml);
  check(
    '导出前接受全部修订（无 w:ins / w:del）',
    !exportedXml.includes('<w:ins') && !exportedXml.includes('<w:del'),
  );
  check(
    '导出保留最终稿文本',
    exportedText.includes('45日') &&
      !exportedText.includes('30日') &&
      exportedText.includes('除双方另有书面约定外') &&
      exportedText.includes('，必要时提交仲裁'),
  );
  const commentsXml = readZipEntry(cleanArchive, 'word/comments.xml').toString('utf8');
  check('导出保留批注', commentsXml.includes('付款金额以财务复核为准'));

  const leftReviewBadge = (await page.locator('.pane').nth(0).locator('.pane-review').textContent()) ?? '';
  check('导出后左文档修订计数清零', !leftReviewBadge.includes('修订'), leftReviewBadge);

  // --- responsive layout and language switch ---
  await page.setViewportSize({ width: 480, height: 900 });
  await page.waitForTimeout(600);
  const mobileInitial = await page.evaluate(() => {
    const panes = Array.from(document.querySelectorAll('.pane')).map((el) => ({
      side: el.getAttribute('data-side'),
      display: getComputedStyle(el).display,
    }));
    const tabs = Array.from(document.querySelectorAll('.mobile-pane-tabs button')).map(
      (el) => el.textContent ?? '',
    );
    return { panes, tabs };
  });
  check(
    '窄屏仅显示单侧窗格并出现切换标签',
    mobileInitial.tabs.length === 2 &&
      mobileInitial.panes.filter((pane) => pane.display !== 'none').length === 1 &&
      mobileInitial.panes.find((pane) => pane.display !== 'none')?.side === 'left',
    JSON.stringify(mobileInitial),
  );

  await page.locator('.mobile-pane-tabs button').nth(1).click();
  await page.waitForTimeout(300);
  const mobileSwitched = await page.evaluate(() =>
    Array.from(document.querySelectorAll('.pane')).map((el) => ({
      side: el.getAttribute('data-side'),
      display: getComputedStyle(el).display,
    })),
  );
  check(
    '移动端切换到新版窗格',
    mobileSwitched.find((pane) => pane.side === 'right')?.display !== 'none' &&
      mobileSwitched.find((pane) => pane.side === 'left')?.display === 'none',
    JSON.stringify(mobileSwitched),
  );

  await page.locator('.lang-switch button').nth(1).click();
  await page.waitForTimeout(800);
  const english = await page.evaluate(() => ({
    title: document.querySelector('.brand h1')?.textContent ?? '',
    next: Array.from(document.querySelectorAll('button')).some(
      (button) => button.textContent === 'Next',
    ),
    lang: document.documentElement.lang,
    message: document.querySelector('.status-message')?.textContent ?? '',
  }));
  check(
    '切换英文界面',
    english.title === 'Contract Diff' && english.next && english.lang === 'en',
    JSON.stringify(english),
  );
  check(
    '切换语言不重置状态提示',
    english.message.length > 0 && english.message !== 'Language switched',
    english.message,
  );

  await page.locator('.lang-switch button').nth(0).click();
  await page.waitForTimeout(800);
  const backToZh = await page.evaluate(() => ({
    title: document.querySelector('.brand h1')?.textContent ?? '',
    next: Array.from(document.querySelectorAll('button')).some(
      (button) => button.textContent === '下一处',
    ),
    lang: document.documentElement.lang,
  }));
  check(
    '切回中文界面',
    backToZh.title === '合同差异性比对' && backToZh.next && backToZh.lang === 'zh-CN',
    JSON.stringify(backToZh),
  );

  // --- per-side editing mode toggle ---
  await page.setViewportSize({ width: 1700, height: 1000 });
  await page.waitForTimeout(400);
  const editButtons = page.locator('.pane-mode');
  check('两侧默认开启编辑模式', (await editButtons.count()) === 2);
  const editInitial = await page.evaluate(() =>
    Array.from(document.querySelectorAll('.pane-mode')).map((el) => ({
      text: el.textContent ?? '',
      pressed: el.getAttribute('aria-pressed'),
    })),
  );
  check(
    '编辑模式默认开启',
    editInitial.every((entry) => entry.text.includes('开') && entry.pressed === 'true'),
    JSON.stringify(editInitial),
  );
  await editButtons.nth(0).click();
  await page.waitForTimeout(200);
  const editAfter = await page.evaluate(() =>
    Array.from(document.querySelectorAll('.pane-mode')).map((el) => ({
      text: el.textContent ?? '',
      pressed: el.getAttribute('aria-pressed'),
    })),
  );
  check(
    '关闭左侧编辑模式',
    editAfter[0].text.includes('关') &&
      editAfter[0].pressed === 'false' &&
      editAfter[1].text.includes('开') &&
      editAfter[1].pressed === 'true',
    JSON.stringify(editAfter),
  );
  await editButtons.nth(0).click();
  await page.waitForTimeout(200);
  const editRestored = await page.evaluate(() =>
    Array.from(document.querySelectorAll('.pane-mode')).map((el) => el.getAttribute('aria-pressed')),
  );
  check('重新开启左侧编辑模式', editRestored[0] === 'true', JSON.stringify(editRestored));

  // --- sync scroll toggle ---
  const syncButton = page.getByRole('button', { name: /同步滚动/ });
  const syncInitial = await page.evaluate(() => {
    const button = document.querySelector('.toolbar .toggle');
    return {
      text: button?.textContent ?? '',
      pressed: button?.getAttribute('aria-pressed') ?? '',
    };
  });
  check(
    '同步滚动默认开启',
    syncInitial.text.includes('开') && syncInitial.pressed === 'true',
    JSON.stringify(syncInitial),
  );
  await syncButton.click();
  await page.waitForTimeout(200);
  const syncOff = await page.evaluate(() => {
    const button = document.querySelector('.toolbar .toggle');
    return {
      text: button?.textContent ?? '',
      pressed: button?.getAttribute('aria-pressed') ?? '',
    };
  });
  check(
    '关闭同步滚动',
    syncOff.text.includes('关') && syncOff.pressed === 'false',
    JSON.stringify(syncOff),
  );
  await syncButton.click();
  await page.waitForTimeout(200);
  const syncRestored = await page.evaluate(() => {
    const button = document.querySelector('.toolbar .toggle');
    return {
      text: button?.textContent ?? '',
      pressed: button?.getAttribute('aria-pressed') ?? '',
    };
  });
  check(
    '重新开启同步滚动',
    syncRestored.text.includes('开') && syncRestored.pressed === 'true',
    JSON.stringify(syncRestored),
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
