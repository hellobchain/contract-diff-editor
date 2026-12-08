import { spawn } from 'node:child_process';
import {
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs';
import { request as httpRequest } from 'node:http';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const PORT = Number(process.env.API_E2E_PORT ?? 8791);
const BASE = `http://127.0.0.1:${PORT}`;
const WORK_DIR = mkdtempSync(path.join(tmpdir(), 'cd-api-'));
const TASKS_DIR = path.join(WORK_DIR, 'tasks');
const DOCS_DIR = path.join(WORK_DIR, 'docs');
const DIST_DIR = path.join(WORK_DIR, 'dist');
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const SAMPLE = (name) => path.join(ROOT, 'samples', name);

const checks = [];
function check(name, ok, detail = '') {
  checks.push({ name, ok: Boolean(ok), detail });
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${detail && !ok ? ` — ${detail}` : ''}`);
}

const serverLog = [];
const server = spawn(process.execPath, ['server/main.js'], {
  cwd: ROOT,
  env: {
    ...process.env,
    APP_HOST: '127.0.0.1',
    APP_PORT: String(PORT),
    TASKS_DIR,
    DOCS_DIR,
    DIST_DIR,
  },
  stdio: ['ignore', 'pipe', 'pipe'],
});
server.stdout.on('data', (chunk) => serverLog.push(chunk.toString()));
server.stderr.on('data', (chunk) => serverLog.push(chunk.toString()));

async function waitForHealth(timeoutMs = 30_000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    try {
      const res = await fetch(`${BASE}/healthz`);
      if (res.ok) return true;
    } catch {
      // Not listening yet.
    }
    await new Promise((resolve) => setTimeout(resolve, 200));
  }
  return false;
}

function filePart(filePath) {
  return new Blob([readFileSync(filePath)], { type: DOCX_MIME });
}

/** `fetch` normalises dot segments before sending, so traversal attempts need a raw request. */
function rawGet(rawPath) {
  return new Promise((resolve, reject) => {
    const req = httpRequest(
      { host: '127.0.0.1', port: PORT, method: 'GET', path: rawPath },
      (res) => {
        res.resume();
        res.on('end', () => resolve(res.statusCode ?? 0));
      },
    );
    req.on('error', reject);
    req.end();
  });
}

async function submit(left, right, options = {}) {
  const form = new FormData();
  form.append('left', filePart(SAMPLE(left)), left);
  form.append('right', filePart(SAMPLE(right)), right);
  if (options.rules) form.append('rules', JSON.stringify(options.rules));
  if (options.includeHeadersFooters !== undefined) {
    form.append('includeHeadersFooters', String(options.includeHeadersFooters));
  }
  return fetch(`${BASE}/api/tasks`, { method: 'POST', body: form });
}

async function readJson(res) {
  const text = await res.text();
  try {
    return JSON.parse(text);
  } catch {
    return { raw: text };
  }
}

async function waitForTask(taskId, timeoutMs = 180_000) {
  const deadline = Date.now() + timeoutMs;
  let state = null;
  while (Date.now() < deadline) {
    const res = await fetch(`${BASE}/api/tasks/${taskId}`);
    if (res.ok) {
      state = await readJson(res);
      if (state.status === 'succeeded' || state.status === 'failed') return state;
    }
    await new Promise((resolve) => setTimeout(resolve, 250));
  }
  return state;
}

async function runTask(left, right, options) {
  const created = await readJson(await submit(left, right, options));
  if (!created.taskId) return { created, state: null, result: null };
  const state = await waitForTask(created.taskId);
  const resultRes = await fetch(`${BASE}/api/tasks/${created.taskId}/result`);
  const result = resultRes.ok ? await readJson(resultRes) : null;
  return { created, state, result, resultStatus: resultRes.status };
}

try {
  mkdirSync(path.join(DIST_DIR, 'assets'), { recursive: true });
  writeFileSync(path.join(DIST_DIR, 'index.html'), '<!doctype html><title>spa</title>');
  writeFileSync(path.join(DIST_DIR, 'assets', 'app-1234abcd.js'), 'console.log(1);');
  writeFileSync(path.join(DIST_DIR, 'assets', 'app-1234abcd.wasm'), '\0asm');

  check('服务启动并响应 /healthz', await waitForHealth(), serverLog.join(''));
  if (!checks.at(-1).ok) throw new Error('server did not start');

  // --- complex pair ---
  const complex = await runTask('complex-old.docx', 'complex-new.docx');
  check(
    '提交任务返回 201 与任务地址',
    complex.created.taskId && complex.created.statusUrl,
    JSON.stringify(complex.created),
  );
  check(
    '任务最终状态为 succeeded',
    complex.state?.status === 'succeeded',
    JSON.stringify(complex.state),
  );
  const complexStats = complex.result?.stats;
  check(
    '统计：修改 8 / 新增 2 / 删除 2 / 格式 1',
    complexStats &&
      complexStats.modified === 8 &&
      complexStats.added === 2 &&
      complexStats.deleted === 2 &&
      complexStats.formatted === 1,
    JSON.stringify(complexStats),
  );
  check(
    '差异条目与统计一致且都落在正文',
    complex.result?.chunks?.length === complexStats?.total &&
      complex.result.chunks.every((chunk) => chunk.scope === 'body'),
    JSON.stringify(complex.result?.chunks?.map((chunk) => chunk.scope)),
  );
  check(
    '结果包含相似度与两侧段落数',
    complex.result?.similarity &&
      complex.result.similarity.ratio > 0 &&
      complex.result.similarity.ratio < 1 &&
      complex.result.left.paragraphs > 0 &&
      complex.result.right.paragraphs > 0,
    JSON.stringify(complex.result?.similarity),
  );
  const firstChunk = complex.result?.chunks?.[0];
  check(
    '差异条目字段齐全',
    firstChunk &&
      typeof firstChunk.id === 'string' &&
      ['modified', 'added', 'deleted'].includes(firstChunk.kind) &&
      Array.isArray(firstChunk.leftRanges) &&
      Array.isArray(firstChunk.rightRanges) &&
      Array.isArray(firstChunk.edits) &&
      typeof firstChunk.formatChanged === 'boolean',
    JSON.stringify(firstChunk),
  );
  check(
    '任务目录保存请求、两侧文档、状态与结果',
    (() => {
      const dir = path.join(TASKS_DIR, complex.created.taskId);
      const files = readdirSync(dir).sort().join(',');
      const request = JSON.parse(readFileSync(path.join(dir, 'request.json'), 'utf8'));
      return (
        files === 'left.docx,request.json,result.json,right.docx,status.json' &&
        request.left.fileName === 'complex-old.docx' &&
        statSync(path.join(dir, 'left.docx')).size === statSync(SAMPLE('complex-old.docx')).size
      );
    })(),
    readdirSync(path.join(TASKS_DIR, complex.created.taskId)).join(','),
  );

  // --- identical pair ---
  const same = await runTask('complex-old.docx', 'complex-old.docx');
  check(
    '同一文档相似度为 100% 且无差异',
    same.state?.status === 'succeeded' &&
      same.result?.similarity.ratio === 1 &&
      same.result.stats.total === 0,
    JSON.stringify({ similarity: same.result?.similarity, stats: same.result?.stats }),
  );

  // --- header/footer scope ---
  const scoped = await runTask('complex-old.docx', 'complex-new.docx', {
    includeHeadersFooters: true,
  });
  check(
    '开启页眉页脚后多出一处页眉差异',
    scoped.state?.status === 'succeeded' &&
      scoped.result.stats.total === complexStats.total + 1 &&
      scoped.result.chunks.filter((chunk) => chunk.scope === 'header').length === 1,
    JSON.stringify(scoped.result?.stats),
  );

  // --- rules echo ---
  const ruled = await runTask('complex-old.docx', 'complex-new.docx', {
    rules: {
      whitespace: false,
      fullwidth: false,
      dates: true,
      companyNames: true,
      companyKeywords: ['华信'],
    },
  });
  check(
    '忽略规则按请求生效并回显',
    ruled.state?.status === 'succeeded' &&
      ruled.result.rules.dates === true &&
      ruled.result.rules.whitespace === false &&
      ruled.result.rules.companyKeywords[0] === '华信',
    JSON.stringify(ruled.result?.rules),
  );

  // --- revision pair ---
  const revision = await runTask('revision-old.docx', 'revision-new.docx');
  check(
    '修订文档按最终稿比对（修改 4，无增删）',
    revision.state?.status === 'succeeded' &&
      revision.result.stats.modified === 4 &&
      revision.result.stats.added === 0 &&
      revision.result.stats.deleted === 0,
    JSON.stringify(revision.result?.stats),
  );
  check(
    '含修订时暂停格式检测',
    revision.result?.formatDetectionPaused === true &&
      revision.result.stats.formatted === 0 &&
      revision.result.right.revisions > 0,
    JSON.stringify({
      paused: revision.result?.formatDetectionPaused,
      revisions: revision.result?.right.revisions,
    }),
  );

  // --- large pair ---
  const large = await runTask('large-old.docx', 'large-new.docx');
  check(
    '大文档统计：修改 81 / 新增 4 / 删除 5',
    large.state?.status === 'succeeded' &&
      large.result.stats.modified === 81 &&
      large.result.stats.added === 4 &&
      large.result.stats.deleted === 5,
    JSON.stringify(large.result?.stats),
  );

  // --- error handling ---
  const emptyForm = new FormData();
  emptyForm.append('note', 'no files');
  const missing = await fetch(`${BASE}/api/tasks`, { method: 'POST', body: emptyForm });
  check('缺少文件返回 400', missing.status === 400, String(missing.status));

  const badFile = new FormData();
  badFile.append('left', new Blob(['not a docx']), 'left.docx');
  badFile.append('right', filePart(SAMPLE('complex-new.docx')), 'complex-new.docx');
  const invalid = await fetch(`${BASE}/api/tasks`, { method: 'POST', body: badFile });
  check('非 DOCX 文件返回 400', invalid.status === 400, String(invalid.status));

  const wrongType = await fetch(`${BASE}/api/tasks`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: '{}',
  });
  check('非 multipart 请求返回 415', wrongType.status === 415, String(wrongType.status));

  const unknown = await fetch(`${BASE}/api/tasks/00000000-0000-4000-8000-000000000000`);
  check('未知任务返回 404', unknown.status === 404, String(unknown.status));

  const encodedTraversal = await rawGet('/api/tasks/..%2F..%2Fetc%2Fpasswd');
  check('编码后的路径穿越返回 404', encodedTraversal === 404, String(encodedTraversal));

  // Dot segments are normalised by URL parsing before routing, so this lands on the SPA
  // fallback instead of any file outside the task or static directories.
  const dotSegments = await fetch(`${BASE}/api/tasks/../../etc/passwd`);
  const dotBody = await dotSegments.text();
  check(
    '点段路径不会读到任务目录之外的文件',
    dotSegments.status === 200 && dotBody.includes('spa'),
    String(dotSegments.status),
  );

  const unknownRoute = await fetch(`${BASE}/api/unknown`);
  check('未知接口返回 404', unknownRoute.status === 404, String(unknownRoute.status));

  // --- result before completion, then delete ---
  const pending = await readJson(await submit('huge-old.docx', 'huge-new.docx'));
  const early = await fetch(`${BASE}/api/tasks/${pending.taskId}/result`);
  check('结果未就绪时返回 409', early.status === 409, String(early.status));
  const pendingState = await waitForTask(pending.taskId, 600_000);
  check('大文档任务可完成', pendingState?.status === 'succeeded', JSON.stringify(pendingState));
  const removed = await fetch(`${BASE}/api/tasks/${pending.taskId}`, { method: 'DELETE' });
  check('删除已完成任务返回 204', removed.status === 204, String(removed.status));
  const afterDelete = await fetch(`${BASE}/api/tasks/${pending.taskId}`);
  check('删除后查询返回 404', afterDelete.status === 404, String(afterDelete.status));

  // --- single-document store (refresh persistence) ---
  const docForm = new FormData();
  docForm.append('file', filePart(SAMPLE('complex-old.docx')), 'complex-old.docx');
  docForm.append('name', 'complex-old.docx');
  const docCreate = await fetch(`${BASE}/api/documents`, { method: 'POST', body: docForm });
  const docMeta = docCreate.status === 201 ? await docCreate.json() : null;
  check(
    '创建单文档返回 201 与 type=doc',
    docCreate.status === 201 && docMeta?.id && docMeta.type === 'doc',
    `${docCreate.status} ${docMeta?.type}`,
  );

  const docList = await fetch(`${BASE}/api/documents`);
  const docArray = docList.status === 200 ? await docList.json() : [];
  check(
    '列出单文档包含刚创建的记录',
    docList.status === 200 && Array.isArray(docArray) && docArray.some((d) => d.id === docMeta?.id),
    `${docList.status} ${docArray.length} docs`,
  );

  const docGet = await fetch(`${BASE}/api/documents/${docMeta?.id}`);
  const docJson = docGet.status === 200 ? await docGet.json() : null;
  check(
    '获取单文档返回 left 字节与文件名',
    docGet.status === 200 &&
      docJson?.left?.name === 'complex-old.docx' &&
      Boolean(docJson.left.bytes),
    `${docGet.status} ${docJson?.left?.name}`,
  );

  const docMissing = await fetch(`${BASE}/api/documents/${'00000000-0000-4000-8000-000000000000'}`);
  check('不存在的文档返回 404', docMissing.status === 404, String(docMissing.status));

  const docDelete = await fetch(`${BASE}/api/documents/${docMeta?.id}`, { method: 'DELETE' });
  check('删除单文档返回 204', docDelete.status === 204, String(docDelete.status));
  const docAfterDelete = await fetch(`${BASE}/api/documents/${docMeta?.id}`);
  check('删除后获取返回 404', docAfterDelete.status === 404, String(docAfterDelete.status));

  // --- version library (snapshot / diff / restore) ---
  const verForm = new FormData();
  verForm.append('file', filePart(SAMPLE('complex-old.docx')), 'ver.docx');
  verForm.append('name', 'ver.docx');
  const verCreate = await fetch(`${BASE}/api/documents`, { method: 'POST', body: verForm });
  const verMeta = verCreate.status === 201 ? await verCreate.json() : null;

  const verEmpty = await fetch(`${BASE}/api/documents/${verMeta?.id}/versions`);
  const verEmptyList = verEmpty.status === 200 ? await verEmpty.json() : null;
  check('新文档版本列表为空', verEmpty.status === 200 && Array.isArray(verEmptyList) && verEmptyList.length === 0);

  // Manual snapshot of the current bytes.
  const snapForm = new FormData();
  snapForm.append('file', filePart(SAMPLE('complex-old.docx')), 'ver.docx');
  snapForm.append('note', '基线');
  const snapRes = await fetch(`${BASE}/api/documents/${verMeta?.id}/versions`, {
    method: 'POST',
    body: snapForm,
  });
  const snapList = snapRes.status === 201 ? await snapRes.json() : null;
  check(
    '手动保存版本返回 201 且含 1 条',
    snapRes.status === 201 && Array.isArray(snapList) && snapList.length === 1,
    `${snapRes.status} ${snapList?.length}`,
  );

  // Save a changed left side → auto-snapshot adds a second version. Doc saves go through the
  // shared record-side endpoint (`/api/records/{id}/sides/left`).
  const saveForm = new FormData();
  saveForm.append('file', filePart(SAMPLE('complex-new.docx')), 'ver.docx');
  saveForm.append('name', 'ver.docx');
  const saveRes = await fetch(`${BASE}/api/records/${verMeta?.id}/sides/left`, {
    method: 'POST',
    body: saveForm,
  });
  const verList = await (await fetch(`${BASE}/api/documents/${verMeta?.id}/versions`)).json();
  check(
    '保存变更后自动生成版本快照',
    saveRes.status === 200 && Array.isArray(verList) && verList.length === 2,
    `${saveRes.status} ${verList?.length}`,
  );

  // Diff current vs the baseline snapshot → returns a compare record.
  const baseline = verList[verList.length - 1];
  const diffRes = await fetch(`${BASE}/api/documents/${verMeta?.id}/diff/${baseline.id}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: '{}',
  });
  const diffMeta = diffRes.status === 201 ? await diffRes.json() : null;
  check(
    '历史差异返回 compare 记录',
    diffRes.status === 201 && diffMeta?.id && diffMeta.type === 'compare',
    `${diffRes.status} ${diffMeta?.type}`,
  );
  const diffLoad = await fetch(`${BASE}/api/records/${diffMeta?.id}`);
  check('历史差异记录可加载', diffLoad.status === 200, String(diffLoad.status));

  // Restore to the baseline snapshot → current bytes equal the baseline.
  const restoreRes = await fetch(`${BASE}/api/documents/${verMeta?.id}/restore/${baseline.id}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: '{}',
  });
  const restored = await (await fetch(`${BASE}/api/documents/${verMeta?.id}`)).json();
  const restoredBytes = Buffer.from(restored.left.bytes, 'base64');
  const baselineBytes = readFileSync(SAMPLE('complex-old.docx'));
  check(
    '一键回退后当前字节等于基线版本',
    restoreRes.status === 200 && restoredBytes.equals(baselineBytes),
    `${restoreRes.status} ${restoredBytes.length}B`,
  );

  const badRestore = await fetch(`${BASE}/api/documents/${verMeta?.id}/restore/zzzz`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: '{}',
  });
  check('回退不存在的版本返回 404', badRestore.status === 404, String(badRestore.status));

  // Optimistic lock: saving with a matching `expect` succeeds; a stale `expect` answers 409
  // with the server's current bytes instead of overwriting.
  const saveFormGood = new FormData();
  saveFormGood.append('file', filePart(SAMPLE('complex-new.docx')), 'g.docx');
  saveFormGood.append('name', 'g.docx');
  saveFormGood.append('expect', filePart(SAMPLE('complex-old.docx')), 'expect.docx');
  const lockGood = await fetch(`${BASE}/api/records/${verMeta?.id}/sides/left`, {
    method: 'POST',
    body: saveFormGood,
  });
  check('expect 匹配时正常保存', lockGood.status === 200, String(lockGood.status));

  // Now the record holds complex-new; saving with the old base as `expect` must conflict.
  const saveFormStale = new FormData();
  saveFormStale.append('file', filePart(SAMPLE('complex-new.docx')), 's.docx');
  saveFormStale.append('name', 's.docx');
  saveFormStale.append('expect', filePart(SAMPLE('complex-old.docx')), 'expect.docx');
  const lockConflict = await fetch(`${BASE}/api/records/${verMeta?.id}/sides/left`, {
    method: 'POST',
    body: saveFormStale,
  });
  const lockBody = lockConflict.status === 409 ? await lockConflict.json() : null;
  check(
    'expect 过期时返回 409 及服务端最新字节',
    lockConflict.status === 409 &&
      lockBody?.conflict === true &&
      typeof lockBody.latestBytes === 'string' &&
      Buffer.from(lockBody.latestBytes, 'base64').equals(readFileSync(SAMPLE('complex-new.docx'))),
    `${lockConflict.status} ${lockBody?.conflict}`,
  );

  await fetch(`${BASE}/api/documents/${verMeta?.id}`, { method: 'DELETE' });
  await fetch(`${BASE}/api/records/${diffMeta?.id}`, { method: 'DELETE' });

  // --- .doc conversion endpoint ---
  const convertGet = await fetch(`${BASE}/api/convert-docx`);
  check('convert-docx 仅支持 POST', convertGet.status === 405, String(convertGet.status));
  const convertText = await fetch(`${BASE}/api/convert-docx`, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain' },
    body: 'not multipart',
  });
  check('convert-docx 非 multipart 返回 415', convertText.status === 415, String(convertText.status));
  const convertNoFile = new FormData();
  convertNoFile.append('name', 'x.doc');
  const convertMissing = await fetch(`${BASE}/api/convert-docx`, {
    method: 'POST',
    body: convertNoFile,
  });
  check('convert-docx 缺文件返回 400', convertMissing.status === 400, String(convertMissing.status));
  const convertWrongExt = new FormData();
  convertWrongExt.append('file', filePart(SAMPLE('complex-old.docx')), 'a.docx');
  const convertExt = await fetch(`${BASE}/api/convert-docx`, { method: 'POST', body: convertWrongExt });
  check('convert-docx 非 .doc 返回 400', convertExt.status === 400, String(convertExt.status));
  // The E2E server has no LibreOffice, so a real .doc upload must fail with 503.
  const convertDoc = new FormData();
  convertDoc.append('file', filePart(SAMPLE('complex-old.docx')), 'legacy.doc');
  const convertUnavailable = await fetch(`${BASE}/api/convert-docx`, {
    method: 'POST',
    body: convertDoc,
  });
  check(
    'convert-docx 无 LibreOffice 返回 503',
    convertUnavailable.status === 503,
    `${convertUnavailable.status} ${await convertUnavailable.text()}`,
  );

  // --- comparison records ---
  const recForm = new FormData();
  recForm.append('left', filePart(SAMPLE('complex-old.docx')), 'complex-old.docx');
  recForm.append('right', filePart(SAMPLE('complex-new.docx')), 'complex-new.docx');
  const recCreate = await fetch(`${BASE}/api/records`, { method: 'POST', body: recForm });
  const recMeta = await readJson(recCreate);
  check(
    '创建比对记录返回 201 与统计',
    recCreate.status === 201 &&
      recMeta.id &&
      recMeta.leftName === 'complex-old.docx' &&
      recMeta.rightName === 'complex-new.docx' &&
      recMeta.stats?.modified === 8 &&
      recMeta.similarity?.ratio > 0,
    JSON.stringify(recMeta),
  );

  const recList = await fetch(`${BASE}/api/records`);
  const recListData = await readJson(recList);
  check(
    '列出比对记录',
    recList.status === 200 &&
      Array.isArray(recListData) &&
      recListData.some((r) => r.id === recMeta.id),
    JSON.stringify(recListData),
  );

  const recLoad = await fetch(`${BASE}/api/records/${recMeta.id}`);
  const recLoaded = await readJson(recLoad);
  check(
    '获取比对记录返回左右文档',
    recLoad.status === 200 &&
      recLoaded.left?.name === 'complex-old.docx' &&
      typeof recLoaded.left?.bytes === 'string' &&
      recLoaded.left.bytes.startsWith('UEs') &&
      recLoaded.right?.name === 'complex-new.docx',
    JSON.stringify({ left: recLoaded.left?.name, right: recLoaded.right?.name }),
  );

  const recMissing = await fetch(`${BASE}/api/records/not-a-uuid`);
  check('未知记录返回 404', recMissing.status === 404, String(recMissing.status));

  const recDelete = await fetch(`${BASE}/api/records/${recMeta.id}`, { method: 'DELETE' });
  check('删除记录返回 204', recDelete.status === 204, String(recDelete.status));
  const recAfterDelete = await fetch(`${BASE}/api/records/${recMeta.id}`);
  check('删除后获取返回 404', recAfterDelete.status === 404, String(recAfterDelete.status));

  // --- static hosting ---
  const index = await fetch(`${BASE}/`);
  const indexBody = await index.text();
  check(
    '静态目录托管 index.html',
    index.status === 200 &&
      index.headers.get('content-type')?.includes('text/html') &&
      indexBody.includes('spa'),
    `${index.status} ${index.headers.get('content-type')}`,
  );
  const fallback = await fetch(`${BASE}/some/client/route`);
  check('未知前端路由回退到 index.html', fallback.status === 200, String(fallback.status));
  const asset = await fetch(`${BASE}/assets/app-1234abcd.js`);
  check(
    '带哈希的静态资源返回长效缓存头',
    asset.status === 200 && asset.headers.get('cache-control')?.includes('immutable'),
    `${asset.status} ${asset.headers.get('cache-control')}`,
  );
  const missingAsset = await fetch(`${BASE}/assets/missing.js`);
  check('缺失的静态资源返回 404', missingAsset.status === 404, String(missingAsset.status));
  // A wrong MIME type makes WebAssembly streaming compilation fail, which breaks the
  // editor's text layout engine.
  const wasm = await fetch(`${BASE}/assets/app-1234abcd.wasm`);
  check(
    'WASM 以 application/wasm 返回',
    wasm.status === 200 && wasm.headers.get('content-type') === 'application/wasm',
    `${wasm.status} ${wasm.headers.get('content-type')}`,
  );
} catch (error) {
  check(
    '接口端到端流程未抛出异常',
    false,
    error instanceof Error ? (error.stack ?? error.message) : String(error),
  );
} finally {
  server.kill('SIGTERM');
  await new Promise((resolve) => setTimeout(resolve, 500));
  if (server.exitCode === null) server.kill('SIGKILL');
  rmSync(WORK_DIR, { recursive: true, force: true });
}

const failed = checks.filter((entry) => !entry.ok);
console.log(`\n${checks.length - failed.length}/${checks.length} 项通过`);
if (failed.length > 0) {
  console.log('\n--- 服务日志 ---');
  console.log(serverLog.join(''));
  process.exitCode = 1;
}
