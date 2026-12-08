import { createServer } from 'node:http';
import { readFile, readdir } from 'node:fs/promises';
import path from 'node:path';
import { ConvertError, convertDocToDocx, convertDocToPdf } from './convert.js';
import { parseRules, runDiffJob, runTemplateMatchJob } from './diff.js';
import { MultipartError, parseMultipart } from './multipart.js';
import { RecordStore } from './records.js';
import { serveStatic } from './static.js';
import { TaskQueue, TaskStore } from './tasks.js';

const ROOT = path.resolve(import.meta.dirname, '..');
const HOST = process.env.APP_HOST ?? process.env.HOST ?? '0.0.0.0';
const PORT = Number(process.env.APP_PORT ?? process.env.PORT ?? 8080);
const TASKS_DIR = path.resolve(process.env.TASKS_DIR ?? path.join(ROOT, 'tasks'));
const DOCS_DIR = path.resolve(process.env.DOCS_DIR ?? path.join(ROOT, 'docs'));
const SAMPLES_DIR = path.resolve(process.env.SAMPLES_DIR ?? path.join(ROOT, 'samples'));
const DIST_DIR = path.resolve(process.env.DIST_DIR ?? path.join(ROOT, 'dist'));
const MAX_UPLOAD_BYTES = Number(process.env.MAX_UPLOAD_BYTES ?? 64 * 1024 * 1024);
// Comma-separated list of allowed browser origins for CORS (e.g. `APP_CORS_ORIGINS=*` or
// `APP_CORS_ORIGINS=https://a.com,https://b.com`). Empty means CORS is off (same-origin only).
const CORS_ORIGINS = (process.env.APP_CORS_ORIGINS ?? '')
  .split(',')
  .map((origin) => origin.trim())
  .filter(Boolean);

class HttpError extends Error {
  status;

  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

const store = new TaskStore(TASKS_DIR);
const records = new RecordStore(DOCS_DIR);
const queue = new TaskQueue(store, (taskId, request, documents) =>
  runDiffJob({
    taskId,
    leftBytes: documents.left,
    rightBytes: documents.right,
    leftFileName: request.left.fileName,
    rightFileName: request.right.fileName,
    rules: request.rules,
    includeHeadersFooters: request.includeHeadersFooters,
  }),
);

function sendJson(res, status, body) {
  const payload = JSON.stringify(body);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': Buffer.byteLength(payload),
    'Cache-Control': 'no-store',
  });
  res.end(payload);
}

/**
 * Applies CORS response headers when an allow-list is configured. Returns `true` if the request
 * was a preflight that should be short-circuited (OPTIONS with an Origin header), otherwise
 * `false`. When the request origin is not allowed, no CORS header is set and normal handling
 * proceeds (the browser will block the response client-side).
 */
function applyCors(req, res) {
  if (CORS_ORIGINS.length === 0) return false;

  const origin = req.headers.origin;
  const allowed = CORS_ORIGINS.some((candidate) => candidate === '*' || candidate === origin);
  if (!allowed) return false;

  const allowOrigin = CORS_ORIGINS.includes('*') ? '*' : origin;
  res.setHeader('Access-Control-Allow-Origin', allowOrigin);
  if (allowOrigin !== '*') res.setHeader('Vary', 'Origin');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, DELETE, OPTIONS');
  res.setHeader(
    'Access-Control-Allow-Headers',
    req.headers['access-control-request-headers'] ?? 'Content-Type',
  );
  // /convert-docx returns the converted file name in this header; browsers must be able to read it.
  res.setHeader('Access-Control-Expose-Headers', 'X-Doc-Name');

  if (req.method === 'OPTIONS') {
    res.writeHead(204);
    res.end();
    return true;
  }
  return false;
}

async function readBody(req, limit) {
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    const data = chunk;
    size += data.length;
    if (size > limit) throw new HttpError(413, `上传内容超过上限（${limit} 字节）`);
    chunks.push(data);
  }
  return Buffer.concat(chunks);
}

function parseBoolean(value) {
  if (value === undefined) return false;
  const normalized = value.trim().toLowerCase();
  return normalized === 'true' || normalized === '1' || normalized === 'yes' || normalized === 'on';
}

function assertDocx(data, field) {
  if (data.length < 4 || data[0] !== 0x50 || data[1] !== 0x4b) {
    throw new HttpError(400, `${field} 不是有效的 .docx 文件`);
  }
}

async function createTask(req, res) {
  const contentType = req.headers['content-type'] ?? '';
  if (!/multipart\/form-data/i.test(contentType)) {
    throw new HttpError(415, '仅支持 multipart/form-data');
  }

  const body = await readBody(req, MAX_UPLOAD_BYTES);
  let parts;
  try {
    parts = parseMultipart(body, contentType);
  } catch (error) {
    if (error instanceof MultipartError) throw new HttpError(400, error.message);
    throw error;
  }

  const left = parts.find((part) => part.name === 'left');
  const right = parts.find((part) => part.name === 'right');
  if (!left?.fileName || !right?.fileName) throw new HttpError(400, '缺少 left 或 right 文件');
  assertDocx(left.data, 'left');
  assertDocx(right.data, 'right');

  const rulesField = parts.find((part) => part.name === 'rules');
  let rawRules;
  if (rulesField && rulesField.data.length > 0) {
    try {
      rawRules = JSON.parse(rulesField.data.toString('utf8'));
    } catch {
      throw new HttpError(400, 'rules 不是合法的 JSON');
    }
  }
  const includeField = parts.find((part) => part.name === 'includeHeadersFooters');
  const includeHeadersFooters = parseBoolean(includeField?.data.toString('utf8'));

  const state = await store.create({
    leftBytes: left.data,
    rightBytes: right.data,
    leftFileName: left.fileName,
    rightFileName: right.fileName,
    rules: parseRules(rawRules),
    includeHeadersFooters,
  });
  queue.enqueue(state.taskId);

  sendJson(res, 201, {
    taskId: state.taskId,
    status: state.status,
    createdAt: state.createdAt,
    statusUrl: `/api/tasks/${state.taskId}`,
    resultUrl: `/api/tasks/${state.taskId}/result`,
  });
}

function isDocSide(value) {
  return value === 'left' || value === 'right';
}

/**
 * POST /api/template-match — converts an externally produced `template_match` result
 * (contract vs template) into the `chunks[]` shape the browser renders. Multipart fields:
 * `contract` (DOCX), `template` (DOCX), `templateMatch` (JSON).
 */
async function handleTemplateMatch(req, res) {
  if (req.method !== 'POST') throw new HttpError(405, '仅支持 POST /api/template-match');

  const contentType = req.headers['content-type'] ?? '';
  if (!/multipart\/form-data/i.test(contentType)) {
    throw new HttpError(415, '仅支持 multipart/form-data');
  }
  const body = await readBody(req, MAX_UPLOAD_BYTES);
  let parts;
  try {
    parts = parseMultipart(body, contentType);
  } catch (error) {
    if (error instanceof MultipartError) throw new HttpError(400, error.message);
    throw error;
  }

  const contract = parts.find((part) => part.name === 'contract');
  const template = parts.find((part) => part.name === 'template');
  if (!contract?.fileName || !template?.fileName) {
    throw new HttpError(400, '缺少 contract 或 template 文件');
  }
  assertDocx(contract.data, 'contract');
  assertDocx(template.data, 'template');

  const matchField = parts.find((part) => part.name === 'templateMatch');
  if (!matchField || matchField.data.length === 0) {
    throw new HttpError(400, '缺少 templateMatch JSON');
  }
  let templateMatch;
  try {
    templateMatch = JSON.parse(matchField.data.toString('utf8'));
  } catch {
    throw new HttpError(400, 'templateMatch 不是合法的 JSON');
  }

  const result = runTemplateMatchJob({
    contractBytes: contract.data,
    templateBytes: template.data,
    contractFileName: contract.fileName,
    templateFileName: template.fileName,
    templateMatch,
  });
  sendJson(res, 200, result);
}

async function handleConvert(req, res) {
  if (req.method !== 'POST') throw new HttpError(405, '仅支持 POST /api/convert-docx');

  const contentType = req.headers['content-type'] ?? '';
  if (!/multipart\/form-data/i.test(contentType)) {
    throw new HttpError(415, '仅支持 multipart/form-data');
  }
  const body = await readBody(req, MAX_UPLOAD_BYTES);
  let parts;
  try {
    parts = parseMultipart(body, contentType);
  } catch (error) {
    if (error instanceof MultipartError) throw new HttpError(400, error.message);
    throw error;
  }
  const file = parts.find((part) => part.name === 'file');
  if (!file?.fileName) throw new HttpError(400, '缺少 file 文件');
  if (!/\.doc$/i.test(file.fileName)) throw new HttpError(400, '仅支持 .doc 文件转换');

  const converted = await convertDocToDocx(file.data, file.fileName);
  const name = file.fileName.replace(/\.doc$/i, '.docx');
  res.writeHead(200, {
    'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    'Content-Length': converted.byteLength,
    'X-Doc-Name': encodeURIComponent(name),
    'Cache-Control': 'no-store',
  });
  res.end(converted);
}

async function handleExportPdf(req, res) {
  if (req.method !== 'POST') throw new HttpError(405, '仅支持 POST /api/export-pdf');

  const contentType = req.headers['content-type'] ?? '';
  if (!/multipart\/form-data/i.test(contentType)) {
    throw new HttpError(415, '仅支持 multipart/form-data');
  }
  const body = await readBody(req, MAX_UPLOAD_BYTES);
  let parts;
  try {
    parts = parseMultipart(body, contentType);
  } catch (error) {
    if (error instanceof MultipartError) throw new HttpError(400, error.message);
    throw error;
  }
  const file = parts.find((part) => part.name === 'file');
  if (!file?.fileName) throw new HttpError(400, '缺少 file 文件');

  const pdf = await convertDocToPdf(file.data, file.fileName);
  const name = file.fileName.replace(/\.docx$/i, '.pdf');
  res.writeHead(200, {
    'Content-Type': 'application/pdf',
    'Content-Length': pdf.byteLength,
    'X-Doc-Name': encodeURIComponent(name),
    'Cache-Control': 'no-store',
  });
  res.end(pdf);
}

async function handleRecords(req, res, segments) {
  const [recordId] = segments;

  if (!recordId) {
    if (req.method === 'POST') {
      const contentType = req.headers['content-type'] ?? '';
      if (!/multipart\/form-data/i.test(contentType)) {
        throw new HttpError(415, '仅支持 multipart/form-data');
      }
      const body = await readBody(req, MAX_UPLOAD_BYTES);
      let parts;
      try {
        parts = parseMultipart(body, contentType);
      } catch (error) {
        if (error instanceof MultipartError) throw new HttpError(400, error.message);
        throw error;
      }
      const left = parts.find((part) => part.name === 'left');
      const right = parts.find((part) => part.name === 'right');
      if (!left?.fileName || !right?.fileName) throw new HttpError(400, '缺少 left 或 right 文件');
      assertDocx(left.data, 'left');
      assertDocx(right.data, 'right');

      const result = runDiffJob({
        taskId: 'record',
        leftBytes: left.data,
        rightBytes: right.data,
        leftFileName: left.fileName,
        rightFileName: right.fileName,
        rules: parseRules(undefined),
        includeHeadersFooters: false,
      });
      const meta = await records.create({
        leftName: left.fileName,
        rightName: right.fileName,
        leftBytes: left.data,
        rightBytes: right.data,
        similarity: result.similarity,
        stats: result.stats,
      });
      sendJson(res, 201, meta);
      return;
    }
    if (req.method === 'GET') {
      sendJson(res, 200, await records.list());
      return;
    }
    throw new HttpError(405, '仅支持 POST 或 GET');
  }

  if (!records.isRecordId(recordId)) throw new HttpError(404, '记录不存在');

  // Record-scoped side write-back: POST /records/{id}/sides/{side}. This is how edits made
  // in the compare view persist to this record's own directory. There is no shared side store.
  if (segments[1] === 'sides') {
    if (req.method !== 'POST') throw new HttpError(405, '仅支持 POST /records/{id}/sides/{side}');
    const side = segments[2];
    if (!isDocSide(side)) throw new HttpError(404, '未知接口');
    const contentType = req.headers['content-type'] ?? '';
    if (!/multipart\/form-data/i.test(contentType)) {
      throw new HttpError(415, '仅支持 multipart/form-data');
    }
    const body = await readBody(req, MAX_UPLOAD_BYTES);
    let parts;
    try {
      parts = parseMultipart(body, contentType);
    } catch (error) {
      if (error instanceof MultipartError) throw new HttpError(400, error.message);
      throw error;
    }
    const file = parts.find((part) => part.name === 'file');
    if (!file?.fileName) throw new HttpError(400, '缺少 file 文件');
    assertDocx(file.data, 'file');
    const nameField = parts.find((part) => part.name === 'name');
    const originalField = parts.find((part) => part.name === 'original');
    const expectField = parts.find((part) => part.name === 'expect');
    const name = nameField ? nameField.data.toString('utf8') : file.fileName;
    const originalBytes =
      originalField && originalField.data.length > 0 ? originalField.data : null;
    const expectBytes = expectField && expectField.data.length > 0 ? expectField.data : undefined;
    const similarityField = parts.find((part) => part.name === 'similarity');
    const statsField = parts.find((part) => part.name === 'stats');
    let similarity;
    let stats;
    for (const [field, key] of [
      [similarityField, 'similarity'],
      [statsField, 'stats'],
    ]) {
      if (!field || field.data.length === 0) continue;
      try {
        if (key === 'similarity') similarity = JSON.parse(field.data.toString('utf8'));
        else stats = JSON.parse(field.data.toString('utf8'));
      } catch {
        throw new HttpError(400, `${key} 不是合法的 JSON`);
      }
    }
    const updated = await records.update(recordId, side, {
      name,
      bytes: file.data,
      originalBytes,
      expectBytes,
      similarity,
      stats,
    });
    if (!updated) throw new HttpError(404, '记录不存在');
    if (updated.conflict) {
      sendJson(res, 409, {
        conflict: true,
        latestBytes: Buffer.from(updated.latestBytes).toString('base64'),
      });
      return;
    }
    sendJson(res, 200, { recordId, side, name });
    return;
  }

  if (req.method === 'GET') {
    const loaded = await records.load(recordId);
    if (!loaded || !loaded.left) throw new HttpError(404, '记录不存在');
    const body = {
      left: { name: loaded.left.name, bytes: Buffer.from(loaded.left.bytes).toString('base64') },
    };
    if (loaded.right) {
      body.right = {
        name: loaded.right.name,
        bytes: Buffer.from(loaded.right.bytes).toString('base64'),
      };
    }
    sendJson(res, 200, body);
    return;
  }

  if (req.method === 'DELETE') {
    await records.remove(recordId);
    res.writeHead(204).end();
    return;
  }

  throw new HttpError(405, '仅支持 GET 或 DELETE');
}

/**
 * Single-document storage: a `type:'doc'` entry owns only the `left` side. Creation accepts
 * a raw .docx upload; saving edits back reuses `POST /records/{id}/sides/left`, so we only
 * need list / create / load / delete here.
 */
async function handleDocuments(req, res, segments) {
  const [docId] = segments;

  // Template library: list metadata, upload a template, create a document from one, delete.
  if (docId === 'templates') {
    const templateId = segments[1];
    if (!templateId) {
      if (req.method === 'GET') {
        sendJson(res, 200, await records.list('template'));
        return;
      }
      if (req.method === 'POST') {
        const contentType = req.headers['content-type'] ?? '';
        if (!/multipart\/form-data/i.test(contentType)) {
          throw new HttpError(415, '仅支持 multipart/form-data');
        }
        const body = await readBody(req, MAX_UPLOAD_BYTES);
        let parts;
        try {
          parts = parseMultipart(body, contentType);
        } catch (error) {
          if (error instanceof MultipartError) throw new HttpError(400, error.message);
          throw error;
        }
        const file = parts.find((part) => part.name === 'file');
        if (!file?.fileName) throw new HttpError(400, '缺少 file 文件');
        assertDocx(file.data, 'file');
        const categoryField = parts.find((part) => part.name === 'category');
        const descriptionField = parts.find((part) => part.name === 'description');
        const meta = await records.createTemplate({
          leftName: file.fileName,
          leftBytes: file.data,
          category: categoryField ? categoryField.data.toString('utf8') : undefined,
          description: descriptionField ? descriptionField.data.toString('utf8') : undefined,
        });
        sendJson(res, 201, meta);
        return;
      }
      throw new HttpError(405, '仅支持 GET 或 POST');
    }

    if (!records.isRecordId(templateId)) throw new HttpError(404, '模板不存在');

    // POST /documents/templates/{id}/use: create a standalone document from the template.
    if (segments[2] === 'use') {
      if (req.method !== 'POST') throw new HttpError(405, '仅支持 POST /documents/templates/{id}/use');
      const loaded = await records.load(templateId);
      if (!loaded?.left) throw new HttpError(404, '模板不存在');
      const meta = await records.createDocument({
        leftName: loaded.left.name,
        leftBytes: loaded.left.bytes,
      });
      sendJson(res, 201, meta);
      return;
    }

    if (req.method === 'DELETE') {
      await records.remove(templateId);
      res.writeHead(204).end();
      return;
    }

    throw new HttpError(405, '仅支持 POST /use 或 DELETE');
  }

  if (!docId) {
    if (req.method === 'POST') {
      const contentType = req.headers['content-type'] ?? '';
      if (!/multipart\/form-data/i.test(contentType)) {
        throw new HttpError(415, '仅支持 multipart/form-data');
      }
      const body = await readBody(req, MAX_UPLOAD_BYTES);
      let parts;
      try {
        parts = parseMultipart(body, contentType);
      } catch (error) {
        if (error instanceof MultipartError) throw new HttpError(400, error.message);
        throw error;
      }
      const file = parts.find((part) => part.name === 'file');
      if (!file?.fileName) throw new HttpError(400, '缺少 file 文件');
      assertDocx(file.data, 'file');
      const nameField = parts.find((part) => part.name === 'name');
      const name = nameField ? nameField.data.toString('utf8') : file.fileName;
      const meta = await records.createDocument({
        leftName: name,
        leftBytes: file.data,
      });
      sendJson(res, 201, meta);
      return;
    }
    if (req.method === 'GET') {
      sendJson(res, 200, await records.list('doc'));
      return;
    }
    throw new HttpError(405, '仅支持 POST 或 GET');
  }

  if (!records.isRecordId(docId)) throw new HttpError(404, '文档不存在');

  // Version library: list / snapshot / restore / diff against a stored snapshot.
  if (segments[1] === 'versions') {
    if (req.method === 'GET') {
      sendJson(res, 200, await records.listVersions(docId));
      return;
    }
    if (req.method === 'POST') {
      const contentType = req.headers['content-type'] ?? '';
      if (!/multipart\/form-data/i.test(contentType)) {
        throw new HttpError(415, '仅支持 multipart/form-data');
      }
      const body = await readBody(req, MAX_UPLOAD_BYTES);
      let parts;
      try {
        parts = parseMultipart(body, contentType);
      } catch (error) {
        if (error instanceof MultipartError) throw new HttpError(400, error.message);
        throw error;
      }
      const file = parts.find((part) => part.name === 'file');
      if (!file?.fileName) throw new HttpError(400, '缺少 file 文件');
      assertDocx(file.data, 'file');
      const noteField = parts.find((part) => part.name === 'note');
      const note = noteField ? noteField.data.toString('utf8') : undefined;
      const versions = await records.snapshotVersion(docId, { bytes: file.data, note });
      sendJson(res, 201, versions);
      return;
    }
    throw new HttpError(405, '仅支持 GET 或 POST');
  }

  if (segments[1] === 'restore' && segments[2]) {
    if (req.method !== 'POST') throw new HttpError(405, '仅支持 POST /documents/{id}/restore/{vid}');
    const ok = await records.restoreVersion(docId, segments[2]);
    if (!ok) throw new HttpError(404, '版本不存在');
    sendJson(res, 200, { ok: true, version: segments[2] });
    return;
  }

  if (segments[1] === 'diff' && segments[2]) {
    if (req.method !== 'POST') throw new HttpError(405, '仅支持 POST /documents/{id}/diff/{vid}');
    const left = await records.load(docId);
    if (!left?.left) throw new HttpError(404, '文档不存在');
    const versionBytes = await records.readVersion(docId, segments[2]);
    if (!versionBytes) throw new HttpError(404, '版本不存在');
    const result = runDiffJob({
      taskId: 'record',
      leftBytes: left.left.bytes,
      rightBytes: versionBytes,
      leftFileName: left.left.name,
      rightFileName: `版本 ${segments[2]}.docx`,
      rules: parseRules(undefined),
      includeHeadersFooters: false,
    });
    const meta = await records.create({
      type: 'compare',
      leftName: left.left.name,
      rightName: `版本 ${segments[2]}.docx`,
      leftBytes: left.left.bytes,
      rightBytes: versionBytes,
      similarity: result.similarity,
      stats: result.stats,
    });
    sendJson(res, 201, meta);
    return;
  }

  // POST /documents/{id}/compare: builds a compare record that keeps the stored document as
  // the left side and an uploaded "other" version as the right side.
  if (segments[1] === 'compare') {
    if (req.method !== 'POST') throw new HttpError(405, '仅支持 POST /documents/{id}/compare');
    const contentType = req.headers['content-type'] ?? '';
    if (!/multipart\/form-data/i.test(contentType)) {
      throw new HttpError(415, '仅支持 multipart/form-data');
    }
    const body = await readBody(req, MAX_UPLOAD_BYTES);
    let parts;
    try {
      parts = parseMultipart(body, contentType);
    } catch (error) {
      if (error instanceof MultipartError) throw new HttpError(400, error.message);
      throw error;
    }
    const file = parts.find((part) => part.name === 'right');
    if (!file?.fileName) throw new HttpError(400, '缺少 right 文件');
    assertDocx(file.data, 'right');
    const left = await records.load(docId);
    if (!left?.left) throw new HttpError(404, '文档不存在');

    const result = runDiffJob({
      taskId: 'record',
      leftBytes: left.left.bytes,
      rightBytes: file.data,
      leftFileName: left.left.name,
      rightFileName: file.fileName,
      rules: parseRules(undefined),
      includeHeadersFooters: false,
    });
    const meta = await records.create({
      type: 'compare',
      leftName: left.left.name,
      rightName: file.fileName,
      leftBytes: left.left.bytes,
      rightBytes: file.data,
      similarity: result.similarity,
      stats: result.stats,
    });
    sendJson(res, 201, meta);
    return;
  }

  if (req.method === 'GET') {
    const loaded = await records.load(docId);
    if (!loaded || !loaded.left) throw new HttpError(404, '文档不存在');
    sendJson(res, 200, {
      left: { name: loaded.left.name, bytes: Buffer.from(loaded.left.bytes).toString('base64') },
    });
    return;
  }

  if (req.method === 'DELETE') {
    await records.remove(docId);
    res.writeHead(204).end();
    return;
  }

  throw new HttpError(405, '仅支持 GET 或 DELETE');
}

async function handleApi(req, res, segments) {
  const [resource, taskId, action] = segments;
  if (resource === 'convert-docx') {
    await handleConvert(req, res);
    return;
  }
  if (resource === 'export-pdf') {
    await handleExportPdf(req, res);
    return;
  }
  if (resource === 'template-match') {
    await handleTemplateMatch(req, res);
    return;
  }
  if (resource === 'records') {
    await handleRecords(req, res, segments.slice(1));
    return;
  }
  if (resource === 'documents') {
    await handleDocuments(req, res, segments.slice(1));
    return;
  }
  if (resource !== 'tasks') throw new HttpError(404, '未知接口');

  if (!taskId) {
    if (req.method !== 'POST') throw new HttpError(405, '仅支持 POST /api/tasks');
    await createTask(req, res);
    return;
  }

  if (!store.isTaskId(taskId)) throw new HttpError(404, '任务不存在');

  if (!action) {
    if (req.method === 'GET') {
      const state = await store.readState(taskId);
      if (!state) throw new HttpError(404, '任务不存在');
      sendJson(res, 200, state);
      return;
    }
    if (req.method === 'DELETE') {
      const state = await store.readState(taskId);
      if (!state) throw new HttpError(404, '任务不存在');
      if (state.status === 'queued' || state.status === 'running') {
        throw new HttpError(409, '任务正在排队或执行中，无法删除');
      }
      await store.remove(taskId);
      res.writeHead(204).end();
      return;
    }
    throw new HttpError(405, '仅支持 GET 或 DELETE');
  }

  if (action === 'result') {
    if (req.method !== 'GET') throw new HttpError(405, '仅支持 GET');
    const state = await store.readState(taskId);
    if (!state) throw new HttpError(404, '任务不存在');
    if (state.status !== 'succeeded') {
      throw new HttpError(409, `任务状态为 ${state.status}，尚无结果`);
    }
    const result = await store.readResult(taskId);
    if (!result) throw new HttpError(500, '结果文件缺失');
    sendJson(res, 200, result);
    return;
  }

  throw new HttpError(404, '未知接口');
}

async function handle(req, res) {
  const url = new URL(req.url ?? '/', 'http://localhost');
  if (url.pathname === '/healthz') {
    sendJson(res, 200, { status: 'ok' });
    return;
  }
  const segments = url.pathname.split('/').filter(Boolean);
  if (segments[0] === 'api') {
    await handleApi(req, res, segments.slice(1));
    return;
  }
  if (await serveStatic(DIST_DIR, req, res, url.pathname)) return;
  sendJson(res, 404, { error: '未找到资源' });
}

const server = createServer((req, res) => {
  if (applyCors(req, res)) return; // OPTIONS preflight consumed here.
  handle(req, res).catch((error) => {
    if (res.headersSent) {
      res.end();
      return;
    }
    const status =
      error instanceof HttpError
        ? error.status
        : error instanceof ConvertError
          ? error.status
          : 500;
    const message = error instanceof Error ? error.message : String(error);
    if (status >= 500) console.error('[api] 未处理的错误', error);
    sendJson(res, status, { error: message });
  });
});

await store.init();
await records.init();
const recovered = await store.recoverInterrupted();

// Seed the template library from the bundled samples on first boot.
try {
  const existing = await records.list('template');
  if (existing.length === 0) {
    const names = (await readdir(SAMPLES_DIR)).filter((name) => name.toLowerCase().endsWith('.docx'));
    for (const name of names.sort()) {
      const bytes = await readFile(path.join(SAMPLES_DIR, name));
      await records.createTemplate({ leftName: name, leftBytes: bytes, category: '示例' });
    }
    if (names.length > 0) console.log(`[server] 已导入 ${names.length} 个示例模板`);
  }
} catch (error) {
  console.warn('[server] 模板种子导入失败：', error.message);
}

server.listen(PORT, HOST, () => {
  console.log(`[server] 监听 http://${HOST}:${PORT}`);
  console.log(`[server] 静态目录 ${DIST_DIR}`);
  console.log(`[server] 任务目录 ${TASKS_DIR}`);
  console.log(`[server] 比对记录目录 ${DOCS_DIR}`);
  if (recovered > 0) console.log(`[server] 已将 ${recovered} 个中断任务标记为失败`);
});

for (const signal of ['SIGINT', 'SIGTERM']) {
  process.on(signal, () => {
    server.close(() => process.exit(0));
    // Keep the process from hanging on keep-alive sockets.
    setTimeout(() => process.exit(0), 2000).unref();
  });
}
