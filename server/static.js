import { createReadStream } from 'node:fs';
import { stat } from 'node:fs/promises';
import path from 'node:path';
import { pipeline } from 'node:stream/promises';

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.map': 'application/json; charset=utf-8',
  '.wasm': 'application/wasm',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.ico': 'image/x-icon',
  '.webp': 'image/webp',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.txt': 'text/plain; charset=utf-8',
};

const HASHED_ASSET = /-[A-Za-z0-9_-]{8,}\.[a-z0-9]+$/;

async function statOrNull(target) {
  try {
    return await stat(target);
  } catch {
    return null;
  }
}

/**
 * Serves the built SPA. Unknown paths without a file extension fall back to
 * `index.html` so client-side routes keep working; returns false when nothing matched.
 */
export async function serveStatic(root, req, res, pathname) {
  if (req.method !== 'GET' && req.method !== 'HEAD') return false;

  let decoded;
  try {
    decoded = decodeURIComponent(pathname);
  } catch {
    return false;
  }

  const resolvedRoot = path.resolve(root);
  let target = path.resolve(resolvedRoot, `.${path.posix.normalize(decoded)}`);
  if (target !== resolvedRoot && !target.startsWith(resolvedRoot + path.sep)) return false;

  let info = await statOrNull(target);
  if (info?.isDirectory()) {
    target = path.join(target, 'index.html');
    info = await statOrNull(target);
  }
  if (!info?.isFile()) {
    if (path.extname(target)) return false;
    target = path.join(resolvedRoot, 'index.html');
    info = await statOrNull(target);
    if (!info?.isFile()) return false;
  }

  const extension = path.extname(target).toLowerCase();
  const size = info.size;
  const baseHeaders = {
    'Content-Type': MIME[extension] ?? 'application/octet-stream',
    'Accept-Ranges': 'bytes',
    'Cache-Control': HASHED_ASSET.test(path.basename(target))
      ? 'public, max-age=31536000, immutable'
      : 'no-cache',
  };

  // HTTP Range / 206 partial responses (single byte-range only, per RFC 7233).
  const rangeHeader = req.headers.range;
  const parsedRange = parseByteRange(rangeHeader, size);
  if (rangeHeader && parsedRange === null) {
    res.writeHead(416, {
      ...baseHeaders,
      'Content-Range': `bytes */${size}`,
    });
    res.end();
    return true;
  }

  if (parsedRange) {
    res.writeHead(206, {
      ...baseHeaders,
      'Content-Length': parsedRange.end - parsedRange.start + 1,
      'Content-Range': `bytes ${parsedRange.start}-${parsedRange.end}/${size}`,
    });
  } else {
    res.writeHead(200, { ...baseHeaders, 'Content-Length': size });
  }

  if (req.method === 'HEAD') {
    res.end();
    return true;
  }
  const stream = parsedRange
    ? createReadStream(target, { start: parsedRange.start, end: parsedRange.end })
    : createReadStream(target);
  await pipeline(stream, res);
  return true;
}

/**
 * Parses a single `/^bytes=(\d*)-(\d*)$/` range clamped to the file size. Returns null for an
 * unsatisfiable/unsupported range (so callers can reply 416), or { start, end } for a valid one.
 */
function parseByteRange(range, size) {
  if (!range || Array.isArray(range)) return undefined; // absent, or slash-separated in HTTP2
  const match = /^bytes=(\d*)-(\d*)$/.exec(range.trim());
  if (!match) return null;
  const startText = match[1];
  const endText = match[2];
  if (startText === '' && endText === '') return null;
  if (startText === '') {
    // Suffix range: last N bytes.
    const suffix = Number(endText);
    if (!Number.isFinite(suffix) || suffix <= 0) return null;
    const start = Math.max(0, size - suffix);
    return { start, end: size - 1 };
  }
  const start = Number(startText);
  const end = endText === '' ? size - 1 : Number(endText);
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || start >= size) return null;
  return { start, end: Math.min(end, size - 1) };
}
