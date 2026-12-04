import { createReadStream } from 'node:fs';
import { stat } from 'node:fs/promises';
import type { IncomingMessage, ServerResponse } from 'node:http';
import path from 'node:path';
import { pipeline } from 'node:stream/promises';

const MIME: Record<string, string> = {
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

async function statOrNull(target: string) {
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
export async function serveStatic(
  root: string,
  req: IncomingMessage,
  res: ServerResponse,
  pathname: string,
): Promise<boolean> {
  if (req.method !== 'GET' && req.method !== 'HEAD') return false;

  let decoded: string;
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
  res.writeHead(200, {
    'Content-Type': MIME[extension] ?? 'application/octet-stream',
    'Content-Length': info.size,
    'Cache-Control': HASHED_ASSET.test(path.basename(target))
      ? 'public, max-age=31536000, immutable'
      : 'no-cache',
  });
  if (req.method === 'HEAD') {
    res.end();
    return true;
  }
  await pipeline(createReadStream(target), res);
  return true;
}
