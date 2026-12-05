import { existsSync, readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import { gzipSync } from 'node:zlib';
import { fileURLToPath } from 'node:url';

const ROOT = fileURLToPath(new URL('..', import.meta.url));
const distDir = path.resolve(ROOT, process.argv[2] ?? 'dist');
const MAX_RAW_BYTES = 160 * 1024;
const MAX_GZIP_BYTES = 64 * 1024;

function fail(message) {
  console.error(`bundle budget check failed: ${message}`);
  process.exit(1);
}

const indexPath = path.join(distDir, 'index.html');
if (!existsSync(indexPath)) {
  fail(`missing ${path.relative(ROOT, indexPath)}; run "vite build" first`);
}

const html = readFileSync(indexPath, 'utf8');
const urls = [
  ...new Set(
    [...html.matchAll(/<(?:script\b[^>]*\bsrc|link\b[^>]*\bhref)="([^"]+\.js)"/gi)]
      .map((match) => match[1])
      .filter((url) => !url.startsWith('http')),
  ),
];
if (urls.length === 0) fail('no entry scripts found in index.html');

let raw = 0;
let gzip = 0;
for (const url of urls) {
  if (/docx-editor/i.test(url)) {
    fail(`${url} is loaded statically; the editor must stay behind a dynamic import`);
  }
  const file = path.join(distDir, url.replace(/^\/+/, ''));
  if (!existsSync(file)) fail(`missing asset ${url}`);
  const bytes = readFileSync(file);
  const gzipBytes = gzipSync(bytes).length;
  raw += bytes.length;
  gzip += gzipBytes;
  console.log(
    `${url} ${(bytes.length / 1024).toFixed(1)} KiB / gzip ${(gzipBytes / 1024).toFixed(1)} KiB`,
  );
}

const assetsDir = path.join(distDir, 'assets');
const lazyEditor = existsSync(assetsDir)
  ? readdirSync(assetsDir).find(
      (name) => /^docx-editor-.+\.js$/.test(name) && !urls.some((url) => url.includes(name)),
    )
  : undefined;
if (!lazyEditor) {
  fail('docx-editor chunk not found as a dynamic import in dist/assets');
}

const summary = `${(raw / 1024).toFixed(1)} KiB raw / gzip ${(gzip / 1024).toFixed(1)} KiB`;
console.log(`entry closure (${urls.length} files): ${summary}`);
if (raw > MAX_RAW_BYTES || gzip > MAX_GZIP_BYTES) {
  fail(
    `entry closure ${summary} exceeds budget ` +
      `${(MAX_RAW_BYTES / 1024).toFixed(0)} KiB raw / gzip ${(MAX_GZIP_BYTES / 1024).toFixed(0)} KiB`,
  );
}
console.log('bundle budget check passed');
