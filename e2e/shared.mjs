import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export const ROOT = fileURLToPath(new URL('..', import.meta.url));
export const APP_URL = process.env.APP_URL ?? 'http://127.0.0.1:5173/';

const CHROME_CANDIDATES = [
  process.env.CHROME_PATH,
  'C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/usr/bin/google-chrome',
  '/usr/bin/chromium',
].filter(Boolean);

export function findChrome() {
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

export async function ensureDevServer() {
  if (await reachable(APP_URL)) return null;
  const viteBin = path.join(ROOT, 'node_modules', 'vite', 'bin', 'vite.js');
  if (!existsSync(viteBin)) {
    throw new Error('未安装依赖：请先运行 npm install');
  }
  // Start the Node backend first so the Vite proxy can forward /api to it. The backend
  // serves the document store that keeps uploaded docs across a refresh.
  const backendPort = Number(process.env.API_TARGET?.match(/:(\d+)/)?.[1] ?? 8080);
  const backend = spawn(
    process.execPath,
    ['--import', './server/ts-resolve.mjs', 'server/main.ts'],
    {
      cwd: ROOT,
      env: {
        ...process.env,
        APP_HOST: '127.0.0.1',
        APP_PORT: String(backendPort),
        DOCS_DIR: mkdtempSync(path.join(tmpdir(), 'cd-e2e-docs-')),
      },
      stdio: 'ignore',
    },
  );
  const backendDeadline = Date.now() + 30_000;
  while (Date.now() < backendDeadline) {
    if (await reachable(`http://127.0.0.1:${backendPort}/healthz`)) break;
    await new Promise((resolve) => setTimeout(resolve, 300));
  }
  const child = spawn(
    process.execPath,
    [viteBin, '--host', '127.0.0.1', '--port', '5173'],
    { cwd: ROOT, stdio: 'ignore' },
  );
  const deadline = Date.now() + 60_000;
  while (Date.now() < deadline) {
    if (await reachable(APP_URL)) {
      return {
        kill() {
          child.kill();
          backend.kill();
        },
      };
    }
    await new Promise((resolve) => setTimeout(resolve, 500));
  }
  child.kill();
  backend.kill();
  throw new Error('开发服务器启动超时');
}
