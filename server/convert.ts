import { execFile } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';

const execFileAsync = promisify(execFile);

/** Error carrying an HTTP status so the route handler can map it to a response. */
export class ConvertError extends Error {
  status: number;

  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
}

const SOFFICE_CANDIDATES = [
  process.env.SOFFICE_PATH,
  'soffice',
  'libreoffice',
  '/usr/bin/soffice',
  '/usr/bin/libreoffice',
  'C:/Program Files/LibreOffice/program/soffice.exe',
  'C:/Program Files (x86)/LibreOffice/program/soffice.exe',
].filter(Boolean) as string[];

let sofficeBinary: string | null | undefined;

/** Test hook: clears the cached LibreOffice probe so availability can be re-detected. */
export function __resetSofficeCache(): void {
  sofficeBinary = undefined;
}

/** Resolves the LibreOffice binary once; `null` means it is not installed. */
async function resolveSoffice(): Promise<string | null> {
  if (sofficeBinary !== undefined) return sofficeBinary;
  for (const candidate of SOFFICE_CANDIDATES) {
    try {
      await execFileAsync(candidate, ['--version'], { timeout: 10_000 });
      sofficeBinary = candidate;
      return candidate;
    } catch {
      // Try the next candidate.
    }
  }
  sofficeBinary = null;
  return null;
}

function isDocx(data: Buffer): boolean {
  return data.length >= 4 && data[0] === 0x50 && data[1] === 0x4b;
}

/**
 * Converts a legacy `.doc` (OLE2) document to `.docx` using LibreOffice headless.
 * The input is written to a temp dir, converted, read back, and the temp dir is
 * always cleaned up. Throws `ConvertError` when LibreOffice is unavailable or the
 * conversion fails.
 */
export async function convertDocToDocx(input: Buffer, fileName: string): Promise<Buffer> {
  const binary = await resolveSoffice();
  if (!binary) {
    throw new ConvertError(503, '服务端未安装 LibreOffice，无法转换 .doc，请手动另存为 .docx');
  }

  const tmpDir = mkdtempSync(path.join(tmpdir(), 'cd-convert-'));
  const base = path.basename(fileName, path.extname(fileName)) || 'document';
  const inputPath = path.join(tmpDir, `${base}.doc`);
  const outputPath = path.join(tmpDir, `${base}.docx`);
  try {
    writeFileSync(inputPath, input);
    // --env:UserInstallation redirects soffice's first-run profile into the writable
    // temp dir, so a read-only HOME (as in the container) never breaks the conversion.
    await execFileAsync(
      binary,
      [
        '--headless',
        '--norestore',
        `--env:UserInstallation=file://${tmpDir.replace(/\\/g, '/')}/lo-profile`,
        '--convert-to',
        'docx',
        '--outdir',
        tmpDir,
        inputPath,
      ],
      { timeout: 30_000 },
    );
    const output = readFileSync(outputPath);
    if (!isDocx(output)) {
      throw new ConvertError(422, '文档转换失败：产物不是有效的 .docx');
    }
    return output;
  } catch (error) {
    if (error instanceof ConvertError) throw error;
    throw new ConvertError(422, `文档转换失败：${error instanceof Error ? error.message : String(error)}`);
  } finally {
    rmSync(tmpDir, { recursive: true, force: true });
  }
}