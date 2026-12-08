import { execFile } from 'node:child_process';
import { readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { convertDocToDocx, convertDocToPdf, __resetSofficeCache } from './convert.js';

// A minimal valid .docx is a ZIP whose first two bytes are "PK".
const FAKE_DOCX = Buffer.concat([Buffer.from('PK'), Buffer.from([3, 4]), Buffer.alloc(64, 0)]);

vi.mock('node:child_process', () => ({
  execFile: vi.fn(),
}));

const execFileMock = vi.mocked(execFile);

afterEach(() => {
  execFileMock.mockReset();
  __resetSofficeCache();
});

describe('convertDocToDocx', () => {
  beforeEach(() => {
    __resetSofficeCache();
    // Simulate LibreOffice being installed: --version succeeds.
    execFileMock.mockImplementation((_bin, args, _opts, cb) => {
      if (args?.[0] === '--version') {
        cb?.(null, 'LibreOffice 7.6', '');
        return {};
      }
      // Conversion: write a fake .docx next to the input.
      const outdir = args?.find((a) => a === '--outdir') ? args[args.indexOf('--outdir') + 1] : '';
      const input = args?.at(-1) ?? '';
      const base = path.basename(input, path.extname(input));
      writeFileSync(path.join(outdir, `${base}.docx`), FAKE_DOCX);
      cb?.(null, '', '');
      return {};
    });
  });

  it('converts a .doc to .docx and returns the bytes', async () => {
    const result = await convertDocToDocx(Buffer.from('fake-doc'), 'contract.doc');
    expect(Buffer.compare(result, FAKE_DOCX)).toBe(0);
  });

  it('passes the correct soffice arguments', async () => {
    await convertDocToDocx(Buffer.from('fake-doc'), '合同.doc');
    const conversionCall = execFileMock.mock.calls.find(([, args]) => args?.[0] === '--headless');
    expect(conversionCall).toBeDefined();
    const [, args] = conversionCall;
    expect(args).toContain('--headless');
    expect(args).toContain('--norestore');
    expect(args).toContain('--convert-to');
    expect(args).toContain('docx');
    expect(args).toContain('--outdir');
    expect(args?.at(-1)?.endsWith('.doc')).toBe(true);
  });

  it('cleans up the temp directory after conversion', async () => {
    const before = new Set(readDirNames(tmpdir()));
    await convertDocToDocx(Buffer.from('fake-doc'), 'contract.doc');
    const after = new Set(readDirNames(tmpdir()));
    // No leftover cd-convert-* dirs.
    const leftovers = [...after].filter((name) => name.startsWith('cd-convert-'));
    expect(leftovers).toEqual([]);
    void before;
  });

  it('throws 503 when LibreOffice is unavailable', async () => {
    execFileMock.mockImplementation((_bin, _args, _opts, cb) => {
      const err = new Error('spawn soffice ENOENT');
      err.code = 'ENOENT';
      cb?.(err, '', '');
      return {};
    });
    await expect(convertDocToDocx(Buffer.from('fake-doc'), 'a.doc')).rejects.toMatchObject({
      status: 503,
    });
  });

  it('throws 422 when the conversion output is not a valid .docx', async () => {
    execFileMock.mockImplementation((_bin, args, _opts, cb) => {
      if (args?.[0] === '--version') {
        cb?.(null, 'LibreOffice 7.6', '');
        return {};
      }
      const outdir = args?.find((a) => a === '--outdir') ? args[args.indexOf('--outdir') + 1] : '';
      const input = args?.at(-1) ?? '';
      const base = path.basename(input, path.extname(input));
      writeFileSync(path.join(outdir, `${base}.docx`), Buffer.from('not a zip'));
      cb?.(null, '', '');
      return {};
    });
    await expect(convertDocToDocx(Buffer.from('fake-doc'), 'a.doc')).rejects.toMatchObject({
      status: 422,
    });
  });

  it('throws 422 when soffice exits with an error', async () => {
    execFileMock.mockImplementation((_bin, args, _opts, cb) => {
      if (args?.[0] === '--version') {
        cb?.(null, 'LibreOffice 7.6', '');
        return {};
      }
      cb?.(new Error('soffice crashed'), '', '');
      return {};
    });
    await expect(convertDocToDocx(Buffer.from('fake-doc'), 'a.doc')).rejects.toMatchObject({
      status: 422,
    });
  });
});

function readDirNames(dir) {
  try {
    return readdirSync(dir);
  } catch {
    return [];
  }
}

describe('convertDocToPdf', () => {
  const FAKE_PDF = Buffer.from('%PDF-1.7 fake pdf content');

  beforeEach(() => {
    __resetSofficeCache();
    execFileMock.mockImplementation((_bin, args, _opts, cb) => {
      if (args?.[0] === '--version') {
        cb?.(null, 'LibreOffice 7.6', '');
        return {};
      }
      const outdir = args?.find((a) => a === '--outdir') ? args[args.indexOf('--outdir') + 1] : '';
      const input = args?.at(-1) ?? '';
      const base = path.basename(input, path.extname(input));
      writeFileSync(path.join(outdir, `${base}.pdf`), FAKE_PDF);
      cb?.(null, '', '');
      return {};
    });
  });

  it('converts a .docx to PDF and returns the bytes', async () => {
    const result = await convertDocToPdf(FAKE_DOCX, 'contract.docx');
    expect(Buffer.compare(result, FAKE_PDF)).toBe(0);
  });

  it('passes --convert-to pdf', async () => {
    await convertDocToPdf(FAKE_DOCX, '合同.docx');
    const conversionCall = execFileMock.mock.calls.find(([, args]) => args?.[0] === '--headless');
    expect(conversionCall).toBeDefined();
    const [, args] = conversionCall;
    expect(args).toContain('--convert-to');
    expect(args).toContain('pdf');
    expect(args?.at(-1)?.endsWith('.docx')).toBe(true);
  });

  it('throws 503 when LibreOffice is unavailable', async () => {
    execFileMock.mockImplementation((_bin, _args, _opts, cb) => {
      const err = new Error('spawn soffice ENOENT');
      err.code = 'ENOENT';
      cb?.(err, '', '');
      return {};
    });
    await expect(convertDocToPdf(FAKE_DOCX, 'a.docx')).rejects.toMatchObject({ status: 503 });
  });

  it('throws 422 when the output is not a valid PDF', async () => {
    execFileMock.mockImplementation((_bin, args, _opts, cb) => {
      if (args?.[0] === '--version') {
        cb?.(null, 'LibreOffice 7.6', '');
        return {};
      }
      const outdir = args?.find((a) => a === '--outdir') ? args[args.indexOf('--outdir') + 1] : '';
      const input = args?.at(-1) ?? '';
      const base = path.basename(input, path.extname(input));
      writeFileSync(path.join(outdir, `${base}.pdf`), Buffer.from('not a pdf'));
      cb?.(null, '', '');
      return {};
    });
    await expect(convertDocToPdf(FAKE_DOCX, 'a.docx')).rejects.toMatchObject({ status: 422 });
  });
});
