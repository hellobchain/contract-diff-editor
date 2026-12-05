import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDiffApi } from './diffApi.js';

const remoteResult = () => ({
  chunks: [
    {
      id: 'mod:Left1:l1:Right1:r1',
      kind: 'modified',
      left: { blockId: 'Left1', text: 'one two three' },
      right: { blockId: 'Right1', text: 'one two three four' },
      leftRanges: [{ start: 8, length: 5 }],
      rightRanges: [{ start: 8, length: 10 }],
      leftSensitive: [],
      rightSensitive: [],
      edits: [{ leftStart: 8, leftLength: 5, rightText: 'three four' }],
      sensitiveOnly: false,
      formatChanged: false,
      formatSummary: '',
    },
  ],
  groups: [{ chunks: ['mod:Left1:l1:Right1:r1'] }],
  leftToRight: { Left1: 'Right1' },
  rightToLeft: { Right1: 'Left1' },
  stats: { modified: 1, added: 0, deleted: 0, formatted: 0, total: 1, groups: 1 },
});

const multipartEntries = async (form) => {
  const entries = [];
  for (const [key, value] of form.entries()) {
    entries.push([key, value instanceof Blob ? '<blob>' : value]);
  }
  return entries;
};

afterEach(() => {
  vi.unstubAllGlobals();
});

describe('createDiffApi.compare', () => {
  it('POSTs left/right bytes and maps the flat JSON back to Maps', async () => {
    let capturedUrl = null;
    let capturedInit = null;
    vi.stubGlobal(
      'fetch',
      vi.fn(async (url, init) => {
        capturedUrl = url;
        capturedInit = init;
        return new Response(JSON.stringify(remoteResult()), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        });
      }),
    );

    const api = createDiffApi({ base: 'http://diff.example.com/', headers: {} });
    const result = await api.compare(new Uint8Array([1, 2]), new Uint8Array([3, 4]), {
      leftName: 'a.docx',
      rightName: 'b.docx',
      rules: { whitespace: true },
      includeHeadersFooters: false,
    });

    // Base trailing slash is stripped.
    expect(capturedUrl).toBe('http://diff.example.com/diff');
    expect(capturedInit.method).toBe('POST');
    // Default base resolution (no explicit base → "/api").
    const entries = await multipartEntries(capturedInit.body);
    const keys = entries.map(([k]) => k);
    expect(keys).toContain('left');
    expect(keys).toContain('right');
    expect(keys).toContain('rules');
    expect(keys).toContain('includeHeadersFooters');

    // Maps restored for host-side consumption.
    expect(result.leftToRight instanceof Map).toBe(true);
    expect(result.leftToRight.get('Left1')).toBe('Right1');
    expect(result.rightToLeft instanceof Map).toBe(true);
    expect(result.rightToLeft.get('Right1')).toBe('Left1');
    expect(result.chunks[0].kind).toBe('modified');
  });

  it('defaults to the same-origin /api prefix', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => new Response(JSON.stringify(remoteResult()), { status: 200 })),
    );
    const api = createDiffApi({});
    await api.compare(new Uint8Array([1]), new Uint8Array([2]), {});
    expect(fetch).toHaveBeenCalledWith('/api/diff', expect.anything());
  });

  it('throws the backend error message on failure', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () =>
        new Response(JSON.stringify({ error: '说明性错误' }), { status: 503 }),
      ),
    );
    const api = createDiffApi({ base: 'http://diff.example.com' });
    await expect(api.compare(new Uint8Array([1]), new Uint8Array([2]), {})).rejects.toThrow(
      '说明性错误',
    );
  });

  it('throws when the payload lacks chunks', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => new Response(JSON.stringify({ leftToRight: {} }), { status: 200 })),
    );
    const api = createDiffApi({ base: 'http://diff.example.com' });
    await expect(api.compare(new Uint8Array([1]), new Uint8Array([2]), {})).rejects.toThrow(
      'missing chunks',
    );
  });
});