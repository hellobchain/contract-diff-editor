import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { DocStore } from './docs';

const dirs: string[] = [];

function tempRoot(): string {
  const dir = mkdtempSync(path.join(tmpdir(), 'docstore-'));
  dirs.push(dir);
  return dir;
}

afterEach(() => {
  for (const dir of dirs.splice(0)) {
    // Best-effort cleanup; the OS temp dir is fine to leave behind on failure.
    try {
      const { rmSync } = require('node:fs') as typeof import('node:fs');
      rmSync(dir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  }
});

describe('DocStore', () => {
  it('saves and loads a document with its original bytes', async () => {
    const store = new DocStore(tempRoot());
    await store.init();
    const bytes = new Uint8Array([1, 2, 3, 4]);
    const originalBytes = new Uint8Array([9, 8, 7, 6]);
    await store.save('left', { name: 'old.docx', bytes, originalBytes });

    const loaded = await store.load('left');
    expect(loaded).not.toBeNull();
    expect(loaded!.name).toBe('old.docx');
    expect(Array.from(loaded!.bytes)).toEqual([1, 2, 3, 4]);
    expect(Array.from(loaded!.originalBytes)).toEqual([9, 8, 7, 6]);
  });

  it('returns null for a side that was never saved', async () => {
    const store = new DocStore(tempRoot());
    await store.init();
    expect(await store.load('right')).toBeNull();
  });

  it('keeps left and right independent', async () => {
    const store = new DocStore(tempRoot());
    await store.init();
    await store.save('left', { name: 'a.docx', bytes: new Uint8Array([1]), originalBytes: new Uint8Array([1]) });
    await store.save('right', { name: 'b.docx', bytes: new Uint8Array([2]), originalBytes: new Uint8Array([2]) });

    const left = await store.load('left');
    const right = await store.load('right');
    expect(left!.name).toBe('a.docx');
    expect(right!.name).toBe('b.docx');
  });

  it('clears a side', async () => {
    const store = new DocStore(tempRoot());
    await store.init();
    await store.save('left', { name: 'a.docx', bytes: new Uint8Array([1]), originalBytes: new Uint8Array([1]) });
    await store.clear('left');
    expect(await store.load('left')).toBeNull();
  });

  it('persists across store instances (same root)', async () => {
    const root = tempRoot();
    const store1 = new DocStore(root);
    await store1.init();
    await store1.save('left', { name: 'a.docx', bytes: new Uint8Array([1, 2]), originalBytes: new Uint8Array([3, 4]) });

    const store2 = new DocStore(root);
    await store2.init();
    const loaded = await store2.load('left');
    expect(loaded!.name).toBe('a.docx');
    expect(Array.from(loaded!.bytes)).toEqual([1, 2]);
  });

  it('writes real files to disk', async () => {
    const root = tempRoot();
    const store = new DocStore(root);
    await store.init();
    await store.save('left', { name: 'a.docx', bytes: new Uint8Array([1, 2]), originalBytes: new Uint8Array([3, 4]) });
    const fileBytes = readFileSync(path.join(root, 'left.docx'));
    expect(Array.from(fileBytes)).toEqual([1, 2]);
  });
});