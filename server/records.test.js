import { mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { RecordStore } from './records.js';

const dirs = [];

function tempRoot() {
  const dir = mkdtempSync(path.join(tmpdir(), 'records-'));
  dirs.push(dir);
  return dir;
}

afterEach(() => {
  for (const dir of dirs.splice(0)) {
    try {
      rmSync(dir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  }
});

function input(overrides = {}) {
  return {
    leftName: 'old.docx',
    rightName: 'new.docx',
    leftBytes: new Uint8Array([1, 2, 3]),
    rightBytes: new Uint8Array([4, 5, 6]),
    similarity: { ratio: 0.9, leftChars: 10, rightChars: 10, changedChars: 2 },
    stats: { modified: 1, added: 2, deleted: 3, formatted: 0, total: 6, groups: 6 },
    ...overrides,
  };
}

describe('RecordStore', () => {
  it('creates a record and writes files to disk', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    const meta = await store.create(input());

    expect(meta.id).toMatch(/^[0-9a-f-]{36}$/);
    expect(meta.leftName).toBe('old.docx');
    expect(meta.rightName).toBe('new.docx');
    expect(meta.similarity?.ratio).toBe(0.9);
    expect(meta.stats?.modified).toBe(1);

    const files = readdirSync(path.join(store.root, meta.id)).sort();
    expect(files).toEqual([
      'left.docx',
      'left.original.docx',
      'meta.json',
      'right.docx',
      'right.original.docx',
    ]);
  });

  it('lists records newest first', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    const a = await store.create(input({ leftName: 'a.docx' }));
    const b = await store.create(input({ leftName: 'b.docx' }));

    const list = await store.list();
    expect(list.map((r) => r.id)).toEqual([b.id, a.id]);
  });

  it('loads a record with both documents', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    const meta = await store.create(input());

    const loaded = await store.load(meta.id);
    expect(loaded).not.toBeNull();
    expect(loaded.left.name).toBe('old.docx');
    expect(loaded.right.name).toBe('new.docx');
    expect(Array.from(loaded.left.bytes)).toEqual([1, 2, 3]);
    expect(Array.from(loaded.right.bytes)).toEqual([4, 5, 6]);
  });

  it('returns null for an unknown record', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    expect(await store.load('00000000-0000-0000-0000-000000000000')).toBeNull();
  });

  it('deletes a record and its directory', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    const meta = await store.create(input());

    await store.remove(meta.id);
    expect(await store.load(meta.id)).toBeNull();
    expect(await store.list()).toEqual([]);
  });

  it('writes a side back into the record and keeps the original baseline', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    const meta = await store.create(input());

    const updated = await store.update(meta.id, 'left', {
      name: 'old-edited.docx',
      bytes: new Uint8Array([9, 9, 9]),
      originalBytes: new Uint8Array([1, 2, 3]),
    });
    expect(updated).toBe(true);

    const loaded = await store.load(meta.id);
    expect(Array.from(loaded.left.bytes)).toEqual([9, 9, 9]);
    expect(loaded.left.name).toBe('old-edited.docx');
    // Right side untouched.
    expect(Array.from(loaded.right.bytes)).toEqual([4, 5, 6]);
  });

  it('keeps the stored original when no original is provided', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    const meta = await store.create(input());

    await store.update(meta.id, 'left', { name: 'edited.docx', bytes: new Uint8Array([7, 7]) });
    const left = readFileSync(path.join(store.root, meta.id, 'left.original.docx'));
    expect(Array.from(left)).toEqual([1, 2, 3]);
  });

  it('updates similarity and stats along with a side', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    const meta = await store.create(input());

    await store.update(meta.id, 'right', {
      name: 'new-edited.docx',
      bytes: new Uint8Array([8, 8]),
      similarity: { ratio: 0.42, leftChars: 10, rightChars: 11, changedChars: 5 },
      stats: { modified: 2, added: 0, deleted: 1, formatted: 1, total: 4, groups: 3 },
    });

    const loaded = await store.load(meta.id);
    expect(loaded.right.name).toBe('new-edited.docx');
    const metaAfter = await store.readMeta(meta.id);
    expect(metaAfter.similarity).toEqual({
      ratio: 0.42,
      leftChars: 10,
      rightChars: 11,
      changedChars: 5,
    });
    expect(metaAfter.stats).toEqual({
      modified: 2,
      added: 0,
      deleted: 1,
      formatted: 1,
      total: 4,
      groups: 3,
    });
  });

  it('does not clobber similarity/stats when absent', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    const meta = await store.create(input());

    await store.update(meta.id, 'left', { name: 'x.docx', bytes: new Uint8Array([1]) });
    const after = await store.readMeta(meta.id);
    expect(after.similarity).toEqual(input().similarity);
    expect(after.stats).toEqual(input().stats);
  });

  it('returns false when updating an unknown record', async () => {
    const store = new RecordStore(tempRoot());
    await store.init();
    expect(
      await store.update('00000000-0000-0000-0000-000000000000', 'left', {
        name: 'x.docx',
        bytes: new Uint8Array([1]),
      }),
    ).toBe(false);
  });

  it('rejects non-UUID record ids', () => {
    const store = new RecordStore(tempRoot());
    expect(store.isRecordId('not-a-uuid')).toBe(false);
    expect(store.isRecordId('00000000-0000-0000-0000-000000000000')).toBe(true);
  });
});
