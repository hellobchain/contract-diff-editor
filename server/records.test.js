import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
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

  describe('optimistic-lock conflict guard', () => {
    it('writes through when expectBytes matches the current bytes', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.create(input());

      const result = await store.update(meta.id, 'left', {
        name: 'edited.docx',
        bytes: new Uint8Array([9, 9, 9]),
        expectBytes: new Uint8Array([1, 2, 3]),
      });
      expect(result).toBe(true);
      const loaded = await store.load(meta.id);
      expect(Array.from(loaded.left.bytes)).toEqual([9, 9, 9]);
    });

    it('skips the write and reports a conflict when expectBytes is stale', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.create(input());

      // Another session saved first, so the record now holds [7,7,7].
      await store.update(meta.id, 'left', { name: 'x', bytes: new Uint8Array([7, 7, 7]) });

      const result = await store.update(meta.id, 'left', {
        name: 'edited.docx',
        bytes: new Uint8Array([9, 9, 9]),
        expectBytes: new Uint8Array([1, 2, 3]),
      });
      expect(result.conflict).toBe(true);
      expect(Array.from(result.latestBytes)).toEqual([7, 7, 7]);
      // The conflicting write was NOT applied.
      const loaded = await store.load(meta.id);
      expect(Array.from(loaded.left.bytes)).toEqual([7, 7, 7]);
      expect(loaded.left.name).toBe('x');
    });

    it('remains backward-compatible when expectBytes is omitted', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.create(input());

      await store.update(meta.id, 'left', { name: 'x', bytes: new Uint8Array([7, 7, 7]) });
      const result = await store.update(meta.id, 'left', {
        name: 'overwrite.docx',
        bytes: new Uint8Array([9, 9, 9]),
      });
      expect(result).toBe(true);
      const loaded = await store.load(meta.id);
      expect(Array.from(loaded.left.bytes)).toEqual([9, 9, 9]);
    });
  });

  it('rejects non-UUID record ids', () => {
    const store = new RecordStore(tempRoot());
    expect(store.isRecordId('not-a-uuid')).toBe(false);
    expect(store.isRecordId('00000000-0000-0000-0000-000000000000')).toBe(true);
  });

  describe('single documents (type: doc)', () => {
    it('creates a doc that owns only the left side', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createDocument({
        leftName: 'single.docx',
        leftBytes: new Uint8Array([7, 8, 9]),
      });

      expect(meta.type).toBe('doc');
      expect(meta.leftName).toBe('single.docx');
      const files = readdirSync(path.join(store.root, meta.id)).sort();
      expect(files).toEqual(['left.docx', 'left.original.docx', 'meta.json']);
    });

    it('lists docs and compares separately by type', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const doc = await store.createDocument({ leftName: 'd.docx', leftBytes: new Uint8Array([1]) });
      const compare = await store.create(input({ leftName: 'c.docx' }));

      const docs = await store.list('doc');
      const compares = await store.list('compare');
      expect(docs.map((r) => r.id)).toEqual([doc.id]);
      expect(compares.map((r) => r.id)).toEqual([compare.id]);
      // Unknown filter returns nothing.
      expect(await store.list('nope')).toEqual([]);
    });

    it('loads a doc with only a left side', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createDocument({
        leftName: 'd.docx',
        leftBytes: new Uint8Array([1, 2, 3]),
      });

      const loaded = await store.load(meta.id);
      expect(loaded).not.toBeNull();
      expect(loaded.left.name).toBe('d.docx');
      expect(Array.from(loaded.left.bytes)).toEqual([1, 2, 3]);
      expect(loaded.right).toBeUndefined();
    });

    it('backs up an older record without a type as compare', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createDocument({ leftName: 'd.docx', leftBytes: new Uint8Array([1]) });
      // Simulate a legacy meta.json that predates the `type` marker.
      const legacyPath = path.join(store.root, meta.id, 'meta.json');
      const legacy = JSON.parse(readFileSync(legacyPath, 'utf8'));
      delete legacy.type;
      writeFileSync(legacyPath, JSON.stringify(legacy));

      const reRead = await store.readMeta(meta.id);
      expect(reRead.type).toBe('compare');
      expect((await store.list('compare')).map((r) => r.id)).toContain(meta.id);
    });
  });

  describe('versions', () => {
    it('snapshots bytes and lists them newest-first', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createDocument({ leftName: 'd.docx', leftBytes: new Uint8Array([1]) });

      await store.snapshotVersion(meta.id, { bytes: new Uint8Array([9, 9]) });
      await store.snapshotVersion(meta.id, { bytes: new Uint8Array([8, 8]), note: '手动' });

      const versions = await store.listVersions(meta.id);
      expect(versions.length).toBe(2);
      expect(versions[0].note).toBe('手动');
      expect(versions[0].createdAt).toBeTruthy();
      // Newest first.
      expect(versions[0].createdAt >= versions[1].createdAt).toBe(true);
    });

    it('reads a snapshot back and rejects invalid/missing ids', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createDocument({ leftName: 'd.docx', leftBytes: new Uint8Array([1]) });
      await store.snapshotVersion(meta.id, { bytes: new Uint8Array([5, 6, 7]) });
      const versions = await store.listVersions(meta.id);

      const bytes = await store.readVersion(meta.id, versions[0].id);
      expect(Array.from(bytes)).toEqual([5, 6, 7]);
      expect(await store.readVersion(meta.id, 'not-a-version!')).toBeNull();
      expect(await store.readVersion(meta.id, 'zzzz')).toBeNull();
    });

    it('auto-snapshots the previous left bytes on update', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createDocument({ leftName: 'd.docx', leftBytes: new Uint8Array([1]) });

      await store.update(meta.id, 'left', { bytes: new Uint8Array([2]) });
      await store.update(meta.id, 'left', { bytes: new Uint8Array([3]) });

      const versions = await store.listVersions(meta.id);
      // Two changes → two snapshots of the prior bytes.
      expect(versions.length).toBe(2);
      const first = await store.readVersion(meta.id, versions[1].id);
      expect(Array.from(first)).toEqual([1]);
    });

    it('does not snapshot when bytes are unchanged', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createDocument({ leftName: 'd.docx', leftBytes: new Uint8Array([1]) });

      await store.update(meta.id, 'left', { bytes: new Uint8Array([1]) });
      expect(await store.listVersions(meta.id)).toEqual([]);
    });

    it('restores a document to a snapshot without spawning a new version', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createDocument({ leftName: 'd.docx', leftBytes: new Uint8Array([1]) });
      await store.snapshotVersion(meta.id, { bytes: new Uint8Array([9, 9]) });
      const versions = await store.listVersions(meta.id);

      const ok = await store.restoreVersion(meta.id, versions[0].id);
      expect(ok).toBe(true);
      const loaded = await store.load(meta.id);
      expect(Array.from(loaded.left.bytes)).toEqual([9, 9]);
      // Restore must not add a version.
      expect((await store.listVersions(meta.id)).length).toBe(1);
    });

    it('prunes snapshots beyond the cap', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createDocument({ leftName: 'd.docx', leftBytes: new Uint8Array([1]) });
      for (let i = 0; i < 25; i += 1) {
        await store.snapshotVersion(meta.id, { bytes: new Uint8Array([i]) });
      }
      const versions = await store.listVersions(meta.id);
      expect(versions.length).toBe(20);
    });
  });

  describe('templates', () => {
    it('creates a template that owns only the left side with category/description', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createTemplate({
        leftName: '条款.docx',
        leftBytes: new Uint8Array([7, 8, 9]),
        category: '付款',
        description: '付款条款模板',
      });

      expect(meta.type).toBe('template');
      expect(meta.category).toBe('付款');
      expect(meta.description).toBe('付款条款模板');
      const files = readdirSync(path.join(store.root, meta.id)).sort();
      expect(files).toEqual(['left.docx', 'left.original.docx', 'meta.json']);
    });

    it('lists templates separately from docs and compares', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const template = await store.createTemplate({ leftName: 't.docx', leftBytes: new Uint8Array([1]) });
      const doc = await store.createDocument({ leftName: 'd.docx', leftBytes: new Uint8Array([2]) });
      const compare = await store.create(input({ leftName: 'c.docx' }));

      const templates = await store.list('template');
      const docs = await store.list('doc');
      expect(templates.map((r) => r.id)).toEqual([template.id]);
      expect(docs.map((r) => r.id)).toEqual([doc.id]);
      expect((await store.list('compare')).map((r) => r.id)).toEqual([compare.id]);
    });

    it('loads a template with only a left side', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createTemplate({ leftName: 't.docx', leftBytes: new Uint8Array([3, 4]) });

      const loaded = await store.load(meta.id);
      expect(loaded).not.toBeNull();
      expect(loaded.left.name).toBe('t.docx');
      expect(Array.from(loaded.left.bytes)).toEqual([3, 4]);
      expect(loaded.right).toBeUndefined();
    });

    it('removes a template', async () => {
      const store = new RecordStore(tempRoot());
      await store.init();
      const meta = await store.createTemplate({ leftName: 't.docx', leftBytes: new Uint8Array([1]) });

      await store.remove(meta.id);
      expect(await store.load(meta.id)).toBeNull();
      expect((await store.list('template')).length).toBe(0);
    });
  });
});
