import { randomUUID } from 'node:crypto';
import { mkdir, readdir, readFile, rename, rm, writeFile } from 'node:fs/promises';
import path from 'node:path';

const RECORD_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;

/**
 * Stores comparison records, one directory per record under the root:
 *   <recordId>/{left.docx,right.docx,left.original.docx,right.original.docx,meta.json}
 * meta.json holds the file names, creation time, similarity and diff stats so the list
 * page can render without re-running the diff.
 */
export class RecordStore {
  root;

  constructor(root) {
    this.root = root;
  }

  async init() {
    await mkdir(this.root, { recursive: true });
  }

  isRecordId(id) {
    return RECORD_ID.test(id);
  }

  dirOf(id) {
    return path.join(this.root, id);
  }

  fileOf(id, side, original) {
    return path.join(this.dirOf(id), `${side}${original ? '.original' : ''}.docx`);
  }

  metaFile(id) {
    return path.join(this.dirOf(id), 'meta.json');
  }

  async readMeta(id) {
    try {
      return JSON.parse(await readFile(this.metaFile(id), 'utf8'));
    } catch {
      return null;
    }
  }

  async create(input) {
    await this.init();
    const id = randomUUID();
    const dir = this.dirOf(id);
    await mkdir(dir, { recursive: true });
    const createdAt = new Date().toISOString();
    const meta = {
      id,
      leftName: input.leftName,
      rightName: input.rightName,
      createdAt,
      similarity: input.similarity,
      stats: input.stats,
    };
    await Promise.all([
      writeFile(this.fileOf(id, 'left', false), input.leftBytes),
      writeFile(this.fileOf(id, 'left', true), input.leftBytes),
      writeFile(this.fileOf(id, 'right', false), input.rightBytes),
      writeFile(this.fileOf(id, 'right', true), input.rightBytes),
    ]);
    await this.writeMeta(meta);
    return meta;
  }

  async writeMeta(meta) {
    const temp = `${this.metaFile(meta.id)}.tmp`;
    await writeFile(temp, `${JSON.stringify(meta, null, 2)}\n`, 'utf8');
    await rename(temp, this.metaFile(meta.id));
  }

  async list() {
    let entries = [];
    try {
      entries = await readdir(this.root);
    } catch {
      return [];
    }
    const metas = [];
    for (const id of entries) {
      if (!this.isRecordId(id)) continue;
      const meta = await this.readMeta(id);
      if (meta) metas.push(meta);
    }
    return metas.sort((a, b) => (a.createdAt < b.createdAt ? 1 : -1));
  }

  async load(id) {
    const meta = await this.readMeta(id);
    if (!meta) return null;
    try {
      const [left, right] = await Promise.all([
        readFile(this.fileOf(id, 'left', false)),
        readFile(this.fileOf(id, 'right', false)),
      ]);
      return {
        left: { name: meta.leftName, bytes: left },
        right: { name: meta.rightName, bytes: right },
      };
    } catch {
      return null;
    }
  }

  /**
   * Writes one side's current bytes back into a record's directory, so edits made in the
   * compare view persist to this record alone (never to a shared store). The `original` bytes
   * are preserved so the export baseline stays the record's original snapshot.
   */
  async update(id, side, input) {
    const meta = await this.readMeta(id);
    if (!meta) return false;
    if (input.originalBytes) {
      await writeFile(this.fileOf(id, side, true), input.originalBytes);
    }
    await writeFile(this.fileOf(id, side, false), input.bytes);
    if (side === 'left' && input.name) meta.leftName = input.name;
    if (side === 'right' && input.name) meta.rightName = input.name;
    if (input.similarity !== undefined) meta.similarity = input.similarity;
    if (input.stats !== undefined) meta.stats = input.stats;
    await this.writeMeta(meta);
    return true;
  }

  async remove(id) {
    await rm(this.dirOf(id), { recursive: true, force: true });
  }
}