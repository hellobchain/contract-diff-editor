import { randomUUID } from 'node:crypto';
import { mkdir, readdir, readFile, rename, rm, writeFile } from 'node:fs/promises';
import path from 'node:path';
import type { Similarity } from '../src/diff/similarity';
import type { DiffStats } from '../src/diff/types';

export interface RecordMeta {
  id: string;
  leftName: string;
  rightName: string;
  createdAt: string;
  similarity: Similarity | null;
  stats: DiffStats | null;
}

export interface RecordDoc {
  name: string;
  bytes: Uint8Array;
}

export interface RecordInput {
  leftName: string;
  rightName: string;
  leftBytes: Uint8Array;
  rightBytes: Uint8Array;
  similarity: Similarity | null;
  stats: DiffStats | null;
}

export interface LoadedRecord {
  left: RecordDoc;
  right: RecordDoc;
}

const RECORD_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;

/**
 * Stores comparison records, one directory per record under the root:
 *   <recordId>/{left.docx,right.docx,left.original.docx,right.original.docx,meta.json}
 * meta.json holds the file names, creation time, similarity and diff stats so the list
 * page can render without re-running the diff.
 */
export class RecordStore {
  root: string;

  constructor(root: string) {
    this.root = root;
  }

  async init(): Promise<void> {
    await mkdir(this.root, { recursive: true });
  }

  isRecordId(id: string): boolean {
    return RECORD_ID.test(id);
  }

  private dirOf(id: string): string {
    return path.join(this.root, id);
  }

  private fileOf(id: string, side: 'left' | 'right', original: boolean): string {
    return path.join(this.dirOf(id), `${side}${original ? '.original' : ''}.docx`);
  }

  private metaFile(id: string): string {
    return path.join(this.dirOf(id), 'meta.json');
  }

  private async readMeta(id: string): Promise<RecordMeta | null> {
    try {
      return JSON.parse(await readFile(this.metaFile(id), 'utf8')) as RecordMeta;
    } catch {
      return null;
    }
  }

  async create(input: RecordInput): Promise<RecordMeta> {
    await this.init();
    const id = randomUUID();
    const dir = this.dirOf(id);
    await mkdir(dir, { recursive: true });
    const createdAt = new Date().toISOString();
    const meta: RecordMeta = {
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

  private async writeMeta(meta: RecordMeta): Promise<void> {
    const temp = `${this.metaFile(meta.id)}.tmp`;
    await writeFile(temp, `${JSON.stringify(meta, null, 2)}\n`, 'utf8');
    await rename(temp, this.metaFile(meta.id));
  }

  async list(): Promise<RecordMeta[]> {
    let entries: string[] = [];
    try {
      entries = await readdir(this.root);
    } catch {
      return [];
    }
    const metas: RecordMeta[] = [];
    for (const id of entries) {
      if (!this.isRecordId(id)) continue;
      const meta = await this.readMeta(id);
      if (meta) metas.push(meta);
    }
    return metas.sort((a, b) => (a.createdAt < b.createdAt ? 1 : -1));
  }

  async load(id: string): Promise<LoadedRecord | null> {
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

  async remove(id: string): Promise<void> {
    await rm(this.dirOf(id), { recursive: true, force: true });
  }
}