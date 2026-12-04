import { mkdir, readFile, rename, rm, writeFile } from 'node:fs/promises';
import path from 'node:path';

/**
 * Persists the two comparison documents on the server disk so a page refresh can restore
 * them. Each side keeps its current bytes and the original bytes (the diff baseline for
 * export). Layout under the root:
 *   left.docx / right.docx            current bytes
 *   left.original.docx / right.original.docx   original bytes
 *   meta.json                         file names
 */
export class DocStore {
  root;

  constructor(root) {
    this.root = root;
  }

  async init() {
    await mkdir(this.root, { recursive: true });
  }

  private fileOf(side, original) {
    return path.join(this.root, `${side}${original ? '.original' : ''}.docx`);
  }

  private metaFile() {
    return path.join(this.root, 'meta.json');
  }

  private async readMeta() {
    try {
      return JSON.parse(await readFile(this.metaFile(), 'utf8'));
    } catch {
      return {};
    }
  }

  private async writeMeta(meta) {
    const temp = `${this.metaFile()}.tmp`;
    await writeFile(temp, `${JSON.stringify(meta, null, 2)}\n`, 'utf8');
    await rename(temp, this.metaFile());
  }

  async save(side, doc) {
    await this.init();
    await Promise.all([
      writeFile(this.fileOf(side, false), doc.bytes),
      writeFile(this.fileOf(side, true), doc.originalBytes),
    ]);
    const meta = await this.readMeta();
    meta[side] = { name: doc.name };
    await this.writeMeta(meta);
  }

  async load(side) {
    const meta = await this.readMeta();
    const entry = meta[side];
    if (!entry) return null;
    try {
      const [bytes, originalBytes] = await Promise.all([
        readFile(this.fileOf(side, false)),
        readFile(this.fileOf(side, true)),
      ]);
      return { name: entry.name, bytes, originalBytes };
    } catch {
      return null;
    }
  }

  async clear(side) {
    await Promise.all([
      rm(this.fileOf(side, false), { force: true }),
      rm(this.fileOf(side, true), { force: true }),
    ]);
    const meta = await this.readMeta();
    delete meta[side];
    await this.writeMeta(meta);
  }
}