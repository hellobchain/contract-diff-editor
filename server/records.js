import { randomUUID } from 'node:crypto';
import { mkdir, readdir, readFile, rename, rm, writeFile } from 'node:fs/promises';
import path from 'node:path';

const RECORD_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const VERSION_ID = /^[0-9a-z]+$/;
/** Newest versions kept per document; older snapshots are pruned. */
export const MAX_VERSIONS = 20;

/**
 * Generic document store, one entry per record under the root:
 *   <recordId>/{left.docx,right.docx,left.original.docx,right.original.docx,meta.json}
 * meta.json holds the file names, creation time, similarity, diff stats and a `type` marker
 * (`'compare'` for dual-document comparisons, `'doc'` for a single standalone document) so
 * the list page can render without re-running the diff. Compare records are one flavour:
 * a single document maps to a `type:'doc'` entry that only owns the `left` side.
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

  versionsDir(id) {
    return path.join(this.dirOf(id), 'versions');
  }

  versionFile(id, versionId) {
    return path.join(this.versionsDir(id), `${versionId}.docx`);
  }

  validVersionId(versionId) {
    return VERSION_ID.test(versionId);
  }

  async readMeta(id) {
    try {
      const meta = JSON.parse(await readFile(this.metaFile(id), 'utf8'));
      // Backward compatibility: older records predate the `type` marker and are comparisons.
      return { type: 'compare', ...meta };
    } catch {
      return null;
    }
  }

  /**
   * Stores one entry. A `type:'compare'` entry (default) owns left + right sides; a
   * `type:'doc'` or `type:'template'` entry owns only the left side (rightBytes may be
   * omitted and is skipped).
   */
  async create(input) {
    await this.init();
    const id = randomUUID();
    const dir = this.dirOf(id);
    await mkdir(dir, { recursive: true });
    const createdAt = new Date().toISOString();
    const meta = {
      id,
      type: input.type ?? 'compare',
      leftName: input.leftName,
      rightName: input.rightName,
      createdAt,
      similarity: input.similarity,
      stats: input.stats,
      category: input.category,
      description: input.description,
    };
    const writes = [
      writeFile(this.fileOf(id, 'left', false), input.leftBytes),
      writeFile(this.fileOf(id, 'left', true), input.leftBytes),
    ];
    if (meta.type !== 'doc' && meta.type !== 'template') {
      writes.push(
        writeFile(this.fileOf(id, 'right', false), input.rightBytes),
        writeFile(this.fileOf(id, 'right', true), input.rightBytes),
      );
    }
    await Promise.all(writes);
    await this.writeMeta(meta);
    return meta;
  }

  /** Convenience for a single standalone document: only the left side is stored. */
  createDocument(input) {
    return this.create({
      type: 'doc',
      leftName: input.leftName,
      leftBytes: input.leftBytes,
    });
  }

  /** Convenience for a contract-clause template: single side plus category/description. */
  createTemplate(input) {
    return this.create({
      type: 'template',
      leftName: input.leftName,
      leftBytes: input.leftBytes,
      category: input.category,
      description: input.description,
    });
  }

  async writeMeta(meta) {
    const temp = `${this.metaFile(meta.id)}.tmp`;
    await writeFile(temp, `${JSON.stringify(meta, null, 2)}\n`, 'utf8');
    await rename(temp, this.metaFile(meta.id));
  }

  async list(type) {
    let entries;
    try {
      entries = await readdir(this.root);
    } catch {
      return [];
    }
    const metas = [];
    for (const id of entries) {
      if (!this.isRecordId(id)) continue;
      const meta = await this.readMeta(id);
      if (meta && (type === undefined || meta.type === type)) metas.push(meta);
    }
    return metas.sort((a, b) => (a.createdAt < b.createdAt ? 1 : -1));
  }

  async load(id) {
    const meta = await this.readMeta(id);
    if (!meta) return null;
    try {
      const left = await readFile(this.fileOf(id, 'left', false));
      if (meta.type === 'doc' || meta.type === 'template') {
        return {
          left: { name: meta.leftName, bytes: left },
        };
      }
      const right = await readFile(this.fileOf(id, 'right', false));
      return {
        left: { name: meta.leftName, bytes: left },
        right: { name: meta.rightName, bytes: right },
      };
    } catch {
      return null;
    }
  }

  /** Writes a snapshot file and returns its version entry (no metadata write). */
  async writeSnapshotFile(id, bytes, note) {
    const versionId = Date.now().toString(36);
    await mkdir(this.versionsDir(id), { recursive: true });
    await writeFile(this.versionFile(id, versionId), bytes);
    return { id: versionId, createdAt: new Date().toISOString(), note };
  }

  /**
   * Records a snapshot of the given bytes as a new version of a document. The newest
   * `MAX_VERSIONS` are kept; older snapshots are pruned from disk and metadata.
   */
  async snapshotVersion(id, { bytes, note }) {
    const meta = await this.readMeta(id);
    if (!meta) return null;
    const entry = await this.writeSnapshotFile(id, bytes, note);
    const versions = meta.versions ?? [];
    versions.unshift(entry);
    meta.versions = versions;
    await this.pruneVersions(meta);
    await this.writeMeta(meta);
    return meta.versions;
  }

  /** Drops the oldest snapshots beyond `MAX_VERSIONS`, removing their files. */
  async pruneVersions(meta) {
    const versions = meta.versions ?? [];
    if (versions.length <= MAX_VERSIONS) return versions;
    const drop = versions.slice(MAX_VERSIONS);
    await Promise.all(
      drop.map((version) => rm(this.versionFile(meta.id, version.id), { force: true })),
    );
    meta.versions = versions.slice(0, MAX_VERSIONS);
    return meta.versions;
  }

  /** Returns the version list (newest first), or an empty array when none exist. */
  async listVersions(id) {
    const meta = await this.readMeta(id);
    return meta?.versions ?? [];
  }

  /** Reads a snapshot's bytes, or null when the version id is invalid or missing. */
  async readVersion(id, versionId) {
    if (!this.validVersionId(versionId)) return null;
    try {
      return await readFile(this.versionFile(id, versionId));
    } catch {
      return null;
    }
  }

  /**
   * Restores a document to a stored snapshot by overwriting its current `left` bytes.
   * Deliberately bypasses the automatic snapshot in `update` so a restore does not itself
   * spawn a new version.
   */
  async restoreVersion(id, versionId) {
    const meta = await this.readMeta(id);
    if (!meta) return false;
    const bytes = await this.readVersion(id, versionId);
    if (!bytes) return false;
    await writeFile(this.fileOf(id, 'left', false), bytes);
    return true;
  }

  /**
   * Writes one side's current bytes back into a record's directory, so edits made in the
   * compare view persist to this record alone (never to a shared store). The `original` bytes
   * are preserved so the export baseline stays the record's original snapshot. When the left
   * side changes, the previous bytes are snapshotted as a version (non-blocking).
   *
   * Optimistic-lock guard: when `input.expectBytes` is provided, the write succeeds only if
   * the record's current bytes for that side still equal `expectBytes` (the base the caller
   * loaded and edited from). On a mismatch the write is skipped entirely and
   * `{ conflict: true, latestBytes }` is returned so the caller can surface a merge prompt.
   * Callers that omit `expectBytes` keep the historical overwrite behaviour (backward
   * compatible with the compare mode).
   */
  async update(id, side, input) {
    const meta = await this.readMeta(id);
    if (!meta) return false;
    if (input.expectBytes !== undefined) {
      const current = await readFile(this.fileOf(id, side, false)).catch(() => null);
      if (current && !current.equals(Buffer.from(input.expectBytes))) {
        return { conflict: true, latestBytes: current };
      }
    }
    if (input.originalBytes) {
      await writeFile(this.fileOf(id, side, true), input.originalBytes);
    }
    if (side === 'left') {
      // Snapshot the previous left bytes before overwriting, unless the caller opts out.
      // The version entry is folded into the same meta write below, so there is no race
      // between the snapshot and the side/name/similarity updates.
      if (!input.skipSnapshot) {
        const previous = await readFile(this.fileOf(id, 'left', false)).catch(() => null);
        if (previous && !previous.equals(Buffer.from(input.bytes))) {
          const entry = await this.writeSnapshotFile(id, previous);
          const versions = meta.versions ?? [];
          versions.unshift(entry);
          meta.versions = versions;
        }
      }
    }
    await writeFile(this.fileOf(id, side, false), input.bytes);
    if (side === 'left' && input.name) meta.leftName = input.name;
    if (side === 'right' && input.name) meta.rightName = input.name;
    if (input.similarity !== undefined) meta.similarity = input.similarity;
    if (input.stats !== undefined) meta.stats = input.stats;
    await this.pruneVersions(meta);
    await this.writeMeta(meta);
    return true;
  }

  async remove(id) {
    await rm(this.dirOf(id), { recursive: true, force: true });
  }
}
