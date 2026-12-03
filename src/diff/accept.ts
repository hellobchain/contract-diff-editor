import type { AcceptedTextRange, DocxEditorInstance } from '@docx-editor.dev/core';
import type { StructureOutcome, StructurePlan } from '../docx/automation';
import type { ParaIdMap } from '../docx/paraIds';
import { t } from '../i18n';
import type { ChunkEdit, DiffChunk } from './types';

export type AcceptOutcome = {
  ok: boolean;
  changed: boolean;
  message: string;
};

const ok = (changed: boolean, message = ''): AcceptOutcome => ({ ok: true, changed, message });
const fail = (message: string): AcceptOutcome => ({ ok: false, changed: false, message });

async function applyPlan(
  instance: DocxEditorInstance,
  plan: StructurePlan,
): Promise<StructureOutcome> {
  const { applyStructurePlan } = await import('../docx/automation');
  return applyStructurePlan(instance, plan);
}

export interface InsertAnchor {
  afterBlockId: string | null;
  beforeBlockId: string | null;
}

/**
 * Where an added paragraph belongs in the left document: after the nearest preceding
 * paragraph that exists on both sides, otherwise before the nearest following one,
 * otherwise at the top.
 */
export function findInsertAnchor(
  chunks: readonly DiffChunk[],
  index: number,
): InsertAnchor {
  for (let i = index - 1; i >= 0; i -= 1) {
    const chunk = chunks[i];
    if (chunk.kind === 'deleted') continue;
    if (chunk.left) {
      return { afterBlockId: chunk.left.blockId, beforeBlockId: null };
    }
  }
  for (let i = index + 1; i < chunks.length; i += 1) {
    const chunk = chunks[i];
    if (chunk.kind === 'added') continue;
    if (chunk.left) {
      return { afterBlockId: null, beforeBlockId: chunk.left.blockId };
    }
  }
  return { afterBlockId: null, beforeBlockId: null };
}

export interface BatchAcceptOutcome {
  ok: boolean;
  changed: boolean;
  modified: number;
  inserted: number;
  deleted: number;
  skippedFormat: number;
  skippedOther: number;
  failed: number;
  acceptedIds: string[];
  message: string;
}

interface PendingInsert {
  afterParaId: string | null;
  beforeParaId: string | null;
  texts: string[];
  chunkIds: string[];
}

function batchMessage(outcome: BatchAcceptOutcome): string {
  if (
    !outcome.changed &&
    outcome.failed === 0 &&
    outcome.skippedFormat === 0 &&
    outcome.skippedOther === 0
  ) {
    return t('accept.batch.none');
  }
  const parts: string[] = [];
  if (outcome.modified > 0) parts.push(t('accept.batch.modified', { count: outcome.modified }));
  if (outcome.inserted > 0) parts.push(t('accept.batch.inserted', { count: outcome.inserted }));
  if (outcome.deleted > 0) parts.push(t('accept.batch.deleted', { count: outcome.deleted }));
  if (outcome.skippedFormat > 0) {
    parts.push(t('accept.batch.skippedFormat', { count: outcome.skippedFormat }));
  }
  if (outcome.skippedOther > 0) {
    parts.push(t('accept.batch.skippedOther', { count: outcome.skippedOther }));
  }
  if (outcome.failed > 0) parts.push(t('accept.batch.failed', { count: outcome.failed }));
  return t('accept.batch.prefix', { parts: parts.join(t('accept.batch.sep')) });
}

/**
 * Accept every non-kept difference in one pass. Text edits run first (they keep the
 * paragraph structure intact), then all insertions and deletions go through a single
 * structure plan so paragraph handles are resolved once.
 */
export async function acceptAllChunks(
  instance: DocxEditorInstance,
  chunks: readonly DiffChunk[],
  paraIds: ParaIdMap,
  kept: ReadonlySet<string> = new Set(),
): Promise<BatchAcceptOutcome> {
  const outcome: BatchAcceptOutcome = {
    ok: true,
    changed: false,
    modified: 0,
    inserted: 0,
    deleted: 0,
    skippedFormat: 0,
    skippedOther: 0,
    failed: 0,
    acceptedIds: [],
    message: '',
  };
  const inserts = new Map<string, PendingInsert>();
  const deletes: { paraId: string; chunkId: string }[] = [];

  for (let index = 0; index < chunks.length; index += 1) {
    const chunk = chunks[index];
    if (kept.has(chunk.id)) continue;

    if (chunk.kind === 'modified') {
      if (chunk.edits.length === 0) {
        if (chunk.formatChanged) outcome.skippedFormat += 1;
        else outcome.skippedOther += 1;
        continue;
      }
      const result = applyChunkEdits(instance, chunk);
      if (!result.ok) {
        outcome.failed += 1;
      } else if (result.changed) {
        outcome.modified += 1;
        outcome.acceptedIds.push(chunk.id);
      } else {
        outcome.skippedOther += 1;
      }
      continue;
    }

    if (chunk.kind === 'added') {
      if (!chunk.right) {
        outcome.failed += 1;
        continue;
      }
      const anchor = findInsertAnchor(chunks, index);
      const afterParaId = anchor.afterBlockId
        ? paraIds.get(anchor.afterBlockId) ?? null
        : null;
      const beforeParaId = anchor.beforeBlockId
        ? paraIds.get(anchor.beforeBlockId) ?? null
        : null;
      if ((anchor.afterBlockId && !afterParaId) || (anchor.beforeBlockId && !beforeParaId)) {
        outcome.failed += 1;
        continue;
      }
      const key = afterParaId ? `after:${afterParaId}` : beforeParaId ? `before:${beforeParaId}` : 'top';
      let group = inserts.get(key);
      if (!group) {
        group = { afterParaId, beforeParaId, texts: [], chunkIds: [] };
        inserts.set(key, group);
      }
      group.texts.push(chunk.right.text);
      group.chunkIds.push(chunk.id);
      continue;
    }

    if (!chunk.left) {
      outcome.failed += 1;
      continue;
    }
    const paraId = paraIds.get(chunk.left.blockId);
    if (!paraId) {
      outcome.failed += 1;
      continue;
    }
    deletes.push({ paraId, chunkId: chunk.id });
  }

  const structureChunks =
    deletes.length + [...inserts.values()].reduce((sum, group) => sum + group.chunkIds.length, 0);
  if (inserts.size > 0 || deletes.length > 0) {
    try {
      const structure = await applyPlan(instance, {
        inserts: [...inserts.values()].map(({ afterParaId, beforeParaId, texts }) => ({
          afterParaId,
          beforeParaId,
          texts,
        })),
        deleteParaIds: deletes.map((item) => item.paraId),
      });
      outcome.inserted = structure.inserted;
      outcome.deleted = structure.deleted;
      const missing = new Set(structure.missingAnchors);
      for (const group of inserts.values()) {
        const anchorId = group.afterParaId ?? group.beforeParaId;
        if (anchorId && missing.has(anchorId)) {
          outcome.failed += group.chunkIds.length;
        } else {
          outcome.acceptedIds.push(...group.chunkIds);
        }
      }
      for (const item of deletes) {
        if (missing.has(item.paraId)) outcome.failed += 1;
        else outcome.acceptedIds.push(item.chunkId);
      }
    } catch {
      outcome.failed += structureChunks;
    }
  }

  outcome.changed = outcome.modified + outcome.inserted + outcome.deleted > 0;
  outcome.ok = outcome.failed === 0;
  outcome.message = batchMessage(outcome);
  return outcome;
}

interface PlannedEdit {
  range: AcceptedTextRange;
  text: string;
}

function planEdit(blockId: string, paragraphText: string, edit: ChunkEdit): PlannedEdit | null {
  const { leftStart, leftLength, rightText } = edit;
  if (leftStart < 0 || leftLength < 0 || leftStart + leftLength > paragraphText.length) {
    return null;
  }
  return {
    range: {
      blockId,
      start: leftStart,
      length: leftLength,
      expectedText: paragraphText.slice(leftStart, leftStart + leftLength),
    },
    text: rightText,
  };
}

export function applyChunkEdits(
  instance: DocxEditorInstance,
  chunk: DiffChunk,
): AcceptOutcome {
  const para = chunk.left;
  if (!para) return fail(t('accept.noLeft'));
  if (chunk.edits.length === 0) return ok(false, t('accept.ignoredOnly'));

  const edits = [...chunk.edits].sort(
    (a, b) => b.leftStart - a.leftStart || b.leftLength - a.leftLength,
  );

  let applied = 0;
  for (const edit of edits) {
    const planned = planEdit(para.blockId, para.text, edit);
    if (!planned) {
      return fail(t('accept.outOfBounds', { offset: edit.leftStart }));
    }
    const result = instance.exec({
      type: 'replaceAcceptedText',
      match: planned.range,
      text: planned.text,
    });
    if (!result.ok) {
      return fail(t('accept.execFailed', { code: result.code, reason: result.reason }));
    }
    if (result.changed) applied += 1;
  }
  return ok(applied > 0, applied > 0 ? t('accept.applied', { count: applied }) : t('accept.unchanged'));
}

export async function acceptChunkRight(
  instance: DocxEditorInstance,
  chunk: DiffChunk,
  chunks: readonly DiffChunk[],
  index: number,
  paraIds: ParaIdMap,
): Promise<AcceptOutcome> {
  if (chunk.kind === 'modified') {
    return applyChunkEdits(instance, chunk);
  }

  if (chunk.kind === 'added') {
    if (!chunk.right) return fail(t('accept.missingRight'));
    const anchor = findInsertAnchor(chunks, index);
    const afterParaId = anchor.afterBlockId ? paraIds.get(anchor.afterBlockId) ?? null : null;
    const beforeParaId = anchor.beforeBlockId ? paraIds.get(anchor.beforeBlockId) ?? null : null;
    if (anchor.afterBlockId && !afterParaId) {
      return fail(t('accept.anchorUnresolved'));
    }
    if (anchor.beforeBlockId && !beforeParaId) {
      return fail(t('accept.anchorUnresolved'));
    }
    const outcome = await applyPlan(instance, {
      inserts: [{ afterParaId, beforeParaId, texts: [chunk.right.text] }],
      deleteParaIds: [],
    });
    if (outcome.inserted === 0) {
      const anchors = outcome.missingAnchors.join(t('accept.listSep')) || t('detail.empty');
      return fail(t('accept.insertFailed', { anchors }));
    }
    return ok(true, t('accept.inserted'));
  }

  if (chunk.kind === 'deleted') {
    if (!chunk.left) return fail(t('accept.missingLeft'));
    const paraId = paraIds.get(chunk.left.blockId);
    if (!paraId) return fail(t('accept.anchorUnresolved'));
    const outcome = await applyPlan(instance, {
      inserts: [],
      deleteParaIds: [paraId],
    });
    if (outcome.deleted === 0) {
      const id = outcome.missingAnchors.join(t('accept.listSep')) || paraId;
      return fail(t('accept.deleteFailed', { id }));
    }
    return ok(true, t('accept.deleted'));
  }

  return fail(t('accept.unknown'));
}
