import type { AcceptedTextRange, DocxEditorInstance } from '@docx-editor.dev/core';
import { applyStructurePlan } from '../docx/automation';
import type { ParaIdMap } from '../docx/paraIds';
import type { ChunkEdit, DiffChunk } from './types';

export type AcceptOutcome = {
  ok: boolean;
  changed: boolean;
  message: string;
};

const ok = (changed: boolean, message = ''): AcceptOutcome => ({ ok: true, changed, message });
const fail = (message: string): AcceptOutcome => ({ ok: false, changed: false, message });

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
    return '没有可批量接受的差异';
  }
  const parts: string[] = [];
  if (outcome.modified > 0) parts.push(`修改 ${outcome.modified} 处`);
  if (outcome.inserted > 0) parts.push(`新增 ${outcome.inserted} 段`);
  if (outcome.deleted > 0) parts.push(`删除 ${outcome.deleted} 段`);
  if (outcome.skippedFormat > 0) parts.push(`跳过 ${outcome.skippedFormat} 处仅格式差异`);
  if (outcome.skippedOther > 0) parts.push(`跳过 ${outcome.skippedOther} 处无需修改项`);
  if (outcome.failed > 0) parts.push(`失败 ${outcome.failed} 处，请重新比对后再试`);
  return `批量接受右侧：${parts.join('，')}`;
}

/**
 * Accept every non-kept difference in one pass. Text edits run first (they keep the
 * paragraph structure intact), then all insertions and deletions go through a single
 * structure plan so paragraph handles are resolved once.
 */
export function acceptAllChunks(
  instance: DocxEditorInstance,
  chunks: readonly DiffChunk[],
  paraIds: ParaIdMap,
  kept: ReadonlySet<string> = new Set(),
): BatchAcceptOutcome {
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
      const structure = applyStructurePlan(instance, {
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
  if (!para) return fail('该差异没有左侧段落，无法改写到左文档');
  if (chunk.edits.length === 0) return ok(false, '该差异仅由忽略规则判定，无需修改');

  const edits = [...chunk.edits].sort(
    (a, b) => b.leftStart - a.leftStart || b.leftLength - a.leftLength,
  );

  let applied = 0;
  for (const edit of edits) {
    const planned = planEdit(para.blockId, para.text, edit);
    if (!planned) {
      return fail(`差异位置越界（偏移 ${edit.leftStart}），文档可能已变化，请重新比对`);
    }
    const result = instance.exec({
      type: 'replaceAcceptedText',
      match: planned.range,
      text: planned.text,
    });
    if (!result.ok) {
      return fail(`改写左文档失败：${result.code} ${result.reason}`);
    }
    if (result.changed) applied += 1;
  }
  return ok(applied > 0, applied > 0 ? `已接受 ${applied} 处修改` : '文档没有变化');
}

export function acceptChunkRight(
  instance: DocxEditorInstance,
  chunk: DiffChunk,
  chunks: readonly DiffChunk[],
  index: number,
  paraIds: ParaIdMap,
): AcceptOutcome {
  if (chunk.kind === 'modified') {
    return applyChunkEdits(instance, chunk);
  }

  if (chunk.kind === 'added') {
    if (!chunk.right) return fail('缺少右侧段落内容');
    const anchor = findInsertAnchor(chunks, index);
    const afterParaId = anchor.afterBlockId ? paraIds.get(anchor.afterBlockId) ?? null : null;
    const beforeParaId = anchor.beforeBlockId ? paraIds.get(anchor.beforeBlockId) ?? null : null;
    if (anchor.afterBlockId && !afterParaId) {
      return fail('无法解析插入锚点的段落标识，请重新比对后再试');
    }
    if (anchor.beforeBlockId && !beforeParaId) {
      return fail('无法解析插入锚点的段落标识，请重新比对后再试');
    }
    const outcome = applyStructurePlan(instance, {
      inserts: [{ afterParaId, beforeParaId, texts: [chunk.right.text] }],
      deleteParaIds: [],
    });
    if (outcome.inserted === 0) {
      return fail(`未能定位插入位置（锚点 ${outcome.missingAnchors.join('、') || '缺失'}）`);
    }
    return ok(true, '已把右侧新增段落写入左文档');
  }

  if (chunk.kind === 'deleted') {
    if (!chunk.left) return fail('缺少左侧段落标识');
    const paraId = paraIds.get(chunk.left.blockId);
    if (!paraId) return fail('无法解析左侧段落的段落标识，请重新比对后再试');
    const outcome = applyStructurePlan(instance, {
      inserts: [],
      deleteParaIds: [paraId],
    });
    if (outcome.deleted === 0) {
      return fail(`未能删除段落（标识 ${outcome.missingAnchors.join('、') || paraId}）`);
    }
    return ok(true, '已按右侧删除该段落');
  }

  return fail('未知的差异类型');
}
