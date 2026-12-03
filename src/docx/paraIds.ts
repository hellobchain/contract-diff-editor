import type { DocxEditorInstance } from '@docx-editor.dev/core';

export type ParaIdMap = ReadonlyMap<string, string>;

const BODY_PART_PREFIX = '/word/document.xml#';
const LOOKAHEAD = 8;

/**
 * Maps paragraph `blockId`s (canonical anchors such as `/word/document.xml#0.0.5`)
 * to the `w14:paraId` identities that `scrollToAnchor` and document automation accept.
 */
export function buildParaIdMap(
  instance: DocxEditorInstance,
  paragraphs: readonly { blockId: string; text: string }[] = instance.getParagraphs(),
): ParaIdMap {
  const map = new Map<string, string>();
  let summaries: readonly { paraId?: string; text: string }[];
  try {
    summaries = instance.query({ type: 'paragraphs', container: { part: 'body' } });
  } catch {
    return map;
  }

  let j = 0;
  for (const para of paragraphs) {
    if (!para.blockId.startsWith(BODY_PART_PREFIX)) continue;
    if (j >= summaries.length) break;
    if (summaries[j].text === para.text) {
      if (summaries[j].paraId) map.set(para.blockId, summaries[j].paraId!);
      j += 1;
      continue;
    }
    let ahead = -1;
    for (let k = 1; k <= LOOKAHEAD && j + k < summaries.length; k += 1) {
      if (summaries[j + k].text === para.text) {
        ahead = k;
        break;
      }
    }
    if (ahead > 0) {
      j += ahead;
      if (summaries[j].paraId) map.set(para.blockId, summaries[j].paraId!);
      j += 1;
    }
  }
  return map;
}
