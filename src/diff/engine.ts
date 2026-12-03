import type { DiffChunk, DiffGroup, DiffResult, ParaInfo } from './types';
import type { IgnoreRules } from './normalize';
import { DEFAULT_RULES } from './normalize';
import { buildSections, hashText } from './clause';
import { alignParagraphs, pairSections } from './pairing';
import { diffParagraphs } from './wordDiff';

function chunkId(kind: string, left: ParaInfo | undefined, right: ParaInfo | undefined): string {
  return [
    kind,
    left?.blockId ?? '',
    hashText(left?.text ?? ''),
    right?.blockId ?? '',
    hashText(right?.text ?? ''),
  ].join(':');
}

export function computeDiff(
  leftParagraphs: readonly ParaInfo[],
  rightParagraphs: readonly ParaInfo[],
  rules: IgnoreRules = DEFAULT_RULES,
): DiffResult {
  const leftSections = buildSections(leftParagraphs);
  const rightSections = buildSections(rightParagraphs);
  const sectionPairs = pairSections(leftSections, rightSections, rules);

  const chunks: DiffChunk[] = [];
  const groups: DiffGroup[] = [];
  const leftToRight = new Map<string, string>();
  const rightToLeft = new Map<string, string>();
  let currentGroup: DiffChunk[] = [];

  const flushGroup = () => {
    if (currentGroup.length > 0) {
      groups.push({ chunks: currentGroup });
      currentGroup = [];
    }
  };

  const pushChunk = (chunk: DiffChunk) => {
    chunks.push(chunk);
    currentGroup.push(chunk);
  };

  for (const pair of sectionPairs) {
    if (pair.left && pair.right) {
      const steps = alignParagraphs(pair.left.paragraphs, pair.right.paragraphs, rules);
      for (const step of steps) {
        if (step.type === 'pair') {
          leftToRight.set(step.left.blockId, step.right.blockId);
          rightToLeft.set(step.right.blockId, step.left.blockId);
          const diff = diffParagraphs(step.left.text, step.right.text, rules);
          if (!diff.kept) {
            flushGroup();
            continue;
          }
          pushChunk({
            id: chunkId('mod', step.left, step.right),
            kind: 'modified',
            left: step.left,
            right: step.right,
            leftRanges: diff.leftRanges,
            rightRanges: diff.rightRanges,
            leftSensitive: diff.leftSensitive,
            rightSensitive: diff.rightSensitive,
            edits: diff.edits,
            sensitiveOnly: diff.sensitiveOnly,
          });
        } else if (step.type === 'left') {
          pushChunk({
            id: chunkId('del', step.left, undefined),
            kind: 'deleted',
            left: step.left,
            leftRanges: step.left.text.length
              ? [{ start: 0, length: step.left.text.length }]
              : [],
            rightRanges: [],
            leftSensitive: [],
            rightSensitive: [],
            edits: [],
            sensitiveOnly: false,
          });
        } else {
          pushChunk({
            id: chunkId('add', undefined, step.right),
            kind: 'added',
            right: step.right,
            leftRanges: [],
            rightRanges: step.right.text.length
              ? [{ start: 0, length: step.right.text.length }]
              : [],
            leftSensitive: [],
            rightSensitive: [],
            edits: [],
            sensitiveOnly: false,
          });
        }
      }
      flushGroup();
    } else if (pair.left) {
      for (const para of pair.left.paragraphs) {
        pushChunk({
          id: chunkId('del', para, undefined),
          kind: 'deleted',
          left: para,
          leftRanges: para.text.length ? [{ start: 0, length: para.text.length }] : [],
          rightRanges: [],
          leftSensitive: [],
          rightSensitive: [],
          edits: [],
          sensitiveOnly: false,
        });
      }
      flushGroup();
    } else if (pair.right) {
      for (const para of pair.right.paragraphs) {
        pushChunk({
          id: chunkId('add', undefined, para),
          kind: 'added',
          right: para,
          leftRanges: [],
          rightRanges: para.text.length ? [{ start: 0, length: para.text.length }] : [],
          leftSensitive: [],
          rightSensitive: [],
          edits: [],
          sensitiveOnly: false,
        });
      }
      flushGroup();
    }
  }
  flushGroup();

  const stats = {
    modified: chunks.filter((chunk) => chunk.kind === 'modified').length,
    added: chunks.filter((chunk) => chunk.kind === 'added').length,
    deleted: chunks.filter((chunk) => chunk.kind === 'deleted').length,
    total: chunks.length,
    groups: groups.length,
  };

  return { chunks, groups, leftToRight, rightToLeft, stats };
}

export function toParaInfos(
  paragraphs: readonly { blockId: string; text: string }[],
): ParaInfo[] {
  return paragraphs.map((para, index) => ({
    blockId: para.blockId,
    text: para.text,
    index,
  }));
}
