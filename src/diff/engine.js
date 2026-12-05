import { DEFAULT_RULES, normalizeText } from './normalize.js';
import { buildSections, hashText } from './clause.js';
import { alignParagraphs, pairSections } from './pairing.js';
import { diffParagraphs } from './wordDiff.js';
import { isComparableBlockId } from '../docx/body.js';
import { compareParagraphFormat, paragraphFormatsEqual } from '../docx/formatCompare.js';

// Re-exported so host-side revision generation can reuse the paragraph alignment already pulled
// in by the local diff engine, instead of duplicating a dynamic import of `pairing` (which is
// statically owned by this module and therefore always resident in the entry chunk anyway).
export { alignParagraphs };

function chunkId(kind, left, right) {
  return [
    kind,
    left?.blockId ?? '',
    hashText(left?.text ?? ''),
    right?.blockId ?? '',
    hashText(right?.text ?? ''),
  ].join(':');
}

function formatEntry(
  formats,
  side,
  para,
) {
  return formats?.[side].get(para.blockId);
}

function pairFormatSummary(
  formats,
  left,
  right,
) {
  if (!formats) return null;
  const leftFormat = formatEntry(formats, 'left', left);
  const rightFormat = formatEntry(formats, 'right', right);
  if (!leftFormat || !rightFormat) return null;
  return compareParagraphFormat(leftFormat, rightFormat);
}

/**
 * A clause that only moved between sections shows up deletion and one
 * addition with identical text. Match those up so movement is not reported as
 * content loss, unless the formatting changed along the way.
 */
function dropMovedParagraphs(
  chunks,
  groups,
  rules,
  formats,
  leftToRight,
  rightToLeft,
) {
  const consumed = new Set();
  const removed = new Set();
  const additions = chunks.filter(
    (chunk) =>
      chunk.kind === 'added' && chunk.right && normalizeText(chunk.right.text, rules).length > 0,
  );

  for (const deleted of chunks) {
    if (deleted.kind !== 'deleted' || !deleted.left) continue;
    const norm = normalizeText(deleted.left.text, rules);
    if (norm.length === 0) continue;
    const match = additions.find((candidate) => {
      if (consumed.has(candidate) || !candidate.right) return false;
      if (normalizeText(candidate.right.text, rules) !== norm) return false;
      if (!formats) return true;
      const leftFormat = formatEntry(formats, 'left', deleted.left);
      const rightFormat = formatEntry(formats, 'right', candidate.right);
      if (!leftFormat || !rightFormat) return true;
      return paragraphFormatsEqual(leftFormat, rightFormat);
    });
    if (!match || !match.right) continue;
    consumed.add(match);
    removed.add(deleted);
    removed.add(match);
    leftToRight.set(deleted.left.blockId, match.right.blockId);
    rightToLeft.set(match.right.blockId, deleted.left.blockId);
  }

  if (removed.size === 0) return;
  chunks.splice(0, chunks.length, ...chunks.filter((chunk) => !removed.has(chunk)));
  const keptGroups = groups
    .map((group) => ({ chunks: group.chunks.filter((chunk) => !removed.has(chunk)) }))
    .filter((group) => group.chunks.length > 0);
  groups.splice(0, groups.length, ...keptGroups);
}

export function computeDiff(
  leftParagraphs,
  rightParagraphs,
  rules = DEFAULT_RULES,
  formats,
) {
  const leftSections = buildSections(leftParagraphs);
  const rightSections = buildSections(rightParagraphs);
  const sectionPairs = pairSections(leftSections, rightSections, rules);

  const chunks = [];
  const groups = [];
  const leftToRight = new Map();
  const rightToLeft = new Map();
  let currentGroup = [];

  const flushGroup = () => {
    if (currentGroup.length > 0) {
      groups.push({ chunks: currentGroup });
      currentGroup = [];
    }
  };

  const pushChunk = (chunk) => {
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
          const formatSummary = pairFormatSummary(formats, step.left, step.right);
          if (!diff.kept && formatSummary === null) {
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
            formatChanged: formatSummary !== null,
            formatSummary: formatSummary ?? '',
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
            formatChanged: false,
            formatSummary: '',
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
            formatChanged: false,
            formatSummary: '',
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
          formatChanged: false,
          formatSummary: '',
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
          formatChanged: false,
          formatSummary: '',
        });
      }
      flushGroup();
    }
  }
  flushGroup();

  dropMovedParagraphs(chunks, groups, rules, formats, leftToRight, rightToLeft);

  const stats = {
    modified: chunks.filter((chunk) => chunk.kind === 'modified').length,
    added: chunks.filter((chunk) => chunk.kind === 'added').length,
    deleted: chunks.filter((chunk) => chunk.kind === 'deleted').length,
    formatted: chunks.filter((chunk) => chunk.formatChanged).length,
    total: chunks.length,
    groups: groups.length,
  };

  return { chunks, groups, leftToRight, rightToLeft, stats };
}

function partOf(blockId) {
  const index = blockId.indexOf('#');
  return index >= 0 ? blockId.slice(0, index) : '';
}

export function mergeDiffs(results) {
  const chunks = [];
  const groups = [];
  const leftToRight = new Map();
  const rightToLeft = new Map();
  for (const result of results) {
    chunks.push(...result.chunks);
    groups.push(...result.groups);
    for (const [left, right] of result.leftToRight) leftToRight.set(left, right);
    for (const [right, left] of result.rightToLeft) rightToLeft.set(right, left);
  }
  const stats = {
    modified: chunks.filter((chunk) => chunk.kind === 'modified').length,
    added: chunks.filter((chunk) => chunk.kind === 'added').length,
    deleted: chunks.filter((chunk) => chunk.kind === 'deleted').length,
    formatted: chunks.filter((chunk) => chunk.formatChanged).length,
    total: chunks.length,
    groups: groups.length,
  };
  return { chunks, groups, leftToRight, rightToLeft, stats };
}

/**
 * Paragraphs live in separate document parts (body, headers, footers). Aligning them
 * across parts would pair unrelated text, so each part is diffed on its own and the
 * results are concatenated: body first, then story parts in document order.
 */
export function computeScopedDiff(
  leftParagraphs,
  rightParagraphs,
  rules = DEFAULT_RULES,
  formats,
  includeHeadersFooters = false,
) {
  const left = leftParagraphs.filter((para) =>
    isComparableBlockId(para.blockId, includeHeadersFooters),
  );
  const right = rightParagraphs.filter((para) =>
    isComparableBlockId(para.blockId, includeHeadersFooters),
  );
  const parts = [];
  const seen = new Set();
  for (const para of [...left, ...right]) {
    const part = partOf(para.blockId);
    if (!seen.has(part)) {
      seen.add(part);
      parts.push(part);
    }
  }
  const results = parts.map((part) =>
    computeDiff(
      left.filter((para) => partOf(para.blockId) === part),
      right.filter((para) => partOf(para.blockId) === part),
      rules,
      formats,
    ),
  );
  return mergeDiffs(results);
}

export function toParaInfos(
  paragraphs,
) {
  return paragraphs.map((para, index) => ({
    blockId: para.blockId,
    text: para.acceptedText ?? para.text,
    index,
  }));
}
