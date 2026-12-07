import { isComparableBlockId, storyKindOf } from '../src/docx/body.js';
import { readParagraphFormats } from '../src/docx/format.js';
import { readParagraphs } from '../src/docx/paragraphs.js';
import { inspectReview } from '../src/docx/review.js';
import { computeScopedDiff, toParaInfos } from '../src/diff/engine.js';
import { DEFAULT_RULES } from '../src/diff/normalize.js';
import { computeSimilarity } from '../src/diff/similarity.js';
import { templateMatchToChunks } from '../src/diff/templateMatch.js';

function asBoolean(value, fallback) {
  return typeof value === 'boolean' ? value : fallback;
}

/** Unknown keys are ignored and missing keys fall back to the UI defaults. */
export function parseRules(raw) {
  const source = typeof raw === 'object' && raw !== null ? raw : {};
  const keywords = Array.isArray(source.companyKeywords)
    ? source.companyKeywords.filter((word) => typeof word === 'string')
    : [];
  return {
    whitespace: asBoolean(source.whitespace, DEFAULT_RULES.whitespace),
    fullwidth: asBoolean(source.fullwidth, DEFAULT_RULES.fullwidth),
    dates: asBoolean(source.dates, DEFAULT_RULES.dates),
    companyNames: asBoolean(source.companyNames, DEFAULT_RULES.companyNames),
    companyKeywords: keywords,
  };
}

function toResultChunk(chunk) {
  const blockId = chunk.left?.blockId ?? chunk.right?.blockId ?? '';
  return {
    id: chunk.id,
    kind: chunk.kind,
    scope: storyKindOf(blockId),
    left: chunk.left ? { blockId: chunk.left.blockId, text: chunk.left.text } : null,
    right: chunk.right ? { blockId: chunk.right.blockId, text: chunk.right.text } : null,
    leftRanges: chunk.leftRanges,
    rightRanges: chunk.rightRanges,
    leftSensitive: chunk.leftSensitive,
    rightSensitive: chunk.rightSensitive,
    edits: chunk.edits,
    sensitiveOnly: chunk.sensitiveOnly,
    formatChanged: chunk.formatChanged,
    formatSummary: chunk.formatSummary,
  };
}

/**
 * Runs the same diff the browser runs, headlessly: paragraphs come from the package
 * reader in their final version, and documents carrying tracked changes skip format
 * comparison because revisions move the OOXML paths format ids are derived from.
 */
export function runDiffJob(input) {
  const leftReview = inspectReview(input.leftBytes);
  const rightReview = inspectReview(input.rightBytes);

  const leftRead = readParagraphs(input.leftBytes);
  if (!leftRead.ok) throw new Error(`左侧文档无法解析：${leftRead.reason ?? '未知原因'}`);
  const rightRead = readParagraphs(input.rightBytes);
  if (!rightRead.ok) throw new Error(`右侧文档无法解析：${rightRead.reason ?? '未知原因'}`);

  const leftParas = toParaInfos(
    leftRead.paragraphs.filter((para) =>
      isComparableBlockId(para.blockId, input.includeHeadersFooters),
    ),
  );
  const rightParas = toParaInfos(
    rightRead.paragraphs.filter((para) =>
      isComparableBlockId(para.blockId, input.includeHeadersFooters),
    ),
  );

  const formatDetectionPaused = leftReview.revisions > 0 || rightReview.revisions > 0;
  const formats = formatDetectionPaused
    ? undefined
    : {
        left: readParagraphFormats(input.leftBytes),
        right: readParagraphFormats(input.rightBytes),
      };

  const result = computeScopedDiff(
    leftParas,
    rightParas,
    input.rules,
    formats,
    input.includeHeadersFooters,
  );

  return {
    taskId: input.taskId,
    generatedAt: new Date().toISOString(),
    rules: input.rules,
    includeHeadersFooters: input.includeHeadersFooters,
    formatDetectionPaused,
    left: {
      fileName: input.leftFileName,
      paragraphs: leftParas.length,
      revisions: leftReview.revisions,
      comments: leftReview.comments,
    },
    right: {
      fileName: input.rightFileName,
      paragraphs: rightParas.length,
      revisions: rightReview.revisions,
      comments: rightReview.comments,
    },
    similarity: computeSimilarity(result.chunks, leftParas, rightParas),
    stats: result.stats,
    chunks: result.chunks.map(toResultChunk),
  };
}

/**
 * Converts an externally produced `template_match` result (contract vs template) into the
 * same `chunks[]` shape the browser renders. The contract/template DOCX are read headlessly
 * to locate each focus's global character offset onto a paragraph, then mapped to
 * `modified/added/deleted` chunks for display only (no accept/reject).
 */
export function runTemplateMatchJob(input) {
  const contractRead = readParagraphs(input.contractBytes);
  if (!contractRead.ok) throw new Error(`合同文档无法解析：${contractRead.reason ?? '未知原因'}`);
  const templateRead = readParagraphs(input.templateBytes);
  if (!templateRead.ok) throw new Error(`模板文档无法解析：${templateRead.reason ?? '未知原因'}`);

  const result = templateMatchToChunks(
    input.templateMatch,
    contractRead.paragraphs,
    templateRead.paragraphs,
  );

  return {
    generatedAt: new Date().toISOString(),
    contract: {
      fileName: input.contractFileName,
      paragraphs: contractRead.paragraphs.length,
    },
    template: {
      fileName: input.templateFileName,
      paragraphs: templateRead.paragraphs.length,
    },
    stats: result.stats,
    chunks: result.chunks.map(toResultChunk),
  };
}
