import { isComparableBlockId, storyKindOf, type StoryKind } from '../src/docx/body';
import { readParagraphFormats } from '../src/docx/format';
import { readParagraphs } from '../src/docx/paragraphs';
import { inspectReview } from '../src/docx/review';
import { computeScopedDiff, toParaInfos } from '../src/diff/engine';
import { DEFAULT_RULES, type IgnoreRules } from '../src/diff/normalize';
import { computeSimilarity, type Similarity } from '../src/diff/similarity';
import type {
  ChunkEdit,
  ChunkKind,
  DiffChunk,
  DiffStats,
  SensitiveMark,
  TextRange,
} from '../src/diff/types';

export interface DocumentSide {
  fileName: string;
  paragraphs: number;
  revisions: number;
  comments: number;
}

export interface ResultChunk {
  id: string;
  kind: ChunkKind;
  scope: StoryKind;
  left: { blockId: string; text: string } | null;
  right: { blockId: string; text: string } | null;
  leftRanges: TextRange[];
  rightRanges: TextRange[];
  leftSensitive: SensitiveMark[];
  rightSensitive: SensitiveMark[];
  edits: ChunkEdit[];
  sensitiveOnly: boolean;
  formatChanged: boolean;
  formatSummary: string;
}

export interface DiffTaskResult {
  taskId: string;
  generatedAt: string;
  rules: IgnoreRules;
  includeHeadersFooters: boolean;
  formatDetectionPaused: boolean;
  left: DocumentSide;
  right: DocumentSide;
  similarity: Similarity;
  stats: DiffStats;
  chunks: ResultChunk[];
}

export interface DiffJobInput {
  taskId: string;
  leftBytes: Uint8Array;
  rightBytes: Uint8Array;
  leftFileName: string;
  rightFileName: string;
  rules: IgnoreRules;
  includeHeadersFooters: boolean;
}

function asBoolean(value: unknown, fallback: boolean): boolean {
  return typeof value === 'boolean' ? value : fallback;
}

/** Unknown keys are ignored and missing keys fall back to the UI defaults. */
export function parseRules(raw: unknown): IgnoreRules {
  const source: Record<string, unknown> =
    typeof raw === 'object' && raw !== null ? (raw as Record<string, unknown>) : {};
  const keywords = Array.isArray(source.companyKeywords)
    ? source.companyKeywords.filter((word): word is string => typeof word === 'string')
    : [];
  return {
    whitespace: asBoolean(source.whitespace, DEFAULT_RULES.whitespace),
    fullwidth: asBoolean(source.fullwidth, DEFAULT_RULES.fullwidth),
    dates: asBoolean(source.dates, DEFAULT_RULES.dates),
    companyNames: asBoolean(source.companyNames, DEFAULT_RULES.companyNames),
    companyKeywords: keywords,
  };
}

function toResultChunk(chunk: DiffChunk): ResultChunk {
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
export function runDiffJob(input: DiffJobInput): DiffTaskResult {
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
