import { diffChars, diffWordsWithSpace } from 'diff';
import type { ChunkEdit, SensitiveMark, TextRange } from './types';
import type { IgnoreRules } from './normalize';
import { findCompanySpans, isOnlyIgnorable, normalizeText, textsEqual } from './normalize';
import { findDateSpans, findSensitive, isWithinSpans } from './sensitive';
import type { TextSpan } from './sensitive';

interface ChangeGroup {
  leftStart: number;
  leftText: string;
  rightStart: number;
  rightText: string;
}

export interface ParagraphDiffResult {
  kept: boolean;
  leftRanges: TextRange[];
  rightRanges: TextRange[];
  leftSensitive: SensitiveMark[];
  rightSensitive: SensitiveMark[];
  edits: ChunkEdit[];
  sensitiveOnly: boolean;
}

const CJK_CHAR = /[\u3400-\u9fff\uf900-\ufaff]/;

function isCjkHeavy(text: string): boolean {
  if (text.length === 0) return false;
  let cjk = 0;
  for (const ch of text) {
    if (CJK_CHAR.test(ch)) cjk++;
  }
  return cjk / text.length > 0.15;
}

function buildGroups(
  parts: readonly { value: string; added?: boolean; removed?: boolean }[],
): ChangeGroup[] {
  const groups: ChangeGroup[] = [];
  let leftOffset = 0;
  let rightOffset = 0;
  let current: ChangeGroup | null = null;

  const flush = () => {
    if (current) {
      groups.push(current);
      current = null;
    }
  };

  for (const part of parts) {
    if (part.added || part.removed) {
      if (!current) {
        current = {
          leftStart: leftOffset,
          leftText: '',
          rightStart: rightOffset,
          rightText: '',
        };
      }
      if (part.removed) {
        current.leftText += part.value;
        leftOffset += part.value.length;
      } else {
        current.rightText += part.value;
        rightOffset += part.value.length;
      }
    } else {
      flush();
      leftOffset += part.value.length;
      rightOffset += part.value.length;
    }
  }
  flush();
  return groups;
}

function overlapsRange(marks: readonly SensitiveMark[], start: number, length: number): boolean {
  if (length <= 0) return false;
  const end = start + length;
  return marks.some((mark) => start < mark.start + mark.length && end > mark.start);
}

function shouldKeepGroup(
  group: ChangeGroup,
  rules: IgnoreRules,
  leftMarks: readonly SensitiveMark[],
  rightMarks: readonly SensitiveMark[],
  leftDates: readonly TextSpan[],
  rightDates: readonly TextSpan[],
  leftCompanies: readonly TextSpan[],
  rightCompanies: readonly TextSpan[],
): { keep: boolean; sensitiveOnly: boolean } {
  const sensitive =
    overlapsRange(leftMarks, group.leftStart, group.leftText.length) ||
    overlapsRange(rightMarks, group.rightStart, group.rightText.length);
  const whitespaceOnly = /^\s*$/.test(group.leftText + group.rightText);
  if (sensitive && !whitespaceOnly) {
    const normalizedEqual =
      group.leftText.length > 0 &&
      group.rightText.length > 0 &&
      textsEqual(group.leftText, group.rightText, rules);
    return { keep: true, sensitiveOnly: normalizedEqual };
  }

  if (rules.dates) {
    const leftCovered =
      group.leftText.length === 0 ||
      isWithinSpans(leftDates, group.leftStart, group.leftText.length);
    const rightCovered =
      group.rightText.length === 0 ||
      isWithinSpans(rightDates, group.rightStart, group.rightText.length);
    if (leftCovered && rightCovered) {
      return { keep: false, sensitiveOnly: false };
    }
  }

  if (rules.companyNames && (leftCompanies.length > 0 || rightCompanies.length > 0)) {
    const leftCovered =
      group.leftText.length === 0 ||
      isWithinSpans(leftCompanies, group.leftStart, group.leftText.length);
    const rightCovered =
      group.rightText.length === 0 ||
      isWithinSpans(rightCompanies, group.rightStart, group.rightText.length);
    if (leftCovered && rightCovered) {
      return { keep: false, sensitiveOnly: false };
    }
  }

  if (group.leftText.length > 0 && group.rightText.length > 0) {
    return { keep: !textsEqual(group.leftText, group.rightText, rules), sensitiveOnly: false };
  }

  const only = group.leftText || group.rightText;
  if (normalizeText(only, rules).length === 0) {
    return { keep: false, sensitiveOnly: false };
  }
  if (isOnlyIgnorable(only, rules)) {
    return { keep: false, sensitiveOnly: false };
  }
  return { keep: true, sensitiveOnly: false };
}

function filterMarks(
  marks: readonly SensitiveMark[],
  ranges: readonly TextRange[],
): SensitiveMark[] {
  const kept: SensitiveMark[] = [];
  const seen = new Set<string>();
  for (const mark of marks) {
    if (!ranges.some((range) => overlapsRange([mark], range.start, range.length))) continue;
    const key = `${mark.start}:${mark.length}:${mark.kind}`;
    if (seen.has(key)) continue;
    seen.add(key);
    kept.push(mark);
  }
  return kept.sort((a, b) => a.start - b.start);
}

export function diffParagraphs(
  leftText: string,
  rightText: string,
  rules: IgnoreRules,
): ParagraphDiffResult {
  const useChars = isCjkHeavy(leftText) || isCjkHeavy(rightText);
  const parts = useChars
    ? diffChars(leftText, rightText)
    : diffWordsWithSpace(leftText, rightText);

  const leftMarks = findSensitive(leftText);
  const rightMarks = findSensitive(rightText);
  const leftDates = findDateSpans(leftText);
  const rightDates = findDateSpans(rightText);
  const leftCompanies =
    rules.companyNames && rules.companyKeywords.length > 0
      ? findCompanySpans(leftText, rules.companyKeywords)
      : [];
  const rightCompanies =
    rules.companyNames && rules.companyKeywords.length > 0
      ? findCompanySpans(rightText, rules.companyKeywords)
      : [];
  const groups = buildGroups(parts);
  const result: ParagraphDiffResult = {
    kept: false,
    leftRanges: [],
    rightRanges: [],
    leftSensitive: [],
    rightSensitive: [],
    edits: [],
    sensitiveOnly: false,
  };

  for (const group of groups) {
    const verdict = shouldKeepGroup(
      group,
      rules,
      leftMarks,
      rightMarks,
      leftDates,
      rightDates,
      leftCompanies,
      rightCompanies,
    );
    if (!verdict.keep) continue;

    result.kept = true;
    result.sensitiveOnly ||= verdict.sensitiveOnly;

    if (group.leftText.length > 0) {
      result.leftRanges.push({ start: group.leftStart, length: group.leftText.length });
    }
    if (group.rightText.length > 0) {
      result.rightRanges.push({ start: group.rightStart, length: group.rightText.length });
    }
    result.edits.push({
      leftStart: group.leftStart,
      leftLength: group.leftText.length,
      rightText: group.rightText,
    });
  }

  result.leftSensitive = filterMarks(leftMarks, result.leftRanges);
  result.rightSensitive = filterMarks(rightMarks, result.rightRanges);
  return result;
}
