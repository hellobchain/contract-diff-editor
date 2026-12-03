import type { SensitiveKind, SensitiveMark } from './types';
import { DATE_PATTERN } from './normalize';

const PATTERNS: Array<{ kind: SensitiveKind; pattern: RegExp }> = [
  { kind: 'percent', pattern: /\d+(?:\.\d+)?\s*[%％]/g },
  { kind: 'duration', pattern: /\d+\s*(?:个月|天|日|月|年)/g },
  { kind: 'amount', pattern: /\d[\d,，]*(?:\.\d+)?/g },
];

function overlaps(marks: readonly SensitiveMark[], start: number, length: number): boolean {
  const end = start + length;
  return marks.some((mark) => start < mark.start + mark.length && end > mark.start);
}

export interface TextSpan {
  start: number;
  end: number;
}

export function findDateSpans(text: string): TextSpan[] {
  DATE_PATTERN.lastIndex = 0;
  const spans: TextSpan[] = [];
  let match: RegExpExecArray | null;
  while ((match = DATE_PATTERN.exec(text)) !== null) {
    if (match[0].length === 0) continue;
    spans.push({ start: match.index, end: match.index + match[0].length });
  }
  DATE_PATTERN.lastIndex = 0;
  return spans;
}

export function isWithinSpans(
  spans: readonly TextSpan[],
  start: number,
  length: number,
): boolean {
  if (length <= 0) return false;
  const end = start + length;
  return spans.some((span) => start >= span.start && end <= span.end);
}

export function findSensitive(text: string): SensitiveMark[] {
  const marks: SensitiveMark[] = [];
  const dates = findDateSpans(text);
  const insideDate = (start: number, length: number): boolean => {
    const end = start + length;
    return dates.some((span) => start >= span.start && end <= span.end);
  };

  for (const { kind, pattern } of PATTERNS) {
    pattern.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = pattern.exec(text)) !== null) {
      if (match[0].length === 0) continue;
      if (insideDate(match.index, match[0].length)) continue;
      if (!overlaps(marks, match.index, match[0].length)) {
        marks.push({ start: match.index, length: match[0].length, kind });
      }
    }
  }
  return marks.sort((a, b) => a.start - b.start);
}

export function hasSensitive(text: string): boolean {
  return findSensitive(text).length > 0;
}
