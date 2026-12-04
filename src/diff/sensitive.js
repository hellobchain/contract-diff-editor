import { DATE_PATTERN } from './normalize.js';

const PATTERNS = [
  { kind: 'percent', pattern: /\d+(?:\.\d+)?\s*[%％]/g },
  { kind: 'duration', pattern: /\d+\s*(?:个月|天|日|月|年)/g },
  { kind: 'amount', pattern: /\d[\d,，]*(?:\.\d+)?/g },
];

function overlaps(marks, start, length) {
  const end = start + length;
  return marks.some((mark) => start < mark.start + mark.length && end > mark.start);
}

export function findDateSpans(text) {
  DATE_PATTERN.lastIndex = 0;
  const spans = [];
  let match;
  while ((match = DATE_PATTERN.exec(text)) !== null) {
    if (match[0].length === 0) continue;
    spans.push({ start: match.index, end: match.index + match[0].length });
  }
  DATE_PATTERN.lastIndex = 0;
  return spans;
}

export function isWithinSpans(
  spans,
  start,
  length,
) {
  if (length <= 0) return false;
  const end = start + length;
  return spans.some((span) => start >= span.start && end <= span.end);
}

export function findSensitive(text) {
  const marks = [];
  const dates = findDateSpans(text);
  const insideDate = (start, length) => {
    const end = start + length;
    return dates.some((span) => start >= span.start && end <= span.end);
  };

  for (const { kind, pattern } of PATTERNS) {
    pattern.lastIndex = 0;
    let match;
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

export function hasSensitive(text) {
  return findSensitive(text).length > 0;
}
