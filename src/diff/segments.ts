import type { SensitiveMark, TextRange } from './types';

export interface TextSegment {
  text: string;
  changed: boolean;
  sensitive: boolean;
}

function markRanges(flags: boolean[], ranges: readonly TextRange[]): void {
  for (const range of ranges) {
    const start = Math.max(0, range.start);
    const end = Math.min(flags.length, range.start + range.length);
    for (let index = start; index < end; index += 1) flags[index] = true;
  }
}

/**
 * Splits one side's paragraph text into runs so a card can mark the changed and
 * sensitive stretches. Diff offsets are clamped to the text, so a stale range
 * after an edit cannot break rendering.
 */
export function buildSegments(
  text: string,
  ranges: readonly TextRange[],
  sensitive: readonly SensitiveMark[],
): TextSegment[] {
  if (text.length === 0) return [];
  const changed = new Array<boolean>(text.length).fill(false);
  const flagged = new Array<boolean>(text.length).fill(false);
  markRanges(changed, ranges);
  markRanges(flagged, sensitive);

  const segments: TextSegment[] = [];
  let start = 0;
  for (let index = 1; index <= text.length; index += 1) {
    const boundary =
      index === text.length ||
      changed[index] !== changed[start] ||
      flagged[index] !== flagged[start];
    if (!boundary) continue;
    segments.push({
      text: text.slice(start, index),
      changed: changed[start],
      sensitive: flagged[start],
    });
    start = index;
  }
  return segments;
}
