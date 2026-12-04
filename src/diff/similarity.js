function rangeChars(chunks, side) {
  let total = 0;
  for (const chunk of chunks) {
    const ranges = side === 'left' ? chunk.leftRanges : chunk.rightRanges;
    for (const range of ranges) total += range.length;
  }
  return total;
}

function totalChars(paragraphs) {
  let total = 0;
  for (const para of paragraphs) total += para.text.length;
  return total;
}

/**
 * Character-level similarity of the compared text: 1 − changed characters / characters on
 * both sides. Ignored text and format-only differences do not lower it, and moved paragraphs
 * are already dropped from `chunks`, so a pure move does not count change either.
 * Pass the same paragraph lists that produced `chunks`.
 */
export function computeSimilarity(
  chunks,
  left,
  right,
) {
  const leftChars = totalChars(left);
  const rightChars = totalChars(right);
  const changedChars = rangeChars(chunks, 'left') + rangeChars(chunks, 'right');
  const base = leftChars + rightChars;
  const ratio = base === 0 ? 1 : Math.min(1, Math.max(0, 1 - changedChars / base));
  return { ratio, leftChars, rightChars, changedChars };
}

export function formatSimilarity(ratio) {
  return `${(ratio * 100).toFixed(1)}%`;
}
