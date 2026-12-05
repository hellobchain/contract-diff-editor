import { stringSimilarity } from 'string-similarity-js';
import { normalizeText } from './normalize.js';

const SIM_SLICE = 220;
const MAX_DP_CELLS = 40_000;

export function textSimilarity(a, b, rules) {
  const na = normalizeText(a, rules);
  const nb = normalizeText(b, rules);
  if (na.length === 0 && nb.length === 0) return 1;
  if (na.length === 0 || nb.length === 0) return 0;
  if (na === nb) return 1;
  return stringSimilarity(na.slice(0, SIM_SLICE), nb.slice(0, SIM_SLICE));
}

const TABLE_CELL_MIN_DEPTH = 6;

/**
 * Table cells often hold a single short value ("10" vs "12"), where character
 * similarity is zero even though the two documents agree on the cell's position.
 * Cells are therefore compared by their row/cell/paragraph coordinates. The
 * leading body index is deliberately left out: inserting or deleting paragraphs
 * earlier in the document shifts the index of every following table, which would
 * otherwise turn an edited cell into a deletion plus an addition.
 */
function tableCellPath(blockId) {
  const hash = blockId.indexOf('#');
  if (hash < 0) return null;
  const segments = blockId.slice(hash + 1).split('.');
  if (segments.length < TABLE_CELL_MIN_DEPTH) return null;
  if (!segments.every((segment) => /^\d+$/.test(segment))) return null;
  return `${blockId.slice(0, hash)}#${segments.length}:${segments.slice(-3).join('.')}`;
}

function pairSimilarity(left, right, rules) {
  const sim = textSimilarity(left.text, right.text, rules);
  const leftPath = tableCellPath(left.blockId);
  if (leftPath !== null && leftPath === tableCellPath(right.blockId)) {
    return Math.max(sim, 0.35);
  }
  return sim;
}

function pairThreshold(sim) {
  return sim >= 0.2;
}

function alignGreedy(left, right, rules) {
  const steps = [];
  let i = 0;
  let j = 0;
  while (i < left.length && j < right.length) {
    const sim = pairSimilarity(left[i], right[j], rules);
    if (pairThreshold(sim)) {
      steps.push({ type: 'pair', left: left[i], right: right[j] });
      i++;
      j++;
      continue;
    }
    let bestRightAhead = 0;
    let bestRightScore = 0;
    for (let k = 1; k <= 4 && j + k < right.length; k++) {
      const score = pairSimilarity(left[i], right[j + k], rules);
      if (score > bestRightScore) {
        bestRightScore = score;
        bestRightAhead = k;
      }
    }
    let bestLeftAhead = 0;
    let bestLeftScore = 0;
    for (let k = 1; k <= 4 && i + k < left.length; k++) {
      const score = pairSimilarity(left[i + k], right[j], rules);
      if (score > bestLeftScore) {
        bestLeftScore = score;
        bestLeftAhead = k;
      }
    }
    if (bestRightScore >= 0.4 && bestRightScore >= bestLeftScore) {
      for (let k = 0; k < bestRightAhead; k++) steps.push({ type: 'right', right: right[j + k] });
      j += bestRightAhead;
    } else if (bestLeftScore >= 0.4) {
      for (let k = 0; k < bestLeftAhead; k++) steps.push({ type: 'left', left: left[i + k] });
      i += bestLeftAhead;
    } else {
      steps.push({ type: 'left', left: left[i] });
      steps.push({ type: 'right', right: right[j] });
      i++;
      j++;
    }
  }
  while (i < left.length) {
    steps.push({ type: 'left', left: left[i++] });
  }
  while (j < right.length) {
    steps.push({ type: 'right', right: right[j++] });
  }
  return steps;
}

export function alignParagraphs(left, right, rules) {
  const n = left.length;
  const m = right.length;
  if (n === 0) return right.map((para) => ({ type: 'right', right: para }));
  if (m === 0) return left.map((para) => ({ type: 'left', left: para }));
  if (n * m > MAX_DP_CELLS) return alignGreedy(left, right, rules);

  const sims = Array.from({ length: n }, () => new Array(m).fill(0));
  for (let i = 0; i < n; i++) {
    for (let j = 0; j < m; j++) {
      sims[i][j] = pairSimilarity(left[i], right[j], rules);
    }
  }

  const GAP = -0.55;
  const PAIR_BONUS = 1.15;
  const dp = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
  for (let i = 1; i <= n; i++) dp[i][0] = dp[i - 1][0] + GAP;
  for (let j = 1; j <= m; j++) dp[0][j] = dp[0][j - 1] + GAP;

  for (let i = 1; i <= n; i++) {
    for (let j = 1; j <= m; j++) {
      const sim = sims[i - 1][j - 1];
      const pairScore = pairThreshold(sim) ? dp[i - 1][j - 1] + sim * PAIR_BONUS : -Infinity;
      const leftScore = dp[i - 1][j] + GAP;
      const rightScore = dp[i][j - 1] + GAP;
      dp[i][j] = Math.max(pairScore, leftScore, rightScore);
    }
  }

  const steps = [];
  let i = n;
  let j = m;
  while (i > 0 || j > 0) {
    if (i > 0 && j > 0) {
      const sim = sims[i - 1][j - 1];
      const pairScore = pairThreshold(sim) ? dp[i - 1][j - 1] + sim * PAIR_BONUS : -Infinity;
      if (Math.abs(dp[i][j] - pairScore) < 1e-9) {
        steps.push({ type: 'pair', left: left[i - 1], right: right[j - 1] });
        i--;
        j--;
        continue;
      }
    }
    if (i > 0 && Math.abs(dp[i][j] - (dp[i - 1][j] + GAP)) < 1e-9) {
      steps.push({ type: 'left', left: left[i - 1] });
      i--;
    } else {
      steps.push({ type: 'right', right: right[j - 1] });
      j--;
    }
  }
  return steps.reverse();
}

function sectionSimilarity(a, b, rules) {
  if (a.key === b.key) return 1;
  const at = a.paragraphs
    .map((p) => p.text)
    .join('\n')
    .slice(0, 400);
  const bt = b.paragraphs
    .map((p) => p.text)
    .join('\n')
    .slice(0, 400);
  return textSimilarity(at, bt, rules);
}

/**
 * Greedy fallback for very large section lists, mirroring alignGreedy for paragraphs but
 * judging sections by their aggregated text similarity. Avoids the O(n·m) similarity matrix and
 * full DP that alignSections would otherwise build for documents with thousands of sections.
 */
function alignSectionsGreedy(left, right, rules) {
  const steps = [];
  let i = 0;
  let j = 0;
  while (i < left.length && j < right.length) {
    const sim = sectionSimilarity(left[i], right[j], rules);
    if (sim >= 0.25) {
      steps.push({ type: 'pair', left: left[i], right: right[j] });
      i++;
      j++;
      continue;
    }
    let bestRightAhead = 0;
    let bestRightScore = 0;
    for (let k = 1; k <= 4 && j + k < right.length; k++) {
      const score = sectionSimilarity(left[i], right[j + k], rules);
      if (score > bestRightScore) {
        bestRightScore = score;
        bestRightAhead = k;
      }
    }
    let bestLeftAhead = 0;
    let bestLeftScore = 0;
    for (let k = 1; k <= 4 && i + k < left.length; k++) {
      const score = sectionSimilarity(left[i + k], right[j], rules);
      if (score > bestLeftScore) {
        bestLeftScore = score;
        bestLeftAhead = k;
      }
    }
    if (bestRightScore >= 0.4 && bestRightScore >= bestLeftScore) {
      for (let k = 0; k < bestRightAhead; k++) steps.push({ type: 'right', right: right[j + k] });
      j += bestRightAhead;
    } else if (bestLeftScore >= 0.4) {
      for (let k = 0; k < bestLeftAhead; k++) steps.push({ type: 'left', left: left[i + k] });
      i += bestLeftAhead;
    } else {
      steps.push({ type: 'left', left: left[i] });
      steps.push({ type: 'right', right: right[j] });
      i++;
      j++;
    }
  }
  while (i < left.length) steps.push({ type: 'left', left: left[i++] });
  while (j < right.length) steps.push({ type: 'right', right: right[j++] });
  return steps;
}

function alignSections(left, right, rules) {
  const n = left.length;
  const m = right.length;
  if (n === 0) return right.map((section) => ({ type: 'right', right: section }));
  if (m === 0) return left.map((section) => ({ type: 'left', left: section }));
  if (n * m > MAX_DP_CELLS) return alignSectionsGreedy(left, right, rules);

  const sims = Array.from({ length: n }, () => new Array(m).fill(0));
  for (let i = 0; i < n; i++) {
    for (let j = 0; j < m; j++) {
      sims[i][j] = sectionSimilarity(left[i], right[j], rules);
    }
  }

  const GAP = -0.6;
  const dp = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
  for (let i = 1; i <= n; i++) dp[i][0] = dp[i - 1][0] + GAP;
  for (let j = 1; j <= m; j++) dp[0][j] = dp[0][j - 1] + GAP;

  for (let i = 1; i <= n; i++) {
    for (let j = 1; j <= m; j++) {
      const sim = sims[i - 1][j - 1];
      const pairScore = sim >= 0.25 ? dp[i - 1][j - 1] + sim * 1.2 : -Infinity;
      dp[i][j] = Math.max(pairScore, dp[i - 1][j] + GAP, dp[i][j - 1] + GAP);
    }
  }

  const steps = [];
  let i = n;
  let j = m;
  while (i > 0 || j > 0) {
    if (i > 0 && j > 0) {
      const sim = sims[i - 1][j - 1];
      const pairScore = sim >= 0.25 ? dp[i - 1][j - 1] + sim * 1.2 : -Infinity;
      if (Math.abs(dp[i][j] - pairScore) < 1e-9) {
        steps.push({ type: 'pair', left: left[i - 1], right: right[j - 1] });
        i--;
        j--;
        continue;
      }
    }
    if (i > 0 && Math.abs(dp[i][j] - (dp[i - 1][j] + GAP)) < 1e-9) {
      steps.push({ type: 'left', left: left[i - 1] });
      i--;
    } else {
      steps.push({ type: 'right', right: right[j - 1] });
      j--;
    }
  }
  return steps.reverse();
}

export function pairSections(left, right, rules) {
  const rightByKey = new Map();
  const keyOccurrence = new Map();
  for (const section of right) {
    const seen = keyOccurrence.get(section.key) ?? 0;
    keyOccurrence.set(section.key, seen + 1);
    if (seen === 0 && !rightByKey.has(section.key)) {
      rightByKey.set(section.key, section);
    }
  }

  const pairedRight = new Set();
  const pairOfLeft = new Map();
  for (const section of left) {
    const match = rightByKey.get(section.key);
    if (match && !pairedRight.has(match)) {
      pairOfLeft.set(section, match);
      pairedRight.add(match);
    }
  }

  const leftRemaining = left.filter((section) => !pairOfLeft.has(section));
  const rightRemaining = right.filter((section) => !pairedRight.has(section));
  if (leftRemaining.length > 0 && rightRemaining.length > 0) {
    const steps = alignSections(leftRemaining, rightRemaining, rules);
    for (const step of steps) {
      if (step.type === 'pair') {
        pairOfLeft.set(step.left, step.right);
        pairedRight.add(step.right);
      }
    }
  }

  const entries = left.map((section) => ({
    left: section,
    right: pairOfLeft.get(section),
  }));

  const pairIndexOfRight = new Map();
  entries.forEach((entry, index) => {
    if (entry.right) pairIndexOfRight.set(entry.right, index);
  });

  const rightOnly = right.filter((section) => !pairedRight.has(section));
  const rightOrderIndex = new Map();
  right.forEach((section, index) => rightOrderIndex.set(section, index));

  const insertions = new Map();
  for (const section of rightOnly) {
    const index = rightOrderIndex.get(section) ?? 0;
    let anchor = -1;
    for (let k = index - 1; k >= 0; k--) {
      const previousPair = pairIndexOfRight.get(right[k]);
      if (previousPair !== undefined) {
        anchor = previousPair;
        break;
      }
    }
    const bucket = insertions.get(anchor) ?? [];
    bucket.push(section);
    insertions.set(anchor, bucket);
  }

  const result = [];
  for (const section of insertions.get(-1) ?? []) {
    result.push({ right: section });
  }
  entries.forEach((entry, index) => {
    result.push(entry);
    for (const section of insertions.get(index) ?? []) {
      result.push({ right: section });
    }
  });
  return result;
}
