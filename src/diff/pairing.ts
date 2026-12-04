import { stringSimilarity } from 'string-similarity-js';
import type { ParaInfo } from './types';
import type { IgnoreRules } from './normalize';
import { normalizeText } from './normalize';
import type { Section } from './clause';

export type ParagraphStep =
  | { type: 'pair'; left: ParaInfo; right: ParaInfo }
  | { type: 'left'; left: ParaInfo }
  | { type: 'right'; right: ParaInfo };

export interface SectionPair {
  left?: Section;
  right?: Section;
}

const SIM_SLICE = 220;
const MAX_DP_CELLS = 40_000;

export function textSimilarity(a: string, b: string, rules: IgnoreRules): number {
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
function tableCellPath(blockId: string): string | null {
  const hash = blockId.indexOf('#');
  if (hash < 0) return null;
  const segments = blockId.slice(hash + 1).split('.');
  if (segments.length < TABLE_CELL_MIN_DEPTH) return null;
  if (!segments.every((segment) => /^\d+$/.test(segment))) return null;
  return `${blockId.slice(0, hash)}#${segments.length}:${segments.slice(-3).join('.')}`;
}

function pairSimilarity(left: ParaInfo, right: ParaInfo, rules: IgnoreRules): number {
  const sim = textSimilarity(left.text, right.text, rules);
  const leftPath = tableCellPath(left.blockId);
  if (leftPath !== null && leftPath === tableCellPath(right.blockId)) {
    return Math.max(sim, 0.35);
  }
  return sim;
}

function pairThreshold(sim: number): boolean {
  return sim >= 0.2;
}

function alignGreedy(
  left: readonly ParaInfo[],
  right: readonly ParaInfo[],
  rules: IgnoreRules,
): ParagraphStep[] {
  const steps: ParagraphStep[] = [];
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

export function alignParagraphs(
  left: readonly ParaInfo[],
  right: readonly ParaInfo[],
  rules: IgnoreRules,
): ParagraphStep[] {
  const n = left.length;
  const m = right.length;
  if (n === 0) return right.map((para) => ({ type: 'right' as const, right: para }));
  if (m === 0) return left.map((para) => ({ type: 'left' as const, left: para }));
  if (n * m > MAX_DP_CELLS) return alignGreedy(left, right, rules);

  const sims: number[][] = Array.from({ length: n }, () => new Array<number>(m).fill(0));
  for (let i = 0; i < n; i++) {
    for (let j = 0; j < m; j++) {
      sims[i][j] = pairSimilarity(left[i], right[j], rules);
    }
  }

  const GAP = -0.55;
  const PAIR_BONUS = 1.15;
  const dp: number[][] = Array.from({ length: n + 1 }, () => new Array<number>(m + 1).fill(0));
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

  const steps: ParagraphStep[] = [];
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

function sectionSimilarity(a: Section, b: Section, rules: IgnoreRules): number {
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

type SectionStep =
  | { type: 'pair'; left: Section; right: Section }
  | { type: 'left'; left: Section }
  | { type: 'right'; right: Section };

function alignSections(
  left: readonly Section[],
  right: readonly Section[],
  rules: IgnoreRules,
): SectionStep[] {
  const n = left.length;
  const m = right.length;
  if (n === 0) return right.map((section) => ({ type: 'right' as const, right: section }));
  if (m === 0) return left.map((section) => ({ type: 'left' as const, left: section }));

  const sims: number[][] = Array.from({ length: n }, () => new Array<number>(m).fill(0));
  for (let i = 0; i < n; i++) {
    for (let j = 0; j < m; j++) {
      sims[i][j] = sectionSimilarity(left[i], right[j], rules);
    }
  }

  const GAP = -0.6;
  const dp: number[][] = Array.from({ length: n + 1 }, () => new Array<number>(m + 1).fill(0));
  for (let i = 1; i <= n; i++) dp[i][0] = dp[i - 1][0] + GAP;
  for (let j = 1; j <= m; j++) dp[0][j] = dp[0][j - 1] + GAP;

  for (let i = 1; i <= n; i++) {
    for (let j = 1; j <= m; j++) {
      const sim = sims[i - 1][j - 1];
      const pairScore = sim >= 0.25 ? dp[i - 1][j - 1] + sim * 1.2 : -Infinity;
      dp[i][j] = Math.max(pairScore, dp[i - 1][j] + GAP, dp[i][j - 1] + GAP);
    }
  }

  const steps: SectionStep[] = [];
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

export function pairSections(
  left: readonly Section[],
  right: readonly Section[],
  rules: IgnoreRules,
): SectionPair[] {
  const rightByKey = new Map<string, Section>();
  const keyOccurrence = new Map<string, number>();
  for (const section of right) {
    const seen = keyOccurrence.get(section.key) ?? 0;
    keyOccurrence.set(section.key, seen + 1);
    if (seen === 0 && !rightByKey.has(section.key)) {
      rightByKey.set(section.key, section);
    }
  }

  const pairedRight = new Set<Section>();
  const pairOfLeft = new Map<Section, Section>();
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

  const entries: SectionPair[] = left.map((section) => ({
    left: section,
    right: pairOfLeft.get(section),
  }));

  const pairIndexOfRight = new Map<Section, number>();
  entries.forEach((entry, index) => {
    if (entry.right) pairIndexOfRight.set(entry.right, index);
  });

  const rightOnly = right.filter((section) => !pairedRight.has(section));
  const rightOrderIndex = new Map<Section, number>();
  right.forEach((section, index) => rightOrderIndex.set(section, index));

  const insertions = new Map<number, Section[]>();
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

  const result: SectionPair[] = [];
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
