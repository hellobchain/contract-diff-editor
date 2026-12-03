import { describe, expect, it } from 'vitest';
import { computeDiff } from './engine';
import { DEFAULT_RULES } from './normalize';
import type { ParaInfo } from './types';

const BLOCK_PREFIX = '/word/document.xml#0';

interface ContractOptions {
  clauses: number;
  perClause: number;
  revised: boolean;
  headings: boolean;
}

function buildContract({ clauses, perClause, revised, headings }: ContractOptions): ParaInfo[] {
  const paragraphs: ParaInfo[] = [];
  const push = (text: string) => {
    paragraphs.push({ blockId: `${BLOCK_PREFIX}.${paragraphs.length}`, text, index: paragraphs.length });
  };

  push('大型采购合同（性能测试）');
  for (let clause = 1; clause <= clauses; clause += 1) {
    if (headings) push(`第${clause}条 约定事项`);
    for (let index = 1; index <= perClause; index += 1) {
      if (revised && index === 7 && clause % 8 === 4) continue;
      let amount = clause * 1000 + index * 17;
      let duration = 30 + (index % 5) * 10;
      if (revised && index % 10 === 5) {
        amount += 500;
        duration += 15;
      }
      push(
        `第${clause}条第${index}款：双方确认本条款项下第${index}项义务按约履行，` +
          `涉及金额人民币${amount}元，履行期限为${duration}日，验收标准以附件约定为准。`,
      );
    }
  }
  return paragraphs;
}

function timedDiff(left: ParaInfo[], right: ParaInfo[]): number {
  const start = performance.now();
  const result = computeDiff(left, right, DEFAULT_RULES);
  const elapsed = performance.now() - start;
  expect(result.chunks.length).toBeGreaterThan(0);
  return elapsed;
}

describe('large document performance', () => {
  it('aligns 800+ paragraphs with clause headings within budget', () => {
    const left = buildContract({ clauses: 40, perClause: 20, revised: false, headings: true });
    const right = buildContract({ clauses: 40, perClause: 20, revised: true, headings: true });
    expect(left.length).toBeGreaterThan(800);
    const elapsed = timedDiff(left, right);
    expect(elapsed).toBeLessThan(15_000);
  }, 30_000);

  it('falls back to greedy alignment on a single oversized section within budget', () => {
    const left = buildContract({ clauses: 1, perClause: 900, revised: false, headings: false });
    const right = buildContract({ clauses: 1, perClause: 900, revised: true, headings: false });
    const elapsed = timedDiff(left, right);
    expect(elapsed).toBeLessThan(15_000);
  }, 30_000);
});
