import { describe, expect, it } from 'vitest';
import type { ParaInfo } from './types';
import {
  buildSections,
  clauseHeadingKey,
  hashText,
  looksLikeHeading,
  sectionBaseKey,
} from './clause';

const para = (blockId: string, text: string, index: number): ParaInfo => ({
  blockId,
  text,
  index,
});

describe('clauseHeadingKey', () => {
  it('recognises Chinese article headings', () => {
    expect(clauseHeadingKey('第一条 定义')).toBe('条:一');
    expect(clauseHeadingKey('第 12 条 付款')).toBe('条:12');
    expect(clauseHeadingKey('第三章 保密')).toBe('章:三');
  });

  it('recognises numbered and parenthesised headings', () => {
    expect(clauseHeadingKey('1.2、交付地点')).toBe('num:1.2');
    expect(clauseHeadingKey('一、总则')).toBe('cn:一');
    expect(clauseHeadingKey('（一）保密义务')).toBe('item:一');
    expect(clauseHeadingKey('(2) 付款方式')).toBe('item:2');
  });

  it('returns null for ordinary sentences', () => {
    expect(clauseHeadingKey('甲方应当在三十日内付款。')).toBeNull();
    expect(clauseHeadingKey('')).toBeNull();
  });

  it('treats article-and-paragraph numbering as body text', () => {
    expect(clauseHeadingKey('第4条第7款：双方确认本条款。')).toBeNull();
    expect(clauseHeadingKey('第4条（一）付款方式。')).toBeNull();
    expect(clauseHeadingKey('第4条 1、付款方式。')).toBeNull();
    expect(clauseHeadingKey('第4条约定的付款义务应当由甲方履行。')).toBeNull();
  });
});

describe('looksLikeHeading', () => {
  it('accepts short contract-like headings', () => {
    expect(looksLikeHeading('保密条款')).toBe(true);
    expect(looksLikeHeading('争议解决')).toBe(true);
  });

  it('rejects sentences and long text', () => {
    expect(looksLikeHeading('甲方应在三十日内完成付款。')).toBe(false);
    expect(looksLikeHeading('双方确认，本协议自签署之日起生效，任何一方不得单方解除。')).toBe(false);
  });
});

describe('buildSections', () => {
  const paragraphs = [
    para('p0', '双方经友好协商，达成如下协议。', 0),
    para('p1', '第一条 定义', 1),
    para('p2', '“产品”指合同项下货物。', 2),
    para('p3', '第二条 付款', 3),
    para('p4', '甲方应在 30 日内付款。', 4),
  ];

  it('splits preamble and explicit headings', () => {
    const sections = buildSections(paragraphs);
    expect(sections.map((section) => section.key)).toEqual(['pre', '条:一', '条:二']);
    expect(sections[0].heading).toBeNull();
    expect(sections[0].paragraphs.map((p) => p.blockId)).toEqual(['p0']);
    expect(sections[1].heading?.blockId).toBe('p1');
    expect(sections[1].paragraphs.map((p) => p.blockId)).toEqual(['p1', 'p2']);
    expect(sections[2].paragraphs.map((p) => p.blockId)).toEqual(['p3', 'p4']);
  });

  it('suffixes duplicate headings', () => {
    const sections = buildSections([
      para('a', '第一条 定义', 0),
      para('b', '第一条 定义', 1),
    ]);
    expect(sections.map((section) => section.key)).toEqual(['条:一', '条:一~1']);
    expect(sectionBaseKey(sections[1].key)).toBe('条:一');
  });

  it('keeps article-numbered paragraphs inside their section', () => {
    const sections = buildSections([
      para('h4', '第4条 付款', 0),
      para('b1', '第4条第1款：金额人民币100元。', 1),
      para('b2', '第4条第2款：期限为30日。', 2),
      para('h5', '第5条 交付', 3),
    ]);
    expect(sections.map((section) => section.key)).toEqual(['条:4', '条:5']);
    expect(sections[0].paragraphs.map((p) => p.blockId)).toEqual(['h4', 'b1', 'b2']);
  });

  it('uses content-hash fallback for heading-like paragraphs', () => {
    const sections = buildSections([
      para('x', '保密条款', 0),
      para('y', '双方应保守秘密。', 1),
    ]);
    expect(sections[0].key).toBe(`h:${hashText('保密条款')}`);
    expect(sections[0].paragraphs).toHaveLength(2);
  });
});
