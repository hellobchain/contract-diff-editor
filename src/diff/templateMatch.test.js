import { describe, expect, it } from 'vitest';
import { templateMatchToChunks } from './templateMatch.js';

const para = (blockId, text) => ({ blockId, text });

// 合同全文：段0「甲乙双方签订」6 字符 [0,6)，段1「本合同有效」5 字符 [6,11)
const contractParagraphs = [
  para('/word/document.xml#0.0.0', '甲乙双方签订'),
  para('/word/document.xml#0.0.1', '本合同有效'),
];

// 模板全文：段0「中交路建」4 字符 [0,4)，段1「模板条款」4 字符 [4,8)
const templateParagraphs = [
  para('/word/document.xml#0.0.0', '中交路建'),
  para('/word/document.xml#0.0.1', '模板条款'),
];

describe('templateMatchToChunks', () => {
  it('REPLACE 映射为 modified，并换算段内偏移', () => {
    const result = templateMatchToChunks(
      {
        foci: [
          {
            focus_id: 'N001',
            kind: 'REPLACE',
            start: 0,
            end: 4,
            text: '甲乙',
            template_start: 0,
            template_end: 2,
            template_text: '中交',
          },
        ],
      },
      contractParagraphs,
      templateParagraphs,
    );

    expect(result.chunks).toHaveLength(1);
    const chunk = result.chunks[0];
    expect(chunk.id).toBe('tm:N001');
    expect(chunk.kind).toBe('modified');
    expect(chunk.left.blockId).toBe('/word/document.xml#0.0.0');
    expect(chunk.leftRanges).toEqual([{ start: 0, length: 4 }]);
    expect(chunk.right.blockId).toBe('/word/document.xml#0.0.0');
    expect(chunk.rightRanges).toEqual([{ start: 0, length: 2 }]);
  });

  it('跨段偏移定位到第二段', () => {
    const result = templateMatchToChunks(
      {
        foci: [
          {
            focus_id: 'N002',
            kind: 'REPLACE',
            start: 7,
            end: 9,
            text: '同有',
            template_start: 0,
            template_end: 2,
            template_text: '中交',
          },
        ],
      },
      contractParagraphs,
      templateParagraphs,
    );

    const chunk = result.chunks[0];
    expect(chunk.left.blockId).toBe('/word/document.xml#0.0.1');
    expect(chunk.leftRanges).toEqual([{ start: 1, length: 2 }]);
  });

  it('NEW 映射为 added，合同侧无对应段落', () => {
    const result = templateMatchToChunks(
      {
        foci: [
          {
            focus_id: 'N046',
            kind: 'NEW',
            start: 6,
            end: 11,
            text: '本合同有效',
            template_start: null,
            template_end: null,
            template_text: '',
          },
        ],
      },
      contractParagraphs,
      templateParagraphs,
    );

    const chunk = result.chunks[0];
    expect(chunk.kind).toBe('added');
    expect(chunk.left).toBeNull();
    expect(chunk.right.blockId).toBe('/word/document.xml#0.0.1');
    expect(chunk.leftRanges).toEqual([]);
    expect(chunk.rightRanges).toEqual([{ start: 0, length: 5 }]);
  });

  it('REMOVED 映射为 deleted，合同侧零宽、无右侧', () => {
    const result = templateMatchToChunks(
      {
        foci: [
          {
            focus_id: 'N017',
            kind: 'REMOVED',
            start: 4,
            end: 4,
            text: '',
            template_start: 0,
            template_end: 2,
            template_text: '中交',
          },
        ],
      },
      contractParagraphs,
      templateParagraphs,
    );

    const chunk = result.chunks[0];
    expect(chunk.kind).toBe('deleted');
    expect(chunk.left.blockId).toBe('/word/document.xml#0.0.0');
    expect(chunk.right).toBeNull();
    expect(chunk.leftRanges).toEqual([]);
    expect(chunk.rightRanges).toEqual([]);
  });

  it('FILL / INSERT 降级为 modified', () => {
    const result = templateMatchToChunks(
      {
        foci: [
          { focus_id: 'N003', kind: 'FILL', start: 2, end: 6, text: '双方', template_start: 2, template_end: 2, template_text: '' },
          { focus_id: 'N004', kind: 'INSERT', start: 6, end: 8, text: '签订', template_start: 2, template_end: 2, template_text: '' },
        ],
      },
      contractParagraphs,
      templateParagraphs,
    );

    expect(result.chunks.map((c) => c.kind)).toEqual(['modified', 'modified']);
  });

  it('stats 统计正确', () => {
    const result = templateMatchToChunks(
      {
        foci: [
          { focus_id: 'N001', kind: 'REPLACE', start: 0, end: 4, text: '甲乙', template_start: 0, template_end: 2, template_text: '中交' },
          { focus_id: 'N002', kind: 'NEW', start: 6, end: 11, text: '本合同有效', template_start: null, template_end: null, template_text: '' },
          { focus_id: 'N003', kind: 'REMOVED', start: 4, end: 4, text: '', template_start: 0, template_end: 2, template_text: '中交' },
        ],
      },
      contractParagraphs,
      templateParagraphs,
    );

    expect(result.stats).toEqual({
      modified: 1,
      added: 1,
      deleted: 1,
      formatted: 0,
      total: 3,
      groups: 3,
    });
    expect(result.groups).toHaveLength(3);
  });

  it('空 foci 返回空结果', () => {
    const result = templateMatchToChunks({ foci: [] }, contractParagraphs, templateParagraphs);
    expect(result.chunks).toEqual([]);
    expect(result.stats.total).toBe(0);
  });
});