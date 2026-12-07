import { describe, expect, it, vi } from 'vitest';
import { runTemplateMatchJob } from './diff.js';

vi.mock('../src/docx/paragraphs.js', () => ({
  readParagraphs: vi.fn(),
}));

import { readParagraphs } from '../src/docx/paragraphs.js';

const readParagraphsMock = vi.mocked(readParagraphs);

// 合同全文：段0「甲乙双方签订」6 字符 [0,6)，段1「本合同有效」5 字符 [6,11)
const contractParagraphs = [
  { blockId: '/word/document.xml#0.0.0', text: '甲乙双方签订' },
  { blockId: '/word/document.xml#0.0.1', text: '本合同有效' },
];

// 模板全文：段0「中交路建」4 字符 [0,4)，段1「模板条款」4 字符 [4,8)
const templateParagraphs = [
  { blockId: '/word/document.xml#0.0.0', text: '中交路建' },
  { blockId: '/word/document.xml#0.0.1', text: '模板条款' },
];

function input(overrides = {}) {
  return {
    contractBytes: new Uint8Array([1, 2, 3]),
    templateBytes: new Uint8Array([4, 5, 6]),
    contractFileName: 'contract.docx',
    templateFileName: 'template.docx',
    templateMatch: {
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
    ...overrides,
  };
}

describe('runTemplateMatchJob', () => {
  it('converts template_match foci into chunks', () => {
    readParagraphsMock.mockReturnValueOnce({ ok: true, paragraphs: contractParagraphs });
    readParagraphsMock.mockReturnValueOnce({ ok: true, paragraphs: templateParagraphs });

    const result = runTemplateMatchJob(input());

    expect(result.chunks).toHaveLength(1);
    const chunk = result.chunks[0];
    expect(chunk.id).toBe('tm:N001');
    expect(chunk.kind).toBe('modified');
    expect(chunk.left).toEqual({
      blockId: '/word/document.xml#0.0.0',
      text: '甲乙双方签订',
    });
    expect(chunk.leftRanges).toEqual([{ start: 0, length: 4 }]);
    expect(chunk.right).toEqual({ blockId: '/word/document.xml#0.0.0', text: '中交路建' });
    expect(chunk.rightRanges).toEqual([{ start: 0, length: 2 }]);
    expect(result.stats).toEqual({
      modified: 1,
      added: 0,
      deleted: 0,
      formatted: 0,
      total: 1,
      groups: 1,
    });
  });

  it('reports contract and template paragraph counts', () => {
    readParagraphsMock.mockReturnValueOnce({ ok: true, paragraphs: contractParagraphs });
    readParagraphsMock.mockReturnValueOnce({ ok: true, paragraphs: templateParagraphs });

    const result = runTemplateMatchJob(input());

    expect(result.contract).toEqual({ fileName: 'contract.docx', paragraphs: 2 });
    expect(result.template).toEqual({ fileName: 'template.docx', paragraphs: 2 });
  });

  it('throws when the contract document cannot be parsed', () => {
    readParagraphsMock.mockReturnValueOnce({ ok: false, reason: '损坏的 ZIP', paragraphs: [] });

    expect(() => runTemplateMatchJob(input())).toThrow('合同文档无法解析');
  });

  it('throws when the template document cannot be parsed', () => {
    readParagraphsMock.mockReturnValueOnce({ ok: true, paragraphs: contractParagraphs });
    readParagraphsMock.mockReturnValueOnce({ ok: false, reason: '损坏的 ZIP', paragraphs: [] });

    expect(() => runTemplateMatchJob(input())).toThrow('模板文档无法解析');
  });
});