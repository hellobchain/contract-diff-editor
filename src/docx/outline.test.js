// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { writeZip } from '@docx-editor.dev/core/store';
import { buildOutline } from './outline.js';

function makePackage(paragraphs) {
  const enc = new TextEncoder();
  const body = paragraphs
    .map(
      (p) =>
        `<w:p w14:paraId="${p.id}"><w:pPr>${p.pPr ?? ''}</w:pPr><w:r><w:t>${p.text}</w:t></w:r></w:p>`,
    )
    .join('');
  const documentXml = `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}</w:body></w:document>`;
  const contentTypes =
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
  const rootRels =
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
  const docRels =
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  return writeZip(
    new Map([
      ['[Content_Types].xml', enc.encode(contentTypes)],
      ['_rels/.rels', enc.encode(rootRels)],
      ['word/document.xml', enc.encode(documentXml)],
      ['word/_rels/document.xml.rels', enc.encode(docRels)],
    ]),
  );
}

describe('buildOutline', () => {
  it('extracts HeadingN paragraphs in document order with levels', () => {
    const bytes = makePackage([
      { id: '10000001', text: '第一章 总则', pPr: '<w:pStyle w:val="Heading1"/>' },
      { id: '10000002', text: '1.1 目的', pPr: '<w:pStyle w:val="Heading2"/>' },
      { id: '10000003', text: '正文段落，不是标题' },
      { id: '10000004', text: '第二章 付款', pPr: '<w:pStyle w:val="Heading1"/>' },
    ]);

    const { outline } = buildOutline(bytes);
    expect(outline.map((o) => o.text)).toEqual(['第一章 总则', '1.1 目的', '第二章 付款']);
    expect(outline.map((o) => o.level)).toEqual([1, 2, 1]);
    expect(outline[0].blockId.startsWith('/word/document.xml#')).toBe(true);
  });

  it('supports Chinese 标题N styles', () => {
    const bytes = makePackage([
      { id: '20000001', text: '标题一', pPr: '<w:pStyle w:val="标题1"/>' },
      { id: '20000002', text: '标题二', pPr: '<w:pStyle w:val="标题2"/>' },
    ]);

    const { outline } = buildOutline(bytes);
    expect(outline.map((o) => o.level)).toEqual([1, 2]);
  });

  it('uses outlineLvl when present and ignores non-heading paragraphs', () => {
    const bytes = makePackage([
      { id: '30000001', text: '普通段落' },
      { id: '30000002', text: '大纲项', pPr: '<w:outlineLvl w:val="2"/>' },
    ]);

    const { outline } = buildOutline(bytes);
    expect(outline.length).toBe(1);
    expect(outline[0].text).toBe('大纲项');
    // outlineLvl 2 → level 3 (1-based).
    expect(outline[0].level).toBe(3);
  });

  it('returns empty outline when there are no headings', () => {
    const bytes = makePackage([
      { id: '40000001', text: '只有正文' },
      { id: '40000002', text: '也是正文' },
    ]);

    const { outline } = buildOutline(bytes);
    expect(outline).toEqual([]);
  });
});