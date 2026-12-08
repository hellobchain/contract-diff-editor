import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { writeZip } from '@docx-editor.dev/core/store';
import { readParagraphFormats } from './format.js';
import { readParagraphs } from './paragraphs.js';

const readSample = (name) => readFileSync(new URL(`../../samples/${name}`, import.meta.url));

describe('readParagraphs', () => {
  it('reads body paragraphs with the same block ids and text format reader', () => {
    const bytes = readSample('complex-old.docx');
    const result = readParagraphs(bytes);
    expect(result.ok).toBe(true);

    const formats = readParagraphFormats(bytes);
    const body = result.paragraphs.filter((para) => para.blockId.startsWith('/word/document.xml#'));
    expect(body.length).toBeGreaterThan(0);
    for (const para of body) {
      expect(formats.get(para.blockId)?.text).toBe(para.text);
    }
  });

  it('reads header and footer stories after the body', () => {
    const result = readParagraphs(readSample('complex-old.docx'));
    const stories = result.paragraphs.filter((para) =>
      /^\/word\/(header|footer)\d+\.xml#/.test(para.blockId),
    );
    expect(stories.length).toBeGreaterThan(0);
    expect(stories.some((para) => para.text.includes('华信科技'))).toBe(true);
    expect(result.paragraphs.at(-1)?.blockId).toMatch(/^\/word\/footer\d+\.xml#/);
  });

  it('matches the paragraph counts the editor reports for large documents', () => {
    expect(
      readParagraphs(readSample('large-old.docx')).paragraphs.filter((para) =>
        para.blockId.startsWith('/word/document.xml#'),
      ).length,
    ).toBe(879);
    expect(
      readParagraphs(readSample('huge-old.docx')).paragraphs.filter((para) =>
        para.blockId.startsWith('/word/document.xml#'),
      ).length,
    ).toBe(5164);
  });

  it('rejects bytes that are not a DOCX package', () => {
    const result = readParagraphs(new TextEncoder().encode('not a docx'));
    expect(result.ok).toBe(false);
    expect(result.paragraphs).toEqual([]);
  });

  it('keeps inserted runs and drops deleted runs', () => {
    const result = readParagraphs(readSample('revision-new.docx'));
    expect(result.ok).toBe(true);
    const texts = result.paragraphs.map((para) => para.text);
    expect(texts).toContain('甲方应在45日内支付合同价款人民币100,000元。');
    expect(texts).toContain('除双方另有书面约定外，合同有效期为一年，自2024年1月1日起。');
    expect(texts).toContain('双方应友好协商解决争议，必要时提交仲裁。');
    expect(texts.join('\n')).not.toContain('30日内');
    expect(texts.join('\n')).not.toContain('五年');
  });

  it('reads text boxes, footnotes and endnotes as stories', () => {
    const enc = new TextEncoder();
    const documentXml =
      '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p><w:r><w:t>正文</w:t></w:r></w:p><w:p><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>文本框内容</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p></w:body></w:document>';
    const footnotesXml =
      '<?xml version="1.0"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1"><w:p><w:r><w:t>脚注文本</w:t></w:r></w:p></w:footnote></w:footnotes>';
    const endnotesXml =
      '<?xml version="1.0"?><w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:endnote w:id="1"><w:p><w:r><w:t>尾注文本</w:t></w:r></w:p></w:endnote></w:endnotes>';
    const contentTypes =
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
    const rootRels =
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
    const docRels =
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    const bytes = writeZip(
      new Map([
        ['[Content_Types].xml', enc.encode(contentTypes)],
        ['_rels/.rels', enc.encode(rootRels)],
        ['word/document.xml', enc.encode(documentXml)],
        ['word/footnotes.xml', enc.encode(footnotesXml)],
        ['word/endnotes.xml', enc.encode(endnotesXml)],
        ['word/_rels/document.xml.rels', enc.encode(docRels)],
      ]),
    );

    const result = readParagraphs(bytes);
    expect(result.ok).toBe(true);
    const texts = result.paragraphs.map((para) => para.text);
    expect(texts).toContain('正文');
    expect(texts).toContain('文本框内容');
    expect(texts).toContain('脚注文本');
    expect(texts).toContain('尾注文本');
    expect(result.paragraphs.some((para) => para.blockId.startsWith('/word/footnotes.xml#'))).toBe(
      true,
    );
    expect(result.paragraphs.some((para) => para.blockId.startsWith('/word/endnotes.xml#'))).toBe(
      true,
    );
  });
});
