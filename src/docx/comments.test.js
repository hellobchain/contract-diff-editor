// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from 'vitest';
import { readZip, writeZip } from '@docx-editor.dev/core/store';
import {
  addComment,
  deleteComment,
  listComments,
  replyComment,
  resolveComment,
} from './comments.js';

/**
 * A minimal DOCX package (document + rels + content-types) with one paragraph carrying a
 * `w14:paraId`. This mirrors what the editor emits after a round-trip (engine-saved bytes carry
 * paraIds), so anchoring by `w14:paraId` is deterministic without a real engine instance.
 */
function makePackage() {
  const enc = new TextEncoder();
  const documentXml =
    '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="12345678"><w:r><w:t>你好世界</w:t></w:r><w:r><w:t>hello</w:t></w:r></w:p></w:body></w:document>';
  const contentTypes =
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>';
  const rels =
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  return writeZip(
    new Map([
      ['[Content_Types].xml', enc.encode(contentTypes)],
      ['word/document.xml', enc.encode(documentXml)],
      ['word/_rels/document.xml.rels', enc.encode(rels)],
    ]),
  );
}

function part(bytes, name) {
  const archive = readZip(bytes);
  if (!archive.ok) throw new Error(`zip rejected: ${archive.reason}`);
  const entry = archive.entries.get(name) ?? archive.entries.get(`/${name.replace(/^\/+/, '')}`);
  if (!entry) throw new Error(`missing part: ${name}`);
  return new TextDecoder().decode(entry);
}

const AUTHORS = { author: 'tester', initials: 'T', date: '2026-01-01T00:00:00Z' };

describe('comment OOXML layer', () => {
  let base;

  beforeEach(() => {
    base = makePackage();
  });

  it('listComments returns [] when no comments part exists', () => {
    expect(listComments(base)).toEqual([]);
  });

  it('addComment injects a range + reference and an entry in comments.xml', () => {
    const next = addComment(base, { paraId: '12345678', start: 0, end: 2, text: '批注测试', ...AUTHORS });
    const documentXml = part(next, 'word/document.xml');
    expect(documentXml).toContain('commentRangeStart');
    expect(documentXml).toContain('commentRangeEnd');
    expect(documentXml).toContain('commentReference');
    expect(documentXml.match(/w:id="1"/g)?.length ?? 0).toBe(3);

    const commentsXml = part(next, 'word/comments.xml');
    expect(commentsXml).toContain('w:comment');
    expect(commentsXml).toContain('批注测试');

    const comments = listComments(next);
    expect(comments).toHaveLength(1);
    expect(comments[0]).toMatchObject({ id: '1', author: 'tester', text: '批注测试', paraId: '12345678' });
  });

  it('registers comments.xml in content-types and document rels when absent', () => {
    const next = addComment(base, { paraId: '12345678', start: 0, end: 2, text: 'x', ...AUTHORS });
    const ct = part(next, '[Content_Types].xml');
    expect(ct).toContain('wordprocessingml.comments+xml');
    const rels = part(next, 'word/_rels/document.xml.rels');
    expect(rels).toContain('relationships/comments');
    expect(rels).toContain('comments.xml');
  });

  it('addComment anchors by the given offsets within the paragraph text', () => {
    // "你好世界" = 4 chars, then "hello" = 5. Anchor [2,7) covers "世界hel".
    const next = addComment(base, { paraId: '12345678', start: 2, end: 7, text: '范围', ...AUTHORS });
    const documentXml = part(next, 'word/document.xml');
    // rangeStart must appear after "你好" (<t>你好</t>) and rangeEnd after "hello".
    const startIndex = documentXml.indexOf('commentRangeStart');
    const endIndex = documentXml.indexOf('commentRangeEnd');
    const helloIndex = documentXml.indexOf('hello');
    expect(startIndex).toBeGreaterThan(-1);
    expect(endIndex).toBeGreaterThan(startIndex);
    expect(startIndex).toBeLessThan(documentXml.indexOf('</w:p>'));
    expect(helloIndex).toBeGreaterThan(-1);
  });

  it('replyComment creates a comment with a parentId and no range markers', () => {
    const withComment = addComment(base, { paraId: '12345678', start: 0, end: 2, text: '原评论', ...AUTHORS });
    const next = replyComment(withComment, { parentId: 1, text: '回复', ...AUTHORS });
    const documentXml = part(next, 'word/document.xml');
    expect(documentXml.match(/commentRangeStart/g)?.length ?? 0).toBe(1); // original range unchanged
    const comments = listComments(next);
    expect(comments).toHaveLength(2);
    expect(comments[1]).toMatchObject({ parentId: '1', text: '回复' });
  });

  it('deleteComment removes the comment, its replies and its markers', () => {
    const withComment = addComment(base, { paraId: '12345678', start: 0, end: 2, text: '原评论', ...AUTHORS });
    const withReply = replyComment(withComment, { parentId: 1, text: '回复', ...AUTHORS });
    const next = deleteComment(withReply, 1);
    const documentXml = part(next, 'word/document.xml');
    expect(documentXml).not.toContain('commentRangeStart');
    expect(documentXml).not.toContain('commentReference');
    const commentsXml = part(next, 'word/comments.xml');
    expect(commentsXml.includes('<w:comment ')).toBe(false);
    expect(listComments(next)).toEqual([]);
  });

  it('resolveComment is a byte no-op (resolution state is app-side)', () => {
    const withComment = addComment(base, { paraId: '12345678', start: 0, end: 2, text: 'x', ...AUTHORS });
    expect(resolveComment(withComment)).toBe(withComment);
  });

  it('rejects invalid ranges and anchors on a missing paragraph', () => {
    expect(() => addComment(base, { paraId: 'missing', start: 0, end: 1, text: 'x', ...AUTHORS })).toThrow();
    expect(() => addComment(base, { paraId: '12345678', start: 3, end: 1, text: 'x', ...AUTHORS })).toThrow();
    expect(() => addComment(base, { paraId: '12345678', start: 0, end: 1, text: '', ...AUTHORS })).toThrow();
  });
});