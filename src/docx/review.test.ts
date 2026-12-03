// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { readZip } from '@docx-editor.dev/core/store';
import {
  documentHasTrackedChanges,
  inspectReview,
  stripRevisions,
} from './review';

function sample(name: string): Uint8Array {
  return new Uint8Array(readFileSync(path.resolve(process.cwd(), 'samples', name)));
}

function partText(bytes: Uint8Array, name: string): string {
  const archive = readZip(bytes);
  if (!archive.ok) throw new Error(`zip rejected: ${archive.reason}`);
  const entry = archive.entries.get(name);
  if (!entry) throw new Error(`missing part: ${name}`);
  return new TextDecoder().decode(entry);
}

function plainText(xml: string): string {
  return xml.replace(/<[^>]+>/g, '');
}

describe('inspectReview', () => {
  it('counts revision markers and comments in the revision fixture', () => {
    const meta = inspectReview(sample('revision-new.docx'));
    expect(meta.revisions).toBeGreaterThan(0);
    expect(meta.comments).toBe(1);
  });

  it('reports clean documents as revision-free', () => {
    expect(inspectReview(sample('revision-old.docx')).revisions).toBe(0);
    expect(inspectReview(sample('large-old.docx')).revisions).toBe(0);
  });

  it('backs documentHasTrackedChanges', () => {
    expect(documentHasTrackedChanges(sample('revision-new.docx'))).toBe(true);
    expect(documentHasTrackedChanges(sample('revision-old.docx'))).toBe(false);
  });
});

describe('stripRevisions', () => {
  it('accepts tracked changes and keeps comments', () => {
    const source = sample('revision-new.docx');
    const outcome = stripRevisions(source);
    expect(outcome.error).toBeUndefined();
    expect(outcome.removed).toBeGreaterThan(0);

    const documentXml = partText(outcome.bytes, '/word/document.xml');
    expect(documentXml).not.toContain('<w:ins');
    expect(documentXml).not.toContain('<w:del');
    const text = plainText(documentXml);
    expect(text).toContain('45日');
    expect(text).toContain('除双方另有书面约定外');
    expect(text).toContain('，必要时提交仲裁');
    expect(text).not.toContain('30日');
    expect(text).not.toContain('每周五提交');

    const commentsXml = partText(outcome.bytes, '/word/comments.xml');
    expect(commentsXml).toContain('付款金额以财务复核为准');
    expect(inspectReview(outcome.bytes).revisions).toBe(0);
    expect(inspectReview(outcome.bytes).comments).toBe(1);
  });

  it('leaves clean documents byte-identical', () => {
    const source = sample('revision-old.docx');
    const outcome = stripRevisions(source);
    expect(outcome.removed).toBe(0);
    expect(outcome.bytes).toBe(source);
  });
});
