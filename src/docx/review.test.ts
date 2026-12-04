// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { readZip } from '@docx-editor.dev/core/store';
import {
  documentHasTrackedChanges,
  inspectReview,
  listRevisions,
  rejectRevisions,
  resolveRevisionById,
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

describe('rejectRevisions', () => {
  it('rejects tracked changes: insertions dropped, deletions kept', () => {
    const source = sample('revision-new.docx');
    const outcome = rejectRevisions(source);
    expect(outcome.error).toBeUndefined();
    expect(outcome.removed).toBeGreaterThan(0);

    const documentXml = partText(outcome.bytes, '/word/document.xml');
    expect(documentXml).not.toContain('<w:ins');
    expect(documentXml).not.toContain('<w:del');
    const text = plainText(documentXml);
    // Rejecting keeps the original (deleted) text and drops the inserted text.
    expect(text).toContain('30日');
    expect(text).toContain('每周五提交');
    expect(text).not.toContain('45日');
    expect(text).not.toContain('除双方另有书面约定外');
    expect(inspectReview(outcome.bytes).revisions).toBe(0);
  });

  it('leaves clean documents byte-identical', () => {
    const source = sample('revision-old.docx');
    const outcome = rejectRevisions(source);
    expect(outcome.removed).toBe(0);
    expect(outcome.bytes).toBe(source);
  });
});

describe('listRevisions', () => {
  it('enumerates tracked changes with ids and text', () => {
    const entries = listRevisions(sample('revision-new.docx'));
    expect(entries.length).toBeGreaterThan(0);
    for (const entry of entries) {
      expect(entry.id).toBeTruthy();
      expect(['ins', 'del', 'moveFrom', 'moveTo']).toContain(entry.kind);
    }
    // The revision fixture replaces 30日 with 45日, so an insert or delete covers that text.
    const hasPayment = entries.some(
      (entry) => entry.text.includes('30') || entry.text.includes('45'),
    );
    expect(hasPayment).toBe(true);
  });

  it('returns empty for clean documents', () => {
    expect(listRevisions(sample('revision-old.docx'))).toHaveLength(0);
  });
});

describe('resolveRevisionById', () => {
  it('accepts a single revision and leaves the rest intact', () => {
    const source = sample('revision-new.docx');
    const entries = listRevisions(source);
    expect(entries.length).toBeGreaterThan(1);
    const target = entries[0];
    const outcome = resolveRevisionById(source, target.id, 'accept');
    expect(outcome.removed).toBe(1);
    // One revision resolved; the rest remain.
    expect(inspectReview(outcome.bytes).revisions).toBe(entries.length - 1);
  });

  it('rejects a single revision and leaves the rest intact', () => {
    const source = sample('revision-new.docx');
    const entries = listRevisions(source);
    expect(entries.length).toBeGreaterThan(1);
    const target = entries[0];
    const outcome = resolveRevisionById(source, target.id, 'reject');
    expect(outcome.removed).toBe(1);
    expect(inspectReview(outcome.bytes).revisions).toBe(entries.length - 1);
  });

  it('leaves the document unchanged for an unknown id', () => {
    const source = sample('revision-new.docx');
    const outcome = resolveRevisionById(source, 'does-not-exist', 'accept');
    expect(outcome.removed).toBe(0);
    expect(outcome.bytes).toBe(source);
  });
});
