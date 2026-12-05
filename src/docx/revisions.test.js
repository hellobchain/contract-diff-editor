// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { readZip } from '@docx-editor.dev/core/store';
import { alignParagraphs } from '../diff/pairing.js';
import { toParaInfos } from '../diff/engine.js';
import { readParagraphs } from './paragraphs.js';
import { generateRevisions } from './revisions.js';

function sample(name) {
  return new Uint8Array(readFileSync(path.resolve(process.cwd(), 'samples', name)));
}

function partText(bytes, name) {
  const archive = readZip(bytes);
  if (!archive.ok) throw new Error(`zip rejected: ${archive.reason}`);
  const entry = archive.entries.get(name);
  if (!entry) throw new Error(`missing part: ${name}`);
  return new TextDecoder().decode(entry);
}

describe('generateRevisions', () => {
  it('generates w:ins/w:del markers by comparing edited vs original', () => {
    const original = sample('complex-old.docx');
    const edited = sample('complex-new.docx');
    const leftParas = toParaInfos(readParagraphs(original).paragraphs);
    const rightParas = toParaInfos(readParagraphs(edited).paragraphs);
    const steps = alignParagraphs(leftParas, rightParas, {
      whitespace: true,
      fullwidth: true,
      dates: false,
      companyNames: false,
      companyKeywords: [],
    });
    const outcome = generateRevisions(edited, original, steps, { author: 'Review' });

    expect(outcome.revisions).toBeGreaterThan(0);
    const documentXml = partText(outcome.bytes, '/word/document.xml');
    expect(documentXml).toContain('<w:ins');
    expect(documentXml).toContain('<w:del');
  });

  it('leaves identical documents unchanged', () => {
    const bytes = sample('complex-old.docx');
    const leftParas = toParaInfos(readParagraphs(bytes).paragraphs);
    const rightParas = toParaInfos(readParagraphs(bytes).paragraphs);
    const steps = alignParagraphs(leftParas, rightParas, {
      whitespace: true,
      fullwidth: true,
      dates: false,
      companyNames: false,
      companyKeywords: [],
    });
    const outcome = generateRevisions(bytes, bytes, steps, { author: 'Review' });

    expect(outcome.revisions).toBe(0);
    const documentXml = partText(outcome.bytes, '/word/document.xml');
    expect(documentXml).not.toContain('<w:ins');
    expect(documentXml).not.toContain('<w:del');
  });
});
