import { describe, expect, it } from 'vitest';
import { isBodyBlockId, isComparableBlockId, storyKindOf } from './body.js';

describe('storyKindOf', () => {
  it('classifies body, header, footer, footnote and endnote block ids', () => {
    expect(storyKindOf('/word/document.xml#0.0.1')).toBe('body');
    expect(storyKindOf('/word/header1.xml#0.0')).toBe('header');
    expect(storyKindOf('/word/header12.xml#0.0')).toBe('header');
    expect(storyKindOf('/word/footer1.xml#0.0')).toBe('footer');
    expect(storyKindOf('/word/footnotes.xml#0.0')).toBe('footnote');
    expect(storyKindOf('/word/endnotes.xml#0.0')).toBe('endnote');
    expect(storyKindOf('l0')).toBe('other');
    expect(isBodyBlockId('/word/document.xml#0.0.1')).toBe(true);
    expect(isBodyBlockId('/word/header1.xml#0.0')).toBe(false);
  });
});

describe('isComparableBlockId', () => {
  it('only includes headers, footers, footnotes and endnotes when requested', () => {
    expect(isComparableBlockId('/word/document.xml#0.0.1', false)).toBe(true);
    expect(isComparableBlockId('/word/header1.xml#0.0', false)).toBe(false);
    expect(isComparableBlockId('/word/footer1.xml#0.0', false)).toBe(false);
    expect(isComparableBlockId('/word/footnotes.xml#0.0', false)).toBe(false);
    expect(isComparableBlockId('/word/endnotes.xml#0.0', false)).toBe(false);
    expect(isComparableBlockId('/word/header1.xml#0.0', true)).toBe(true);
    expect(isComparableBlockId('/word/footer1.xml#0.0', true)).toBe(true);
    expect(isComparableBlockId('/word/footnotes.xml#0.0', true)).toBe(true);
    expect(isComparableBlockId('/word/endnotes.xml#0.0', true)).toBe(true);
  });
});
