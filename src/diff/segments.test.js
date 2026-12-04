import { describe, expect, it } from 'vitest';
import { buildSegments } from './segments.js';

describe('buildSegments', () => {
  it('marks changed and sensitive stretches', () => {
    const segments = buildSegments(
      '甲方应在30日内付款。',
      [{ start: 4, length: 2 }],
      [{ start: 4, length: 2, kind: 'duration' }],
    );
    expect(segments).toEqual([
      { text: '甲方应在', changed: false, sensitive: false },
      { text: '30', changed: true, sensitive: true },
      { text: '日内付款。', changed: false, sensitive: false },
    ]);
  });

  it('keeps a sensitive mark that sits outside the changed range', () => {
    const segments = buildSegments(
      '金额 100 元，期限 30 日。',
      [{ start: 3, length: 3 }],
      [{ start: 12, length: 2, kind: 'duration' }],
    );
    expect(segments.map((segment) => [segment.text, segment.changed, segment.sensitive])).toEqual([
      ['金额 ', false, false],
      ['100', true, false],
      [' 元，期限 ', false, false],
      ['30', false, true],
      [' 日。', false, false],
    ]);
  });

  it('returns nothing for empty text and clamps out-of-range offsets', () => {
    expect(buildSegments('', [{ start: 0, length: 3 }], [])).toEqual([]);
    expect(buildSegments('abc', [{ start: 2, length: 10 }], [])).toEqual([
      { text: 'ab', changed: false, sensitive: false },
      { text: 'c', changed: true, sensitive: false },
    ]);
    expect(buildSegments('abc', [{ start: -2, length: 4 }], [])).toEqual([
      { text: 'ab', changed: true, sensitive: false },
      { text: 'c', changed: false, sensitive: false },
    ]);
  });
});
