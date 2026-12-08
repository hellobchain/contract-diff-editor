import { describe, expect, it } from 'vitest';
import { buildFormatCommand } from './formatCommands.js';

describe('buildFormatCommand', () => {
  it('maps toggle intents to toggleMark', () => {
    expect(buildFormatCommand({ toggle: 'bold' })).toEqual({
      type: 'toggleMark',
      mark: 'bold',
    });
    expect(buildFormatCommand({ toggle: 'underline' })).toEqual({
      type: 'toggleMark',
      mark: 'underline',
    });
    expect(buildFormatCommand({ toggle: 'unexpected' })).toBeNull();
  });

  it('maps fontSize / fontFamily / color to applyFormatting', () => {
    expect(buildFormatCommand({ fontSizePt: 14 })).toEqual({
      type: 'applyFormatting',
      marks: { fontSizePt: 14 },
    });
    expect(buildFormatCommand({ fontFamily: 'SimSun' })).toEqual({
      type: 'applyFormatting',
      marks: { fontFamily: 'SimSun' },
    });
    expect(buildFormatCommand({ color: '#C00000' })).toEqual({
      type: 'applyFormatting',
      marks: { color: { kind: 'hex', value: 'C00000' } },
    });
    expect(buildFormatCommand({ color: 'ff00cc' })).toEqual({
      type: 'applyFormatting',
      marks: { color: { kind: 'hex', value: 'FF00CC' } },
    });
  });

  it('rejects malformed color and non-finite sizes', () => {
    expect(buildFormatCommand({ color: 'red' })).toBeNull();
    expect(buildFormatCommand({ fontSizePt: 0 })).toBeNull();
    expect(buildFormatCommand({ fontSizePt: NaN })).toBeNull();
  });

  it('maps paragraph intents to their commands', () => {
    expect(buildFormatCommand({ align: 'center' })).toEqual({
      type: 'setAlignment',
      align: 'center',
    });
    expect(buildFormatCommand({ indent: 'increase' })).toEqual({
      type: 'adjustIndent',
      direction: 'increase',
    });
    expect(buildFormatCommand({ lineSpacing: { rule: 'multiple', value: 1.5 } })).toEqual({
      type: 'setLineSpacing',
      rule: 'multiple',
      value: 1.5,
    });
    expect(buildFormatCommand({ list: 'bullet' })).toEqual({
      type: 'toggleList',
      kind: 'bullet',
    });
    expect(buildFormatCommand({ clear: true })).toEqual({ type: 'clearFormatting' });
  });

  it('returns null for empty / unknown intents', () => {
    expect(buildFormatCommand()).toBeNull();
    expect(buildFormatCommand({})).toBeNull();
    expect(buildFormatCommand({ align: 'stretch' })).toBeNull();
  });
});