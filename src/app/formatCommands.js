/**
 * Pure mapping from a "排版面板意图" to an engine `exec` command.
 *
 * The panel never talks to the engine directly; it converts a declarative intent into the
 * toolbar-vocabulary command object the surface editor accepts, so the vocabulary and the
 * intent→command table are unit-testable in node (no editor, no surface).
 *
 * Each intent is an object with a single controlling field:
 *   - { toggle: 'bold' | 'italic' | 'underline' | 'strike' }      -> toggleMark
 *   - { fontSizePt: number }                                       -> applyFormatting
 *   - { fontFamily: string }                                       -> applyFormatting
 *   - { color: '#RRGGBB' }                                          -> applyFormatting
 *   - { align: 'left' | 'center' | 'right' | 'justify' }          -> setAlignment
 *   - { indent: 'increase' | 'decrease' }                          -> adjustIndent
 *   - { lineSpacing: { rule, value } }                             -> setLineSpacing (rule 'multiple' value in lines)
 *   - { list: 'bullet' | 'ordered' }                               -> toggleList
 *   - { clear: true }                                              -> clearFormatting
 *
 * Unknown or empty intents return `null` so the caller can no-op gracefully.
 */

const TOGGLE_MARKS = {
  bold: 'bold',
  italic: 'italic',
  underline: 'underline',
  strike: 'strike',
};

export function buildFormatCommand(intent) {
  if (!intent || typeof intent !== 'object') return null;

  if (intent.toggle) {
    const mark = TOGGLE_MARKS[intent.toggle];
    return mark ? { type: 'toggleMark', mark } : null;
  }

  if (typeof intent.fontSizePt === 'number' && Number.isFinite(intent.fontSizePt) && intent.fontSizePt > 0) {
    return { type: 'applyFormatting', marks: { fontSizePt: intent.fontSizePt } };
  }

  if (typeof intent.fontFamily === 'string' && intent.fontFamily) {
    return { type: 'applyFormatting', marks: { fontFamily: intent.fontFamily } };
  }

  if (typeof intent.color === 'string' && /^#?[0-9a-fA-F]{6}$/.test(intent.color)) {
    // The engine's run colour is a structured ColorValue; a hex colour is `{ kind:'hex',
    // value }` with a bare 6-digit hex (the OOXML `w:val` spelling). Strip any `#` the color
    // picker produced.
    return {
      type: 'applyFormatting',
      marks: { color: { kind: 'hex', value: intent.color.replace(/^#/, '').toUpperCase() } },
    };
  }

  if (
    intent.align === 'left' ||
    intent.align === 'center' ||
    intent.align === 'right' ||
    intent.align === 'justify'
  ) {
    return { type: 'setAlignment', align: intent.align };
  }

  if (intent.indent === 'increase' || intent.indent === 'decrease') {
    return { type: 'adjustIndent', direction: intent.indent };
  }

  if (intent.lineSpacing && intent.lineSpacing.rule === 'multiple') {
    const value = Number(intent.lineSpacing.value);
    if (Number.isFinite(value) && value > 0) {
      return { type: 'setLineSpacing', rule: 'multiple', value };
    }
  }

  if (intent.list === 'bullet' || intent.list === 'ordered') {
    return { type: 'toggleList', kind: intent.list };
  }

  if (intent.clear === true) {
    return { type: 'clearFormatting' };
  }

  return null;
}