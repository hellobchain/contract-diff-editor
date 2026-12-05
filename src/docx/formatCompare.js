import { t } from '../i18n.js';

function runKey(run) {
  return [
    run.bold ? 'B' : '',
    run.italic ? 'I' : '',
    run.underline ? 'U' : '',
    run.strike ? 'S' : '',
    run.sizePt ?? '',
    run.font ?? '',
    run.color ?? '',
    run.highlight ?? '',
    run.verticalAlign ?? '',
  ].join('|');
}

export function formatKey(format) {
  const paragraphKey = [
    format.styleId ?? '',
    format.alignment ?? '',
    format.indentLeft ?? '',
    format.indentRight ?? '',
    format.firstLineIndent ?? '',
    format.spacingBefore ?? '',
    format.spacingAfter ?? '',
    format.lineSpacing ?? '',
    format.numbering ?? '',
  ].join('|');
  // Keep the ordered run sequence (not a Set) so that changes in *where* a run style sits within
  // the paragraph (e.g. bold on the first half vs the second) are not collapsed into the same key.
  const runKeys = format.runs.map(runKey).join(';');
  return `${paragraphKey}::${runKeys}`;
}

export function paragraphFormatsEqual(left, right) {
  return formatKey(left) === formatKey(right);
}

function distinct(formats, value) {
  return new Set(formats.map((run) => value(run)));
}

function setsEqual(a, b) {
  if (a.size !== b.size) return false;
  for (const item of a) {
    if (!b.has(item)) return false;
  }
  return true;
}

const RUN_ASPECTS = [
  { key: 'fmt.bold', value: (run) => String(run.bold) },
  { key: 'fmt.italic', value: (run) => String(run.italic) },
  { key: 'fmt.underline', value: (run) => String(run.underline) },
  { key: 'fmt.strike', value: (run) => String(run.strike) },
  { key: 'fmt.size', value: (run) => String(run.sizePt ?? '') },
  { key: 'fmt.font', value: (run) => run.font ?? '' },
  { key: 'fmt.color', value: (run) => run.color ?? '' },
  { key: 'fmt.highlight', value: (run) => run.highlight ?? '' },
  { key: 'fmt.vertical', value: (run) => run.verticalAlign ?? '' },
];

export function compareParagraphFormat(left, right) {
  if (paragraphFormatsEqual(left, right)) return null;
  const aspects = [];
  if (left.styleId !== right.styleId) aspects.push(t('fmt.style'));
  if (left.alignment !== right.alignment) aspects.push(t('fmt.alignment'));
  if (
    left.indentLeft !== right.indentLeft ||
    left.indentRight !== right.indentRight ||
    left.firstLineIndent !== right.firstLineIndent
  ) {
    aspects.push(t('fmt.indent'));
  }
  if (left.lineSpacing !== right.lineSpacing) aspects.push(t('fmt.lineSpacing'));
  if (left.spacingBefore !== right.spacingBefore || left.spacingAfter !== right.spacingAfter) {
    aspects.push(t('fmt.spacing'));
  }
  if (left.numbering !== right.numbering) aspects.push(t('fmt.numbering'));
  for (const aspect of RUN_ASPECTS) {
    if (!setsEqual(distinct(left.runs, aspect.value), distinct(right.runs, aspect.value))) {
      aspects.push(t(aspect.key));
    }
  }
  return aspects.length > 0 ? aspects.join(t('fmt.sep')) : t('fmt.generic');
}
