import { t, type I18nKey } from '../i18n';

export interface RunFormat {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  sizePt: number | null;
  font: string | null;
  color: string | null;
  highlight: string | null;
  verticalAlign: string | null;
}

export interface ParagraphFormat {
  blockId: string;
  text: string;
  styleId: string | null;
  alignment: string | null;
  indentLeft: number | null;
  indentRight: number | null;
  firstLineIndent: number | null;
  spacingBefore: number | null;
  spacingAfter: number | null;
  lineSpacing: string | null;
  numbering: string | null;
  runs: RunFormat[];
}

export type FormatMap = ReadonlyMap<string, ParagraphFormat>;

function runKey(run: RunFormat): string {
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

export function formatKey(format: ParagraphFormat): string {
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
  const runKeys = new Set(format.runs.map(runKey));
  return `${paragraphKey}::${[...runKeys].sort().join(';')}`;
}

export function paragraphFormatsEqual(left: ParagraphFormat, right: ParagraphFormat): boolean {
  return formatKey(left) === formatKey(right);
}

function distinct(formats: readonly RunFormat[], value: (run: RunFormat) => string): Set<string> {
  return new Set(formats.map((run) => value(run)));
}

function setsEqual(a: Set<string>, b: Set<string>): boolean {
  if (a.size !== b.size) return false;
  for (const item of a) {
    if (!b.has(item)) return false;
  }
  return true;
}

const RUN_ASPECTS: { key: I18nKey; value: (run: RunFormat) => string }[] = [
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

export function compareParagraphFormat(
  left: ParagraphFormat,
  right: ParagraphFormat,
): string | null {
  if (paragraphFormatsEqual(left, right)) return null;
  const aspects: string[] = [];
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
  if (
    left.spacingBefore !== right.spacingBefore ||
    left.spacingAfter !== right.spacingAfter
  ) {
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
