import { openHeadlessDocument } from '@docx-editor.dev/core/store';
import type { OoxmlElement, OoxmlNode } from '@docx-editor.dev/core/store';

export interface RunFormat {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  sizePt: number | null;
  font: string | null;
}

export interface ParagraphFormat {
  blockId: string;
  text: string;
  styleId: string | null;
  runs: RunFormat[];
}

export type FormatMap = ReadonlyMap<string, ParagraphFormat>;

const BODY_PREFIX = '/word/document.xml#';
const INLINE_CONTAINERS = new Set([
  'hyperlink',
  'contentControl',
  'contentControlContent',
  'revisionContent',
  'fldSimple',
  'generic',
]);

export function isBodyBlockId(blockId: string): boolean {
  return blockId.startsWith(BODY_PREFIX);
}

function isElement(node: OoxmlNode): node is OoxmlElement {
  return node.kind !== 'textValue';
}

function elements(node: OoxmlElement): OoxmlElement[] {
  const out: OoxmlElement[] = [];
  for (const item of node.children) {
    if (isElement(item)) out.push(item);
  }
  return out;
}

function child(node: OoxmlElement | null, localName: string): OoxmlElement | null {
  if (!node) return null;
  return elements(node).find((el) => el.localName === localName) ?? null;
}

function attr(node: OoxmlElement, localName: string): string | null {
  return node.attributes.find((a) => a.localName === localName)?.value ?? null;
}

function onOff(parent: OoxmlElement | null, localName: string): boolean {
  const el = child(parent, localName);
  if (!el) return false;
  const val = attr(el, 'val');
  return val !== '0' && val !== 'false' && val !== 'off';
}

function collectText(node: OoxmlElement, out: string[]): void {
  for (const item of node.children) {
    if (!isElement(item)) {
      out.push(item.value);
    } else if (item.kind === 'text') {
      collectText(item, out);
    } else if (INLINE_CONTAINERS.has(item.kind)) {
      collectText(item, out);
    }
  }
}

function readRunFormat(run: OoxmlElement): RunFormat {
  const rPr = child(run, 'rPr');
  const sz = rPr ? child(rPr, 'sz') : null;
  const szValue = sz ? Number(attr(sz, 'val')) : NaN;
  const fonts = rPr ? child(rPr, 'rFonts') : null;
  const font = fonts
    ? attr(fonts, 'ascii') ?? attr(fonts, 'hAnsi') ?? attr(fonts, 'eastAsia')
    : null;
  const u = rPr ? child(rPr, 'u') : null;
  const uVal = u ? attr(u, 'val') : null;
  return {
    bold: onOff(rPr, 'b'),
    italic: onOff(rPr, 'i'),
    underline: u !== null && uVal !== 'none' && uVal !== '0' && uVal !== 'false',
    strike: onOff(rPr, 'strike') || onOff(rPr, 'dstrike'),
    sizePt: Number.isFinite(szValue) && szValue > 0 ? szValue / 2 : null,
    font: font || null,
  };
}

function readRuns(node: OoxmlElement, runs: { text: string; format: RunFormat }[]): void {
  for (const item of elements(node)) {
    if (item.kind === 'run') {
      const parts: string[] = [];
      collectText(item, parts);
      const text = parts.join('');
      if (text.length > 0) runs.push({ text, format: readRunFormat(item) });
    } else if (INLINE_CONTAINERS.has(item.kind)) {
      readRuns(item, runs);
    }
  }
}

function resolvePath(root: OoxmlElement, segments: readonly string[]): OoxmlElement | null {
  let node: OoxmlElement | null = root;
  for (const segment of segments) {
    const index = Number(segment);
    const list = elements(node);
    node = Number.isInteger(index) ? list[index] ?? null : null;
    if (!node) return null;
  }
  return node;
}

export function readParagraphFormats(bytes: ArrayBuffer | Uint8Array): FormatMap {
  const map = new Map<string, ParagraphFormat>();
  let root: OoxmlElement;
  try {
    const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    const opened = openHeadlessDocument(data);
    if (!opened.ok) return map;
    root = opened.view.part().root;
  } catch {
    return map;
  }

  const visit = (blockId: string) => {
    if (!isBodyBlockId(blockId)) return;
    const segments = blockId.slice(BODY_PREFIX.length).split('.');
    if (segments.length < 2) return;
    const node = resolvePath(root, segments.slice(1));
    if (!node || node.kind !== 'paragraph') return;
    const pPr = child(node, 'pPr');
    const pStyle = pPr ? child(pPr, 'pStyle') : null;
    const runs: { text: string; format: RunFormat }[] = [];
    readRuns(node, runs);
    map.set(blockId, {
      blockId,
      text: runs.map((run) => run.text).join(''),
      styleId: pStyle ? attr(pStyle, 'val') : null,
      runs: runs.map((run) => run.format),
    });
  };

  const walk = (node: OoxmlElement, path: string) => {
    let index = -1;
    for (const item of node.children) {
      if (!isElement(item)) continue;
      index += 1;
      const childPath = path === '' ? String(index) : `${path}.${index}`;
      if (item.kind === 'paragraph') {
        visit(`${BODY_PREFIX}0.${childPath}`);
      } else if (
        item.kind === 'document' ||
        item.kind === 'body' ||
        item.kind === 'table' ||
        item.kind === 'tableRow' ||
        item.kind === 'tableCell' ||
        item.kind === 'contentControl' ||
        item.kind === 'contentControlContent'
      ) {
        walk(item, childPath);
      }
    }
  };
  walk(root, '');

  return map;
}

function runKey(run: RunFormat): string {
  return [
    run.bold ? 'B' : '',
    run.italic ? 'I' : '',
    run.underline ? 'U' : '',
    run.strike ? 'S' : '',
    run.sizePt ?? '',
    run.font ?? '',
  ].join('|');
}

export function formatKey(format: ParagraphFormat): string {
  const runKeys = new Set(format.runs.map(runKey));
  return `${format.styleId ?? ''}::${[...runKeys].sort().join(';')}`;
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

const ASPECTS: { label: string; value: (run: RunFormat) => string }[] = [
  { label: '加粗', value: (run) => String(run.bold) },
  { label: '斜体', value: (run) => String(run.italic) },
  { label: '下划线', value: (run) => String(run.underline) },
  { label: '删除线', value: (run) => String(run.strike) },
  { label: '字号', value: (run) => String(run.sizePt ?? '') },
  { label: '字体', value: (run) => run.font ?? '' },
];

export function compareParagraphFormat(
  left: ParagraphFormat,
  right: ParagraphFormat,
): string | null {
  if (paragraphFormatsEqual(left, right)) return null;
  const aspects: string[] = [];
  if (left.styleId !== right.styleId) aspects.push('段落样式');
  for (const aspect of ASPECTS) {
    if (!setsEqual(distinct(left.runs, aspect.value), distinct(right.runs, aspect.value))) {
      aspects.push(aspect.label);
    }
  }
  return aspects.length > 0 ? aspects.join('、') : '格式';
}
