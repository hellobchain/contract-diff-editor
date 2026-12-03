import { openHeadlessDocument } from '@docx-editor.dev/core/store';
import type { OoxmlElement, OoxmlNode } from '@docx-editor.dev/core/store';
import { BODY_PREFIX, isBodyBlockId } from './body';
import type { FormatMap, ParagraphFormat, RunFormat } from './formatCompare';

export type { FormatMap, ParagraphFormat, RunFormat } from './formatCompare';

const INLINE_CONTAINERS = new Set([
  'hyperlink',
  'contentControl',
  'contentControlContent',
  'revisionContent',
  'fldSimple',
  'generic',
]);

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

function attr(node: OoxmlElement | null, localName: string): string | null {
  if (!node) return null;
  return node.attributes.find((a) => a.localName === localName)?.value ?? null;
}

function onOff(parent: OoxmlElement | null, localName: string): boolean {
  const el = child(parent, localName);
  if (!el) return false;
  const val = attr(el, 'val');
  return val !== '0' && val !== 'false' && val !== 'off';
}

function numberAttr(node: OoxmlElement | null, localName: string): number | null {
  if (!node) return null;
  const value = attr(node, localName);
  if (value === null || value === '') return null;
  const number = Number(value);
  if (!Number.isFinite(number)) return null;
  return number === 0 ? null : number;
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
    ? attr(fonts, 'ascii') ??
      attr(fonts, 'hAnsi') ??
      attr(fonts, 'eastAsia') ??
      attr(fonts, 'asciiTheme') ??
      attr(fonts, 'hAnsiTheme') ??
      attr(fonts, 'eastAsiaTheme')
    : null;
  const u = rPr ? child(rPr, 'u') : null;
  const uVal = u ? attr(u, 'val') : null;
  const color = rPr ? child(rPr, 'color') : null;
  const colorValue = color ? attr(color, 'val') ?? attr(color, 'themeColor') : null;
  const highlight = rPr ? attr(child(rPr, 'highlight'), 'val') : null;
  const vertical = rPr ? attr(child(rPr, 'vertAlign'), 'val') : null;
  return {
    bold: onOff(rPr, 'b'),
    italic: onOff(rPr, 'i'),
    underline: u !== null && uVal !== 'none' && uVal !== '0' && uVal !== 'false',
    strike: onOff(rPr, 'strike') || onOff(rPr, 'dstrike'),
    sizePt: Number.isFinite(szValue) && szValue > 0 ? szValue / 2 : null,
    font: font || null,
    color: colorValue || null,
    highlight: highlight && highlight !== 'none' ? highlight : null,
    verticalAlign: vertical && vertical !== 'baseline' ? vertical : null,
  };
}

function readParagraphDetails(pPr: OoxmlElement | null): Pick<
  ParagraphFormat,
  | 'alignment'
  | 'indentLeft'
  | 'indentRight'
  | 'firstLineIndent'
  | 'spacingBefore'
  | 'spacingAfter'
  | 'lineSpacing'
  | 'numbering'
> {
  const jc = pPr ? child(pPr, 'jc') : null;
  const jcValue = jc ? attr(jc, 'val') : null;
  const ind = pPr ? child(pPr, 'ind') : null;
  const firstLine = numberAttr(ind, 'firstLine');
  const hanging = numberAttr(ind, 'hanging');
  const spacing = pPr ? child(pPr, 'spacing') : null;
  const line = spacing ? attr(spacing, 'line') : null;
  const lineRule = spacing ? attr(spacing, 'lineRule') : null;
  const numPr = pPr ? child(pPr, 'numPr') : null;
  const numId = numPr ? attr(child(numPr, 'numId'), 'val') : null;
  const ilvl = numPr ? attr(child(numPr, 'ilvl'), 'val') : null;
  const singleLine = line === '240' && (lineRule === null || lineRule === 'auto');
  return {
    alignment: jcValue && jcValue !== 'left' ? jcValue : null,
    indentLeft: numberAttr(ind, 'left') ?? numberAttr(ind, 'start'),
    indentRight: numberAttr(ind, 'right') ?? numberAttr(ind, 'end'),
    firstLineIndent: firstLine ?? (hanging !== null ? -hanging : null),
    spacingBefore: numberAttr(spacing, 'before'),
    spacingAfter: numberAttr(spacing, 'after'),
    lineSpacing: line && !singleLine ? `${line}/${lineRule ?? 'auto'}` : null,
    numbering: numId && numId !== '0' ? `${numId}/${ilvl ?? '0'}` : null,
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
      ...readParagraphDetails(pPr),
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
