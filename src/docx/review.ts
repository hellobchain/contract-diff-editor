import { readOoxmlPackage, readZip, writeZip } from '@docx-editor.dev/core/store';
import type { OoxmlElement } from '@docx-editor.dev/core/store';

export interface ReviewMeta {
  revisions: number;
  comments: number;
}

export interface StripOutcome {
  bytes: Uint8Array;
  removed: number;
  structural: number;
  error?: string;
}

const REVISION_NAMES = new Set(['ins', 'del', 'moveFrom', 'moveTo']);
const STRUCTURAL_NAMES = new Set(['cellIns', 'cellDel', 'cellMerge']);
const STORY_PART = /^\/?word\/(document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml$/i;
const DECLARED_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function isElement(node: OoxmlElement['children'][number]): node is OoxmlElement {
  return node.kind !== 'textValue';
}

function isRevisionName(localName: string): boolean {
  return (
    REVISION_NAMES.has(localName) ||
    STRUCTURAL_NAMES.has(localName) ||
    localName.endsWith('Change')
  );
}

/**
 * Count tracked-change markers and comments straight from the OOXML package. The review
 * module of the editor is a commercial extra, so the metadata is read from bytes instead.
 */
export function inspectReview(bytes: ArrayBuffer | Uint8Array): ReviewMeta {
  let revisions = 0;
  let comments = 0;
  try {
    const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    const opened = readOoxmlPackage(data);
    if (!opened.ok) return { revisions: 0, comments: 0 };
    const seen = new Set<string>();
    const visit = (node: OoxmlElement, partName: string, isCommentsPart: boolean) => {
      for (const item of node.children) {
        if (!isElement(item)) continue;
        if (isCommentsPart && item.localName === 'comment') comments += 1;
        if (isRevisionName(item.localName)) {
          const id = item.attributes.find((attr) => attr.localName === 'id')?.value;
          const key = id ? `${partName}#${id}` : '';
          if (!key || !seen.has(key)) {
            if (key) seen.add(key);
            revisions += 1;
          }
        }
        visit(item, partName, isCommentsPart);
      }
    };
    for (const part of opened.package.parts.values()) {
      if (!part.name.startsWith('/word/')) continue;
      visit(part.root, part.name, part.name === '/word/comments.xml');
    }
  } catch {
    return { revisions: 0, comments: 0 };
  }
  return { revisions, comments };
}

/** Whether the DOCX carries tracked changes; such files skip format comparison. */
export function documentHasTrackedChanges(bytes: ArrayBuffer | Uint8Array): boolean {
  return inspectReview(bytes).revisions > 0;
}

interface StripCounters {
  removed: number;
  structural: number;
}

const CHANGE_NAMES = new Set([
  'rPrChange',
  'pPrChange',
  'sectPrChange',
  'tblPrChange',
  'trPrChange',
  'tcPrChange',
  'tblGridChange',
  'numberingChange',
]);

const RANGE_MARKERS = new Set([
  'moveFromRangeStart',
  'moveFromRangeEnd',
  'moveToRangeStart',
  'moveToRangeEnd',
]);

const MARK_CONTAINERS = new Set(['pPr', 'trPr', 'tcPr', 'tblPr']);

function isParagraphMark(marker: Element): boolean {
  const parent = marker.parentElement;
  if (!parent) return false;
  if (MARK_CONTAINERS.has(parent.localName)) return true;
  if (parent.localName !== 'rPr') return false;
  const grand = parent.parentElement;
  return Boolean(grand && MARK_CONTAINERS.has(grand.localName));
}

function isWordElement(element: Element): boolean {
  return element.namespaceURI === DECLARED_NAMESPACE || element.prefix === 'w';
}

function acceptChildren(parent: Element, counters: StripCounters): void {
  for (const child of Array.from(parent.children)) {
    if (!isWordElement(child)) {
      acceptChildren(child, counters);
      continue;
    }
    const name = child.localName;
    if (name === 'ins' || name === 'moveTo') {
      counters.removed += 1;
      if (child.childElementCount === 0 && isParagraphMark(child)) counters.structural += 1;
      const moved = Array.from(child.childNodes);
      for (const node of moved) parent.insertBefore(node, child);
      parent.removeChild(child);
      for (const node of moved) {
        if (node.nodeType === 1) acceptChildren(node as Element, counters);
      }
      continue;
    }
    if (name === 'del' || name === 'moveFrom') {
      counters.removed += 1;
      if (child.childElementCount === 0 && isParagraphMark(child)) counters.structural += 1;
      parent.removeChild(child);
      continue;
    }
    if (CHANGE_NAMES.has(name) || RANGE_MARKERS.has(name)) {
      counters.removed += 1;
      parent.removeChild(child);
      continue;
    }
    if (STRUCTURAL_NAMES.has(name)) {
      counters.removed += 1;
      counters.structural += 1;
      parent.removeChild(child);
      continue;
    }
    acceptChildren(child, counters);
  }
}

function acceptPartMarkup(xml: string): { xml: string; changed: boolean; counters: StripCounters } {
  const counters: StripCounters = { removed: 0, structural: 0 };
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length > 0 || !doc.documentElement) {
    return { xml, changed: false, counters };
  }
  acceptChildren(doc.documentElement, counters);
  if (counters.removed === 0) return { xml, changed: false, counters };
  return {
    xml: new XMLSerializer().serializeToString(doc),
    changed: true,
    counters,
  };
}

/**
 * Accept every tracked change in the exported bytes: insertions are kept, deletions are
 * dropped, property-change records are removed, and comments stay untouched. Paragraph-mark
 * and table-structure revisions are reduced to plain content and counted separately,
 * because their full accept semantics (merging paragraphs, dropping rows) are not modelled.
 */
export function stripRevisions(bytes: ArrayBuffer | Uint8Array): StripOutcome {
  const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  try {
    const archive = readZip(data);
    if (!archive.ok) {
      return { bytes: data, removed: 0, structural: 0, error: `无法解析 DOCX（${archive.reason}）` };
    }
    const entries = new Map(archive.entries);
    const encoder = new TextEncoder();
    const decoder = new TextDecoder();
    let removed = 0;
    let structural = 0;
    let changed = false;
    for (const name of archive.entries.keys()) {
      if (!STORY_PART.test(name)) continue;
      const current = entries.get(name);
      if (!current) continue;
      const result = acceptPartMarkup(decoder.decode(current));
      if (!result.changed) continue;
      removed += result.counters.removed;
      structural += result.counters.structural;
      entries.set(name, encoder.encode(result.xml));
      changed = true;
    }
    if (!changed) return { bytes: data, removed: 0, structural: 0 };
    return { bytes: writeZip(entries), removed, structural };
  } catch (error) {
    return {
      bytes: data,
      removed: 0,
      structural: 0,
      error: error instanceof Error ? error.message : String(error),
    };
  }
}
