import { openHeadlessDocument } from '@docx-editor.dev/core/store';
import type { OoxmlElement, OoxmlNode } from '@docx-editor.dev/core/store';

export interface DocxParagraph {
  blockId: string;
  text: string;
}

export interface ReadParagraphsResult {
  ok: boolean;
  reason?: string;
  paragraphs: DocxParagraph[];
}

/** Kept in sync with `format.ts` so block ids and text match what the editor reports. */
const INLINE_CONTAINERS = new Set([
  'hyperlink',
  'contentControl',
  'contentControlContent',
  'revisionContent',
  'fldSimple',
  'generic',
  'revisionInsert',
  'revisionMoveTo',
]);

/** Dropped so the extracted text is the final version, like the editor's `acceptedText`. */
const REJECTED_REVISIONS = new Set(['revisionDelete', 'revisionMoveFrom']);

const BLOCK_CONTAINERS = new Set([
  'document',
  'body',
  'table',
  'tableRow',
  'tableCell',
  'contentControl',
  'contentControlContent',
  'revisionInsert',
  'revisionMoveTo',
]);

const STORY_PART = /^\/word\/(header\d+|footer\d+)\.xml$/;

/** Headers before footers, so the story parts read in the same order as the document. */
function storyOrder(partName: string): number {
  return partName.includes('/header') ? 0 : 1;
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

function readRuns(node: OoxmlElement, parts: string[]): void {
  for (const item of elements(node)) {
    if (REJECTED_REVISIONS.has(item.kind)) continue;
    if (item.kind === 'run') {
      const buffer: string[] = [];
      collectText(item, buffer);
      if (buffer.length > 0) parts.push(buffer.join(''));
    } else if (INLINE_CONTAINERS.has(item.kind)) {
      readRuns(item, parts);
    }
  }
}

function walkPart(root: OoxmlElement, partName: string, out: DocxParagraph[]): void {
  const walk = (node: OoxmlElement, path: string): void => {
    let index = -1;
    for (const item of node.children) {
      if (!isElement(item)) continue;
      index += 1;
      const childPath = path === '' ? String(index) : `${path}.${index}`;
      if (item.kind === 'paragraph') {
        const parts: string[] = [];
        readRuns(item, parts);
        out.push({ blockId: `${partName}#0.${childPath}`, text: parts.join('') });
      } else if (BLOCK_CONTAINERS.has(item.kind)) {
        walk(item, childPath);
      }
    }
  };
  walk(root, '');
}

/**
 * Reads body, header and footer paragraphs straight from the package, without an editor.
 * Body paragraphs come first, then header/footer parts in name order.
 */
export function readParagraphs(bytes: ArrayBuffer | Uint8Array): ReadParagraphsResult {
  let opened: ReturnType<typeof openHeadlessDocument>;
  try {
    const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    opened = openHeadlessDocument(data);
  } catch (error) {
    return {
      ok: false,
      reason: error instanceof Error ? error.message : String(error),
      paragraphs: [],
    };
  }
  if (!opened.ok) {
    const detail = opened.detail ? `: ${opened.detail}` : '';
    return { ok: false, reason: `${opened.reason}${detail}`, paragraphs: [] };
  }

  const paragraphs: DocxParagraph[] = [];
  const pkg = opened.view.currentPackage();
  const mainPart = pkg.mainDocumentPart;
  walkPart(opened.view.part().root, mainPart, paragraphs);

  const stories = [...pkg.parts.keys()]
    .filter((name) => name !== mainPart && STORY_PART.test(name))
    .sort((a, b) => storyOrder(a) - storyOrder(b) || a.localeCompare(b));
  for (const name of stories) {
    const root = pkg.parts.get(name)?.root;
    if (root) walkPart(root, name, paragraphs);
  }

  return { ok: true, paragraphs };
}
