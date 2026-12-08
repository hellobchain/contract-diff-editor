import { openHeadlessDocument } from '@docx-editor.dev/core/store';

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
  // Text boxes (w:txbxContent) hold paragraphs inline in the body; footnotes/endnotes are
  // separate story parts whose root is `footnotes`/`endnotes` containing `note` nodes.
  'txbxContent',
  'footnotes',
  'endnotes',
  'note',
]);

const STORY_PART = /^\/word\/(header\d+|footer\d+|footnotes|endnotes)\.xml$/;

/** Headers before footers, then footnotes then endnotes, so stories read in document order. */
function storyOrder(partName) {
  if (partName.includes('/header')) return 0;
  if (partName.includes('/footer')) return 1;
  if (partName.includes('/footnotes')) return 2;
  return 3;
}

function isElement(node) {
  return node.kind !== 'textValue';
}

function elements(node) {
  const out = [];
  for (const item of node.children) {
    if (isElement(item)) out.push(item);
  }
  return out;
}

function collectText(node, out) {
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

function readRuns(node, parts) {
  for (const item of elements(node)) {
    if (REJECTED_REVISIONS.has(item.kind)) continue;
    if (item.kind === 'run') {
      const buffer = [];
      collectText(item, buffer);
      if (buffer.length > 0) parts.push(buffer.join(''));
    } else if (INLINE_CONTAINERS.has(item.kind)) {
      readRuns(item, parts);
    }
  }
}

function walkPart(root, partName, out) {
  const walk = (node, path) => {
    let index = -1;
    for (const item of node.children) {
      if (!isElement(item)) continue;
      index += 1;
      const childPath = path === '' ? String(index) : `${path}.${index}`;
      if (item.kind === 'paragraph') {
        const parts = [];
        readRuns(item, parts);
        out.push({ blockId: `${partName}#0.${childPath}`, text: parts.join('') });
        // Text boxes (w:txbxContent) nest paragraphs inside a run's pict; emit those inner
        // paragraphs as separate blocks so their text participates in the diff.
        walkTextBoxes(item, `${partName}#0.${childPath}`, out);
      } else if (BLOCK_CONTAINERS.has(item.kind)) {
        walk(item, childPath);
      }
    }
  };
  walk(root, '');
}

/** Emits paragraphs nested inside `w:txbxContent` text boxes as distinct blocks. */
function walkTextBoxes(node, parentBlockId, out) {
  let boxIndex = 0;
  const visit = (current) => {
    for (const item of current.children) {
      if (!isElement(item)) continue;
      // The core parses `w:txbxContent` as a `generic` node carrying its localName.
      if (item.localName === 'txbxContent') {
        let paraIndex = 0;
        for (const child of item.children) {
          if (!isElement(child)) continue;
          if (child.kind === 'paragraph') {
            const parts = [];
            readRuns(child, parts);
            out.push({
              blockId: `${parentBlockId}.txbx${boxIndex}.${paraIndex}`,
              text: parts.join(''),
            });
            paraIndex += 1;
          }
        }
        boxIndex += 1;
      } else {
        visit(item);
      }
    }
  };
  visit(node);
}

/**
 * Reads body, header and footer paragraphs straight from the package, without an editor.
 * Body paragraphs come first, then header/footer parts in name order.
 */
export function readParagraphs(bytes) {
  let opened;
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

  const paragraphs = [];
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
