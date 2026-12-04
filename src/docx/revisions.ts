import { diffChars, diffWordsWithSpace } from 'diff';
import { readZip, writeZip } from '@docx-editor.dev/core/store';
import type { ParagraphStep } from '../diff/pairing';

export interface GenerateRevisionsOptions {
  /** The author recorded on every generated revision. */
  author: string;
}

export interface GenerateRevisionsOutcome {
  bytes: Uint8Array;
  /** Number of revision markers generated. */
  revisions: number;
}

const STORY_PART = /^\/?word\/(document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml$/i;
const WML_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const CJK_CHAR = /[\u3400-\u9fff\uf900-\ufaff]/;

function isCjkHeavy(text: string): boolean {
  if (text.length === 0) return false;
  let cjk = 0;
  for (const ch of text) {
    if (CJK_CHAR.test(ch)) cjk++;
  }
  return cjk / text.length > 0.15;
}

interface DiffPart {
  value: string;
  added?: boolean;
  removed?: boolean;
}

/** Lightweight diff that keeps every change (no ignore-rule filtering). */
function diffText(left: string, right: string): DiffPart[] {
  return isCjkHeavy(left) || isCjkHeavy(right)
    ? diffChars(left, right)
    : diffWordsWithSpace(left, right);
}

/** Collect the plain text of a paragraph's runs (w:t / w:delText). */
function paragraphText(paragraph: Element): string {
  let text = '';
  const visit = (node: Element): void => {
    for (const child of Array.from(node.children)) {
      const name = child.localName;
      if (name === 't' || name === 'delText') {
        text += child.textContent ?? '';
      } else if (name === 'r' || name === 'hyperlink' || name === 'ins' || name === 'del') {
        visit(child);
      }
    }
  };
  visit(paragraph);
  return text;
}

/** Collect the runs of a paragraph in order, each with its text and the run element. */
interface RunSpan {
  run: Element;
  text: string;
}

function paragraphRuns(paragraph: Element): RunSpan[] {
  const runs: RunSpan[] = [];
  const visit = (node: Element): void => {
    for (const child of Array.from(node.children)) {
      const name = child.localName;
      if (name === 'r') {
        runs.push({ run: child, text: runText(child) });
      } else if (name === 'hyperlink' || name === 'ins' || name === 'del') {
        visit(child);
      }
    }
  };
  visit(paragraph);
  return runs;
}

function runText(run: Element): string {
  let text = '';
  for (const child of Array.from(run.children)) {
    if (child.localName === 't' || child.localName === 'delText') {
      text += child.textContent ?? '';
    }
  }
  return text;
}

/** Create a w:ins or w:del element wrapping a run with the given text. */
function makeRevision(
  doc: Document,
  kind: 'ins' | 'del',
  id: number,
  author: string,
  text: string,
): Element {
  const wrapper = doc.createElementNS(WML_NS, `w:${kind}`);
  wrapper.setAttributeNS(WML_NS, 'w:id', String(id));
  wrapper.setAttributeNS(WML_NS, 'w:author', author);
  wrapper.setAttributeNS(WML_NS, 'w:date', new Date().toISOString());
  const run = doc.createElementNS(WML_NS, 'w:r');
  const textEl = doc.createElementNS(WML_NS, kind === 'ins' ? 'w:t' : 'w:delText');
  textEl.textContent = text;
  run.appendChild(textEl);
  wrapper.appendChild(run);
  return wrapper;
}

/**
 * Rewrite a paragraph so its text differences against `leftText` become w:ins/w:del markers.
 * The paragraph's existing runs are replaced by a sequence of keep/insert/delete runs.
 */
function rewriteParagraph(
  paragraph: Element,
  leftText: string,
  rightText: string,
  idCounter: { value: number },
  author: string,
): number {
  const parts = diffText(leftText, rightText);
  const runs = paragraphRuns(paragraph);
  const doc = paragraph.ownerDocument;

  // Build the new children: keep existing runs where text matches, wrap changes.
  const newChildren: Element[] = [];
  let runIndex = 0;
  let runOffset = 0;
  let generated = 0;

  const consumeKeep = (text: string): void => {
    // Reuse existing runs to preserve formatting where possible.
    let remaining = text;
    while (remaining.length > 0 && runIndex < runs.length) {
      const span = runs[runIndex];
      const available = span.text.slice(runOffset);
      if (available.length === 0) {
        runIndex++;
        runOffset = 0;
        continue;
      }
      const take = Math.min(available.length, remaining.length);
      if (take === available.length && runOffset === 0) {
        newChildren.push(span.run);
        runIndex++;
        runOffset = 0;
      } else {
        // Split the run: clone it and set the kept slice.
        const clone = span.run.cloneNode(true) as Element;
        setRunText(clone, available.slice(0, take));
        newChildren.push(clone);
        runOffset += take;
      }
      remaining = remaining.slice(take);
    }
  };

  for (const part of parts) {
    if (part.added) {
      newChildren.push(makeRevision(doc, 'ins', ++idCounter.value, author, part.value));
      generated++;
    } else if (part.removed) {
      newChildren.push(makeRevision(doc, 'del', ++idCounter.value, author, part.value));
      generated++;
    } else {
      consumeKeep(part.value);
    }
  }

  // Replace the paragraph's children with the new sequence.
  while (paragraph.firstChild) paragraph.removeChild(paragraph.firstChild);
  for (const child of newChildren) paragraph.appendChild(child);
  return generated;
}

function setRunText(run: Element, text: string): void {
  for (const child of Array.from(run.children)) {
    if (child.localName === 't' || child.localName === 'delText') {
      child.textContent = text;
      return;
    }
  }
  const t = run.ownerDocument.createElementNS(WML_NS, 'w:t');
  t.textContent = text;
  run.appendChild(t);
}

/** Wrap a whole paragraph's content in a w:ins or w:del marker. */
function wrapParagraph(
  paragraph: Element,
  kind: 'ins' | 'del',
  idCounter: { value: number },
  author: string,
): number {
  const doc = paragraph.ownerDocument;
  const wrapper = doc.createElementNS(WML_NS, `w:${kind}`);
  wrapper.setAttributeNS(WML_NS, 'w:id', String(++idCounter.value));
  wrapper.setAttributeNS(WML_NS, 'w:author', author);
  wrapper.setAttributeNS(WML_NS, 'w:date', new Date().toISOString());
  const run = doc.createElementNS(WML_NS, 'w:r');
  const textEl = doc.createElementNS(WML_NS, kind === 'ins' ? 'w:t' : 'w:delText');
  textEl.textContent = paragraphText(paragraph);
  run.appendChild(textEl);
  wrapper.appendChild(run);
  paragraph.appendChild(wrapper);
  return 1;
}

/**
 * Generate w:ins/w:del revision markers by comparing the edited document against the
 * original. `steps` is the paragraph alignment between the original (left) and edited
 * (right) documents; each step's `index` locates the paragraph in its document.
 */
export function generateRevisions(
  editedBytes: ArrayBuffer | Uint8Array,
  _originalBytes: ArrayBuffer | Uint8Array,
  steps: readonly ParagraphStep[],
  options: GenerateRevisionsOptions,
): GenerateRevisionsOutcome {
  const data = editedBytes instanceof Uint8Array ? editedBytes : new Uint8Array(editedBytes);
  const archive = readZip(data);
  if (!archive.ok) {
    return { bytes: data, revisions: 0 };
  }
  const entries = new Map(archive.entries);
  const encoder = new TextEncoder();
  const decoder = new TextDecoder();
  const idCounter = { value: 0 };
  let generated = 0;

  // Group steps by story part so we can rewrite each part's XML once.
  const byPart = new Map<string, ParagraphStep[]>();
  for (const step of steps) {
    const part = partOf(step.type === 'pair' ? step.right.blockId : step.type === 'right' ? step.right.blockId : step.left.blockId);
    if (!byPart.has(part)) byPart.set(part, []);
    byPart.get(part)!.push(step);
  }

  for (const [partName, partSteps] of byPart) {
    if (!STORY_PART.test(partName)) continue;
    const current = entries.get(partName);
    if (!current) continue;
    const xml = decoder.decode(current);
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length > 0 || !doc.documentElement) continue;

    // Collect paragraphs in document order.
    const paragraphs: Element[] = [];
    const collect = (node: Element): void => {
      for (const child of Array.from(node.children)) {
        if (child.localName === 'p') {
          paragraphs.push(child);
        } else if (
          child.localName === 'body' ||
          child.localName === 'tbl' ||
          child.localName === 'tc' ||
          child.localName === 'tr' ||
          child.localName === 'sdt' ||
          child.localName === 'sdtContent'
        ) {
          collect(child);
        }
      }
    };
    collect(doc.documentElement);

    for (const step of partSteps) {
      if (step.type === 'pair') {
        const paragraph = paragraphs[step.right.index];
        if (!paragraph) continue;
        generated += rewriteParagraph(paragraph, step.left.text, step.right.text, idCounter, options.author);
      } else if (step.type === 'right') {
        const paragraph = paragraphs[step.right.index];
        if (!paragraph) continue;
        generated += wrapParagraph(paragraph, 'ins', idCounter, options.author);
      }
      // 'left' steps (deleted paragraphs) are not present in the edited document, so they
      // cannot be marked here; they are skipped.
    }

    entries.set(partName, encoder.encode(new XMLSerializer().serializeToString(doc)));
  }

  return { bytes: writeZip(entries), revisions: generated };
}

function partOf(blockId: string): string {
  const hash = blockId.indexOf('#');
  return hash < 0 ? blockId : blockId.slice(0, hash);
}