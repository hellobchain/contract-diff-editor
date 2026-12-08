import { readZip, writeZip } from '@docx-editor.dev/core/store';

/**
 * Comment (批注) read/write at the OOXML level.
 *
 * The editor is the free tier without the commercial review module, so the engine cannot
 * create/reply/resolve comments (`addComment` and friends are Pro-gated). We author the
 * `comments.xml` part and the `w:commentRangeStart` / `w:commentRangeEnd` / `w:commentReference`
 * markers directly in the bytes. The engine's base serializer models all of these as first-class
 * typed nodes and round-trips them on `save()`, so the injected markers survive afterwards.
 *
 * All functions take/return the DOCX package as a `Uint8Array` and are pure wrt. OOXML, so they
 * are unit-testable in node without touching an editor instance.
 */

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
const COMMENTS_PART = '/word/comments.xml';
const DOCUMENT_PART = '/word/document.xml';
const CONTENT_TYPES_PART = '/[Content_Types].xml';
const DOCUMENT_RELS_PART = '/word/_rels/document.xml.rels';

const COMMENT_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';
const COMMENTS_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';

function asBytes(bytes) {
  return bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
}

function parseXml(bytes, partName) {
  const decoder = new TextDecoder();
  const doc = new DOMParser().parseFromString(decoder.decode(bytes), 'application/xml');
  if (doc.getElementsByTagName('parsererror').length > 0 || !doc.documentElement) {
    throw new Error(`无法解析 OOXML part: ${partName}`);
  }
  return doc;
}

function serializeXml(doc) {
  return new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
}

function readPart(entries, name) {
  return entries.get(name);
}

function openPackage(bytes) {
  const data = asBytes(bytes);
  const archive = readZip(data);
  if (!archive.ok) {
    throw new Error(`无法解析 DOCX（${archive.reason}）`);
  }
  return new Map(archive.entries);
}

/** The resolvable text length under a paragraph, counting `w:t` / `w:delText` runs in order. */
function paragraphTextLength(p) {
  let length = 0;
  const visit = (node) => {
    for (const child of Array.from(node.children)) {
      if (child.nodeType === 3) continue;
      if (child.localName === 't' || child.localName === 'delText') {
        length += (child.textContent ?? '').length;
      } else if (child.localName !== 'commentRangeStart' && child.localName !== 'commentRangeEnd') {
        visit(child);
      }
    }
  };
  visit(p);
  return length;
}

/**
 * Walks a paragraph in document order, summing the visible text of every `w:t`/`w:delText`.
 * Returns the array of text runs in order with running offsets, e.g. `[{ el, from, to }]`.
 */
function textRuns(p) {
  const runs = [];
  let consumed = 0;
  const visit = (node) => {
    for (const child of Array.from(node.children)) {
      if (child.nodeType === 3) continue;
      if (child.localName === 'commentRangeStart' || child.localName === 'commentRangeEnd') {
        continue; // markers carry no visible text
      }
      if (child.localName === 't' || child.localName === 'delText') {
        const length = (child.textContent ?? '').length;
        runs.push({ el: child, from: consumed, to: consumed + length });
        consumed += length;
      } else {
        visit(child);
      }
    }
  };
  visit(p);
  return runs;
}

/**
 * Insert `marker` at character `offset` (0-based) into the paragraph. The marker is placed as a
 * sibling just before or after the `w:t` that owns the offset, keeping run ordering intact.
 * Offsets past the paragraph text clamp to the end.
 */
function insertMarkerAt(p, offset, marker) {
  const runs = textRuns(p);
  let target = null;
  let stay = false;
  for (const run of runs) {
    if (offset >= run.from && offset <= run.to) {
      target = run.el;
      stay = offset <= run.from;
      break;
    }
  }
  target = target ?? runs[runs.length - 1]?.el ?? p;
  if (target === p) {
    p.appendChild(marker);
    return;
  }
  if (stay) {
    target.parentNode.insertBefore(marker, target);
  } else {
    target.parentNode.insertBefore(marker, target.nextSibling);
  }
}

/** All `w:comment` elements across the package (from comments.xml), keyed by id. */
function readCommentEntries(entries) {
  const current = readPart(entries, COMMENTS_PART);
  if (!current) return [];
  const doc = parseXml(current, COMMENTS_PART);
  const comments = Array.from(doc.getElementsByTagNameNS(W_NS, 'comment'));
  return comments.map((el) => ({ id: el.getAttributeNS(W_NS, 'id'), el, doc }));
}

function nextCommentId(entries) {
  let max = 0;
  for (const entry of readCommentEntries(entries)) {
    const id = Number(entry.id);
    if (Number.isFinite(id) && id > max) max = id;
  }
  return max + 1;
}

/** Resolve the display text of a `w:comment` (its block story). */
function commentText(el) {
  const parts = [];
  const visit = (node) => {
    for (const child of Array.from(node.children)) {
      if (child.localName === 't') parts.push(child.textContent ?? '');
      else visit(child);
    }
  };
  visit(el);
  return parts.join('');
}

function makeCommentElement(doc, { id, author, initials, date, parentId, paraId, text }) {
  const comment = doc.createElementNS(W_NS, 'w:comment');
  comment.setAttributeNS(W_NS, 'w:id', String(id));
  comment.setAttributeNS(W_NS, 'w:author', author);
  if (initials) comment.setAttributeNS(W_NS, 'w:initials', initials);
  if (date) comment.setAttributeNS(W_NS, 'w:date', date);
  if (parentId !== undefined && parentId !== null) {
    comment.setAttributeNS(W_NS, 'w:parentId', String(parentId));
  }
  if (paraId) comment.setAttributeNS(W14_NS, 'w14:paraId', paraId);
  const p = doc.createElementNS(W_NS, 'w:p');
  const r = doc.createElementNS(W_NS, 'w:r');
  const t = doc.createElementNS(W_NS, 'w:t');
  t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
  t.textContent = text;
  r.appendChild(t);
  p.appendChild(r);
  comment.appendChild(p);
  return comment;
}

function addCommentToCommentsXml(entries, fields) {
  const current = readPart(entries, COMMENTS_PART);
  if (current) {
    const doc = parseXml(current, COMMENTS_PART);
    const root = doc.getElementsByTagNameNS(W_NS, 'comments')[0];
    const el = makeCommentElement(doc, fields);
    root.appendChild(el);
    entries.set(COMMENTS_PART, serializeXml(doc));
    return;
  }
  // No comments part yet: create it and register the content-type + document relationship.
  const doc = new DOMParser().parseFromString(
    `<w:comments xmlns:w="${W_NS}"/>`,
    'application/xml',
  );
  const root = doc.documentElement;
  root.appendChild(makeCommentElement(doc, fields));
  entries.set(COMMENTS_PART, serializeXml(doc));

  const ct = readPart(entries, CONTENT_TYPES_PART);
  if (ct) {
    const ctDoc = parseXml(ct, CONTENT_TYPES_PART);
    const types = ctDoc.getElementsByTagNameNS(
      'http://schemas.openxmlformats.org/package/2006/content-types',
      'Types',
    )[0];
    const override = ctDoc.createElementNS(
      'http://schemas.openxmlformats.org/package/2006/content-types',
      'Override',
    );
    override.setAttribute('PartName', COMMENTS_PART);
    override.setAttribute('ContentType', COMMENT_CONTENT_TYPE);
    types.appendChild(override);
    entries.set(CONTENT_TYPES_PART, serializeXml(ctDoc));
  }

  const rels = readPart(entries, DOCUMENT_RELS_PART);
  if (rels) {
    const relsDoc = parseXml(rels, DOCUMENT_RELS_PART);
    const relRoot =
      relsDoc.getElementsByTagNameNS(
        'http://schemas.openxmlformats.org/package/2006/relationships',
        'Relationships',
      )[0] ?? relsDoc.documentElement;
    // Pick the next free rId.
    let i = 1;
    const used = new Set(
      Array.from(relRoot.getElementsByTagNameNS('http://schemas.openxmlformats.org/package/2006/relationships', 'Relationship'))
        .map((el) => el.getAttribute('Id')),
    );
    while (used.has(`rId${i}`)) i += 1;
    const relId = `rId${i}`;
    const rel = relsDoc.createElementNS(
      'http://schemas.openxmlformats.org/package/2006/relationships',
      'Relationship',
    );
    rel.setAttribute('Id', relId);
    rel.setAttribute('Type', COMMENTS_REL_TYPE);
    rel.setAttribute('Target', 'comments.xml');
    relRoot.appendChild(rel);
    entries.set(DOCUMENT_RELS_PART, serializeXml(relsDoc));
  }
}

function locateParagraph(doc, paraId) {
  const paragraphs = Array.from(doc.getElementsByTagNameNS(W_NS, 'p'));
  if (paraId) {
    const match = paragraphs.find((p) => p.getAttributeNS(W14_NS, 'paraId') === paraId);
    if (match) return match;
  }
  return null;
}

function removeElement(el) {
  if (el?.parentNode) el.parentNode.removeChild(el);
}

/** @returns [{ id, author, initials, date, parentId, text, paraId }] */
export function listComments(bytes) {
  const data = asBytes(bytes);
  const archive = readZip(data);
  if (!archive.ok) return [];
  const entries = new Map(archive.entries);
  const comments = readCommentEntries(entries);
  const result = [];
  const documentDoc = (() => {
    const current = readPart(entries, DOCUMENT_PART);
    if (!current) return null;
    try {
      return parseXml(current, DOCUMENT_PART);
    } catch {
      return null;
    }
  })();
  for (const comment of comments) {
    const id = comment.id;
    // Locate an anchor: a comment anchoring a range has a `commentReference` in the body.
    let paraId = null;
    if (documentDoc) {
      const ref = Array.from(
        documentDoc.getElementsByTagNameNS(W_NS, 'commentReference'),
      ).find((el) => el.getAttributeNS(W_NS, 'id') === String(id));
      if (ref) {
        let cursor = ref.parentNode;
        while (cursor && cursor.nodeType === 1 && cursor.localName !== 'p') cursor = cursor.parentNode;
        if (cursor && cursor.localName === 'p') {
          paraId = cursor.getAttributeNS(W14_NS, 'paraId') ?? null;
        }
      }
    }
    result.push({
      id,
      author: comment.el.getAttributeNS(W_NS, 'author') ?? '',
      initials: comment.el.getAttributeNS(W_NS, 'initials') ?? '',
      date: comment.el.getAttributeNS(W_NS, 'date') ?? '',
      parentId: comment.el.getAttributeNS(W_NS, 'parentId') ?? null,
      text: commentText(comment.el),
      paraId,
    });
  }
  return result;
}

/**
 * Add a comment anchored to a text range inside one paragraph. `paraId` may be null, in which
 * case the marker is attached to the whole document (still needs a target paragraph).
 * `start`/`end` are 0-based character offsets into the paragraph's text. The range must lie
 * within a single paragraph; cross-paragraph ranges are rejected.
 */
export function addComment(bytes, fields) {
  const data = asBytes(bytes);
  const entries = openPackage(data);
  const id = nextCommentId(entries);
  const { start, end, text, author, initials, date, paraId } = fields;
  if (start === undefined || end === undefined || start < 0 || end < start) {
    throw new Error('批注范围参数非法');
  }
  if (!text) throw new Error('批注内容为空');

  addCommentToCommentsXml(entries, {
    id,
    author,
    initials,
    date,
    parentId: undefined,
    paraId: paraId ?? undefined,
    text,
  });

  const documentCurrent = readPart(entries, DOCUMENT_PART);
  const documentDoc = parseXml(documentCurrent, DOCUMENT_PART);
  const p = locateParagraph(documentDoc, paraId);
  if (!p) {
    throw new Error('未能在文档中定位批注锚定段落');
  }
  const doc = documentDoc;
  const makeRange = (name) => {
    const el = doc.createElementNS(W_NS, name);
    el.setAttributeNS(W_NS, 'id', String(id));
    return el;
  };
  const rangeStart = makeRange('w:commentRangeStart');
  const rangeEnd = makeRange('w:commentRangeEnd');
  const referenceRun = doc.createElementNS(W_NS, 'w:r');
  const reference = doc.createElementNS(W_NS, 'w:commentReference');
  reference.setAttributeNS(W_NS, 'id', String(id));
  referenceRun.appendChild(reference);

  const endOffset = Math.min(end, paragraphTextLength(p));
  insertMarkerAt(p, start, rangeStart);
  insertMarkerAt(p, endOffset, rangeEnd);
  p.appendChild(referenceRun);

  entries.set(DOCUMENT_PART, serializeXml(doc));
  return writeZip(entries);
}

/** Add a reply comment (no range markers, `w:parentId` set). */
export function replyComment(bytes, fields) {
  const data = asBytes(bytes);
  const entries = openPackage(data);
  const id = nextCommentId(entries);
  const { parentId, text, author, initials, date } = fields;
  if (parentId === undefined || parentId === null) throw new Error('缺少被回复批注 id');
  if (!text) throw new Error('批注内容为空');
  addCommentToCommentsXml(entries, {
    id,
    author,
    initials,
    date,
    parentId,
    paraId: undefined,
    text,
  });
  return writeZip(entries);
}

/** Delete a comment and its replies (remove the `w:comment` entries and their markers). */
export function deleteComment(bytes, commentId) {
  const data = asBytes(bytes);
  const entries = openPackage(data);
  const commentIs = (id) => String(id) === String(commentId);
  // Remove the comment + any replies (parent chain) from comments.xml.
  const comments = readCommentEntries(entries);
  const ids = new Set();
  const removed = new Set();
  for (const entry of comments) {
    if (commentIs(entry.id)) {
      ids.add(entry.id);
      removed.add(entry.id);
    }
  }
  // Replies whose parent chain reaches a removed comment.
  let changed = true;
  while (changed) {
    changed = false;
    for (const entry of comments) {
      if (removed.has(entry.id)) continue;
      const pid = entry.el.getAttributeNS(W_NS, 'parentId');
      if (pid !== null && removed.has(pid)) {
        removed.add(entry.id);
        changed = true;
      }
    }
  }
  if (removed.size > 0) {
    const target = comments[0]?.doc;
    const root = target?.getElementsByTagNameNS(W_NS, 'comments')[0];
    if (root) {
      const allComments = Array.from(root.getElementsByTagNameNS(W_NS, 'comment'));
      for (const el of allComments) {
        if (removed.has(el.getAttributeNS(W_NS, 'id'))) removeElement(el);
      }
      entries.set(COMMENTS_PART, serializeXml(target));
    }
  }
  // Remove markers/references in document.xml for the removed ids.
  const documentCurrent = readPart(entries, DOCUMENT_PART);
  if (documentCurrent) {
    const documentDoc = parseXml(documentCurrent, DOCUMENT_PART);
    const names = [
      'commentRangeStart',
      'commentRangeEnd',
      'commentReference',
      'comment',
    ];
    let dirty = false;
    for (const name of names) {
      const els = Array.from(documentDoc.getElementsByTagNameNS(W_NS, name));
      for (const el of els) {
        if (removed.has(el.getAttributeNS(W_NS, 'id'))) {
          removeElement(el);
          dirty = true;
        }
      }
    }
    if (dirty) entries.set(DOCUMENT_PART, serializeXml(documentDoc));
  }
  return writeZip(entries);
}

/**
 * Mark-a-comment-as-resolved is stored app-side (there is no standard resolved flag in the
 * OOXML comment model), so this is a no-op at the bytes level. Kept for API symmetry.
 */
export function resolveComment(bytes) {
  return bytes;
}