import { acceptAllChunks, acceptChunkRight } from '../diff/accept.js';
import { computeScopedDiff, alignParagraphs, toParaInfos } from '../diff/engine.js';
import { findChunkIndexByBlockId } from '../diff/locate.js';
import { buildDiffReport, diffReportFileName } from '../diff/report.js';
import { computeSimilarity } from '../diff/similarity.js';
import { isComparableBlockId } from '../docx/body.js';
import { buildParaIdMap } from '../docx/paraIds.js';
import { msg } from '../i18nMessage.js';
import { blankDocumentBytes } from '@docx-editor.dev/core';
import { createApiClients } from './apiClients.js';
import { buildFormatCommand } from './formatCommands.js';
import { activeChunk, activeIndex, anchorBlockId, chunkStoryOf, snippet } from './derive.js';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

function download(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  link.click();
  // Revoke on the next macrotask instead of synchronously: some browsers (Firefox) resolve the
  // download from the same blob after click(), and an immediate revoke can abort the save.
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function createActions(ctx, sync) {
  const { state, runtime, hooks, notify } = ctx;
  // Capabilities come from the host via `ctx.capabilities`, but actions may also be created
  // directly (e.g. in tests) without them. Default every flag to enabled so an absent
  // `capabilities` keeps the existing behavior exactly.
  const caps = ctx.capabilities ?? {};
  const capabilities = {
    editable: caps.editable !== false,
    saving: caps.saving !== false,
    resolve: caps.resolve !== false,
    recompute: caps.recompute !== false,
  };
  const t = ctx.i18n.t;
  const { record: recordApi, doc: docApi, diff: diffApi } = createApiClients(ctx.apiConfig);
  let highlightToken = 0;

  /** Repaints the diff highlights; the module is loaded lazily to keep it out of the entry chunk. */
  const applyHighlights = () => {
    const left = state.leftEditor;
    const right = state.rightEditor;
    if (!left || !right) return;
    const token = ++highlightToken;
    void import('../diff/highlight')
      .then(({ applyDiffHighlights, clearDiffHighlights }) => {
        if (token !== highlightToken) return;
        try {
          if (!state.diff) {
            clearDiffHighlights(left);
            clearDiffHighlights(right);
          } else {
            applyDiffHighlights(left, right, state.diff, state.activeId);
          }
        } catch (error) {
          state.statusMessage = { text: error instanceof Error ? error.message : String(error) };
          notify();
        }
      })
      .catch(() => {
        // Highlighting is best-effort; a failed chunk load leaves the panes usable.
      });
  };

  /**
   * Post-diff housekeeping shared by the local and remote paths: index the editor paragraphs,
   * filter kept-left to surviving chunks, pick an active chunk, repaint highlights and notify.
   * `result` comes from `computeScopedDiff` (local) or the remote /diff endpoint (remote).
   */
  const settleDiff = (result, announceEmpty, leftParas, rightParas) => {
    state.paragraphCounts.left = leftParas.length;
    state.paragraphCounts.right = rightParas.length;
    runtime.paraIdMaps.left = buildParaIdMap(state.leftEditor, leftParas);
    runtime.paraIdMaps.right = buildParaIdMap(state.rightEditor, rightParas);

    state.diff = result;
    state.similarity = computeSimilarity(result.chunks, leftParas, rightParas);

    const alive = new Set(result.chunks.map((chunk) => chunk.id));
    const nextKept = new Set([...state.keptLeft].filter((id) => alive.has(id)));
    if (nextKept.size !== state.keptLeft.size) state.keptLeft = nextKept;

    const currentId = state.activeId;
    if (!currentId || !result.chunks.some((chunk) => chunk.id === currentId)) {
      const nextChunk = result.chunks.find((chunk) => !state.keptLeft.has(chunk.id));
      state.activeId = nextChunk?.id ?? result.chunks[0]?.id ?? null;
    }

    if (
      announceEmpty &&
      result.chunks.length === 0 &&
      leftParas.length > 0 &&
      rightParas.length > 0
    ) {
      state.statusMessage = msg('msg.noDiff');
    }

    applyHighlights();
    notify();
    hooks.onDiffComputed?.();
  };

  const readComparableParagraphs = () => {
    const includeStory = state.includeHeadersFooters;
    const leftParas = toParaInfos(
      (state.leftEditor?.getParagraphs() ?? []).filter((para) =>
        isComparableBlockId(para.blockId, includeStory),
      ),
    );
    const rightParas = toParaInfos(
      (state.rightEditor?.getParagraphs() ?? []).filter((para) =>
        isComparableBlockId(para.blockId, includeStory),
      ),
    );
    return { leftParas, rightParas, includeStory };
  };

  const recompute = (announceEmpty = true) => {
    // Single-document editing never diffs: clear any stale diff and paint highlights away,
    // leaving the sole editor fully editable. Nothing is compared or written back.
    if (state.mode === 'edit') {
      state.diff = null;
      state.similarity = null;
      runtime.paraIdMaps.left = new Map();
      runtime.paraIdMaps.right = new Map();
      applyHighlights();
      notify();
      hooks.onDiffComputed?.();
      return;
    }

    const left = state.leftEditor;
    const right = state.rightEditor;
    if (!left || !right) {
      state.diff = null;
      state.similarity = null;
      runtime.paraIdMaps.left = new Map();
      runtime.paraIdMaps.right = new Map();
      applyHighlights();
      notify();
      hooks.onDiffComputed?.();
      return;
    }

    if (state.diffMode === 'remote') {
      // Remote compare: export the editors' current bytes, ask the backend, then settle when it
      // answers. A monotonically increasing token keeps a slow old response from clobbering a
      // newer open/rule state. While waiting, the diff stays null (or stale) until it lands, but
      // each new recompute bumps the token so only the latest answer is applied.
      const token = ++runtime.diffToken;
      const { leftParas, rightParas, includeStory } = readComparableParagraphs();
      Promise.all([left.save(), right.save()])
        .then(([leftBytes, rightBytes]) => {
          if (token !== runtime.diffToken) return;
          return diffApi.compare(leftBytes, rightBytes, {
            leftName: state.leftName,
            rightName: state.rightName,
            rules: { ...state.rules },
            includeHeadersFooters: includeStory,
          });
        })
        .then((result) => {
          if (!result || token !== runtime.diffToken) return; // superseded by a newer recompute
          settleDiff(result, announceEmpty, leftParas, rightParas);
        })
        .catch((error) => {
          if (token !== runtime.diffToken) return;
          state.diff = null;
          state.similarity = null;
          state.statusMessage = msg('msg.diffRemoteFailed', {
            error: error instanceof Error ? error.message : String(error),
          });
          applyHighlights();
          notify();
          hooks.onDiffComputed?.();
        });
      return;
    }

    const { leftParas, rightParas, includeStory } = readComparableParagraphs();
    const result = computeScopedDiff(
      leftParas,
      rightParas,
      state.rules,
      runtime.formatMaps.left && runtime.formatMaps.right
        ? { left: runtime.formatMaps.left, right: runtime.formatMaps.right }
        : undefined,
      includeStory,
    );
    settleDiff(result, announceEmpty, leftParas, rightParas);
  };

  const scheduleRecompute = () => {
    if (runtime.debounceTimer) window.clearTimeout(runtime.debounceTimer);
    runtime.debounceTimer = window.setTimeout(() => {
      runtime.debounceTimer = 0;
      recompute(false);
    }, 350);
  };

  const scrollToBlock = (side, blockId) => {
    if (!blockId) return;
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    if (!editor) return;
    const paraId = runtime.paraIdMaps[side].get(blockId) ?? null;
    if (paraId) {
      editor.scrollToAnchor({ paraId }, { block: 'start', behavior: 'smooth' });
    } else {
      editor.scrollToBlock(blockId, { block: 'start', behavior: 'smooth' });
    }
  };

  const goTo = (index, origin = null) => {
    const result = state.diff;
    if (!result || result.chunks.length === 0) return;
    const count = result.chunks.length;
    const target = ((index % count) + count) % count;
    const chunks = result.chunks;
    state.activeId = chunks[target].id;
    state.cardOpen = true;
    runtime.syncHandle?.disable();
    if (origin !== 'left') scrollToBlock('left', anchorBlockId(chunks, target, 'left'));
    if (origin !== 'right') scrollToBlock('right', anchorBlockId(chunks, target, 'right'));
    applyHighlights();
    notify();
    window.setTimeout(() => {
      runtime.syncHandle?.enable();
      hooks.scheduleCards();
    }, 500);
  };

  const step = (direction) => {
    const result = state.diff;
    if (!result || result.chunks.length === 0) return;
    const current = activeIndex(state);
    const start = current >= 0 ? current : direction > 0 ? -1 : result.chunks.length;
    for (let offset = 1; offset <= result.chunks.length; offset += 1) {
      const index =
        (((start + direction * offset) % result.chunks.length) + result.chunks.length) %
        result.chunks.length;
      if (!state.keptLeft.has(result.chunks[index].id)) {
        goTo(index);
        return;
      }
    }
  };

  /**
   * Structural accepts invalidate the left format index (blockId paths shift). Saving and
   * re-parsing rebuilds it; revisions are stripped first because their wrappers move the
   * OOXML structure paths that format blockIds are derived from.
   */
  const rebuildLeftFormats = async (left) => {
    try {
      const saved = await left.save();
      if (state.leftEditor !== left) return;
      const { stripRevisions } = await import('../docx/review');
      const cleaned = stripRevisions(saved);
      if (state.leftEditor !== left) return;
      const { readParagraphFormats } = await import('../docx/format');
      runtime.formatMaps.left = readParagraphFormats(cleaned.bytes);
    } catch {
      if (state.leftEditor === left) runtime.formatMaps.left = null;
    }
  };

  const handleAcceptRight = async () => {
    if (!capabilities.resolve) return;
    const left = state.leftEditor;
    const result = state.diff;
    const chunk = activeChunk(state);
    const index = activeIndex(state);
    if (!left || !result || !chunk || index < 0) return;
    if (chunk.formatChanged && chunk.edits.length === 0) {
      state.statusMessage = msg('msg.formatOnly');
      notify();
      return;
    }
    const story = chunkStoryOf(chunk);
    if (story === 'header' || story === 'footer') {
      state.statusMessage = msg('msg.storyManual', {
        scope: msg(story === 'header' ? 'scope.header' : 'scope.footer'),
      });
      notify();
      return;
    }

    state.busy = true;
    notify();
    try {
      const hadFormats = runtime.formatMaps.left !== null;
      const outcome = await acceptChunkRight(
        left,
        chunk,
        result.chunks,
        index,
        runtime.paraIdMaps.left,
      );
      state.statusMessage = outcome.ok
        ? { text: outcome.message }
        : msg('msg.acceptFailed', { error: outcome.message });
      if (outcome.ok) {
        if (chunk.kind !== 'modified') {
          runtime.formatMaps.left = null;
          if (hadFormats) await rebuildLeftFormats(left);
        }
        if (state.keptLeft.has(chunk.id)) {
          const next = new Set(state.keptLeft);
          next.delete(chunk.id);
          state.keptLeft = next;
        }
        recompute(false);
      }
    } catch (error) {
      state.statusMessage = msg('msg.acceptFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
    } finally {
      state.busy = false;
      notify();
    }
  };

  const handleKeepLeft = () => {
    if (!capabilities.resolve) return;
    const chunk = activeChunk(state);
    if (!chunk) return;
    const next = new Set(state.keptLeft);
    next.add(chunk.id);
    state.keptLeft = next;
    state.statusMessage = msg('msg.kept', {
      snippet: snippet(chunk.left?.text ?? chunk.right?.text, t),
    });
    step(1);
    notify();
  };

  const handleAcceptAll = async () => {
    if (!capabilities.resolve) return;
    const left = state.leftEditor;
    const result = state.diff;
    if (!left || !result || result.chunks.length === 0) return;
    const bodyChunks = result.chunks.filter((chunk) => chunkStoryOf(chunk) === 'body');
    const pendingStory = result.chunks.filter(
      (chunk) => chunkStoryOf(chunk) !== 'body' && !state.keptLeft.has(chunk.id),
    ).length;
    if (bodyChunks.length === 0) {
      state.statusMessage =
        pendingStory > 0
          ? msg('accept.batch.storyOnly', { count: pendingStory })
          : msg('accept.batch.none');
      notify();
      return;
    }

    state.busy = true;
    notify();
    try {
      const hadFormats = runtime.formatMaps.left !== null;
      const outcome = await acceptAllChunks(
        left,
        bodyChunks,
        runtime.paraIdMaps.left,
        state.keptLeft,
      );
      if (outcome.inserted > 0 || outcome.deleted > 0) {
        runtime.formatMaps.left = null;
        if (hadFormats) await rebuildLeftFormats(left);
      }
      if (outcome.changed) recompute(false);
      state.statusMessage =
        pendingStory > 0
          ? {
              text: `${outcome.message} ${t('accept.batch.skippedStory', { count: pendingStory })}`,
            }
          : { text: outcome.message };
    } catch (error) {
      state.statusMessage = msg('msg.batchFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
    } finally {
      state.busy = false;
      notify();
    }
  };

  const handleKeepAll = () => {
    if (!capabilities.resolve) return;
    const result = state.diff;
    if (!result || result.chunks.length === 0) return;
    state.keptLeft = new Set(result.chunks.map((chunk) => chunk.id));
    state.statusMessage = msg('msg.keptAll', { count: result.chunks.length });
    notify();
  };

  const AUTOSAVE_DELAY = 2000;

  /**
   * Persists a side's bytes back into the record this view opened. There is no shared side-store:
   * when the view has no recordId (a backend-less embed), persistence is a no-op — edits stay in
   * memory only, never written to any shared location, so separate sessions never collide.
   * Throws on failure so callers can surface it (only when a record is present).
   */
  const saveSide = (side, doc) => {
    if (!state.recordId) return Promise.resolve();
    // A host `options.onSaveSide` replaces the default record-store write-back; otherwise we
    // persist to the record via the record client (the historical behavior). In edit mode the
    // optimistic-lock base (`baseBytes[side]`) is supplied as the `expect` guard so concurrent
    // edits to the same document surface a conflict instead of being silently overwritten.
    const expect = state.mode === 'edit' ? state.baseBytes[side] : undefined;
    const persist =
      hooks.saveSide ??
      ((id, s, d, meta) => recordApi.save(id, s, d, meta, expect));
    return persist(state.recordId, side, doc, {
      similarity: state.similarity,
      stats: state.diff?.stats,
    });
  };

  /**
   * Persists a side's current editor bytes to the server store and refreshes the in-memory
   * bytes. Revisions are kept as-is (no strip), and the original baseline is left untouched.
   * Returns false when there is no editor or file name to save.
   */
  const persistSide = async (side) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    const name = side === 'left' ? state.leftName : state.rightName;
    if (!capabilities.saving || !editor || !name) return false;
    const saved = await editor.save();
    const bytes = saved;
    if (side === 'left') state.leftBytes = bytes;
    else state.rightBytes = bytes;
    await saveSide(side, { name, bytes, originalBytes: state.originalBytes[side] ?? bytes });
    // A successful save leaves the server equal to what we just wrote, so it becomes the new
    // optimistic-lock base for the next save.
    if (state.mode === 'edit') state.baseBytes[side] = bytes;
    // Clear dirty only after the store write-back has succeeded, so a failed save leaves the
    // manual-save button enabled and lets the user retry.
    state.dirty[side] = false;
    return true;
  };

  const handleSave = async (side) => {
    if (!capabilities.saving || state.busy) return;
    state.busy = true;
    notify();
    try {
      const saved = await persistSide(side);
      if (saved) {
        state.statusMessage = msg('msg.saved', {
          side: msg(side === 'left' ? 'msg.side.left' : 'msg.side.right'),
        });
      }
    } catch (error) {
      if (error && error.isConflict) {
        // The server has a newer copy of this document than the base we loaded and edited.
        // Surface a conflict so the user can reconcile "my edits" against "the server copy".
        void handleConflict(side, error.latestBytes);
      } else {
        state.statusMessage = msg('msg.saveFailed', {
          error: error instanceof Error ? error.message : String(error),
        });
      }
    } finally {
      state.busy = false;
      notify();
    }
  };

  /** Current editor bytes for a side; null when no editor / name is available. */
  const currentBytes = async (side) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    const name = side === 'left' ? state.leftName : state.rightName;
    if (!editor || !name) return null;
    return { bytes: await editor.save(), name };
  };

  /**
   * Reconciles an optimistic-lock conflict. `latestBytes` is the server's current copy; we
   * diff "my current edits" against it with the built-in engine and emit a `conflict` event
   * carrying a compact summary so the host can render a resolution dialog.
   */
  const handleConflict = async (side, latestBytes) => {
    const mine = await currentBytes(side);
    if (!mine?.bytes) return;
    let summary;
    try {
      const [mineParas, theirParas] = await Promise.all([
        import('../docx/paragraphs').then(({ readParagraphs }) => readParagraphs(mine.bytes)),
        import('../docx/paragraphs').then(({ readParagraphs }) => readParagraphs(latestBytes)),
      ]);
      const leftParas = toParaInfos(
        (mineParas.paragraphs ?? []).filter((p) => isComparableBlockId(p.blockId, false)),
      );
      const rightParas = toParaInfos(
        (theirParas.paragraphs ?? []).filter((p) => isComparableBlockId(p.blockId, false)),
      );
      const diff = computeScopedDiff(leftParas, rightParas, state.rules, undefined, false);
      summary = {
        stats: diff.stats,
        chunks: diff.chunks.map((chunk) => ({
          kind: chunk.kind,
          left: chunk.left?.text ?? null,
          right: chunk.right?.text ?? null,
        })),
      };
    } catch {
      summary = null;
    }
    ctx.emit?.emit('conflict', {
      side,
      mine,
      latestBytes,
      summary,
    });
  };

  /** Result of an optimistic-lock conflict resolution; consumed by the host dialog. */
  const resolveConflict = async (side, action, latestBytes) => {
    if (action === 'adopt') {
      // Discard local edits and take the server copy as the current document.
      const name = side === 'left' ? state.leftName : state.rightName;
      if (!name) return;
      state.busy = true;
      notify();
      try {
        await hooks.loadDocument(side, latestBytes);
        if (side === 'left') state.leftBytes = latestBytes;
        else state.rightBytes = latestBytes;
        state.baseBytes[side] = latestBytes;
        state.originalBytes[side] = latestBytes;
        const bytes = latestBytes;
        await saveSide(side, {
          name,
          bytes,
          originalBytes: state.originalBytes[side] ?? bytes,
        });
        state.dirty[side] = false;
        state.statusMessage = msg('msg.conflictAdopted');
      } catch (error) {
        state.statusMessage = msg('msg.saveFailed', {
          error: error instanceof Error ? error.message : String(error),
        });
      } finally {
        state.busy = false;
        notify();
      }
      return;
    }
    if (action === 'baseline') {
      // Keep local edits, but record the server copy as the new base so the next save
      // compares against it (and any subsequent conflict is still surfaced).
      state.baseBytes[side] = latestBytes;
      state.statusMessage = msg('msg.conflictBaseline');
      notify();
      return;
    }
    if (action === 'keep') {
      // Force-overwrite the server with local edits by clearing the optimistic-lock base.
      state.baseBytes[side] = null;
      state.statusMessage = msg('msg.conflictKeep');
      notify();
      return;
    }
  };

  const markDirty = (side) => {
    if (state.dirty[side]) return;
    state.dirty[side] = true;
    notify();
  };

  /** Lazily resolve the OOXML comment helpers (kept out of the entry chunk). */
  const loadCommentsModule = () => import('../docx/comments');
  let commentsModulePromise = null;
  const commentsModule = async () =>
    commentsModulePromise ?? (commentsModulePromise = loadCommentsModule());

  /**
   * Re-read the comment list for a side from `bytes` and reconcile the app-side resolved set
   * (dropping ids that no longer exist). Best-effort: failures leave the previous list intact.
   */
  const refreshComments = async (side, bytes) => {
    try {
      const { listComments } = await commentsModule();
      const next = listComments(bytes);
      state.comments[side] = next;
      const ids = new Set(next.map((c) => String(c.id)));
      state.commentResolved[side] = new Set(
        [...state.commentResolved[side]].filter((id) => ids.has(String(id))),
      );
    } catch {
      // A malformed package should not tear down the UI; keep the prior list.
    }
  };

  /** After a byte-level comment mutation: re-mount the editor, refresh state, persist. */
  const applyCommentMutation = async (side, mutation) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    const name = side === 'left' ? state.leftName : state.rightName;
    if (!editor) {
      state.statusMessage = msg(side === 'left' ? 'msg.needLeft' : 'msg.needRight');
      notify();
      return false;
    }
    state.busy = true;
    notify();
    try {
      const current = await editor.save();
      const next = await mutation(current);
      if (!next) return false;
      await hooks.loadDocument(side, next);
      if (side === 'left') state.leftBytes = next;
      else state.rightBytes = next;
      await refreshComments(side, next);
      const { inspectReview } = await import('../docx/review');
      state.reviewMeta[side] = inspectReview(next);
      if (name) await saveSide(side, { name, bytes: next, originalBytes: state.originalBytes[side] ?? next });
      state.dirty[side] = false;
      return true;
    } catch (error) {
      state.statusMessage = msg('msg.commentFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
      return false;
    } finally {
      state.busy = false;
      notify();
    }
  };

  /** Add a comment anchored to the current selection (single paragraph). */
  const addComment = async (side, text) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    if (!editor) return;
    const sel = editor.getSelectionRange?.();
    if (!sel?.anchor?.blockId || !sel?.head?.blockId) {
      state.statusMessage = msg('cm.needSelection');
      notify();
      return;
    }
    if (sel.anchor.blockId !== sel.head.blockId) {
      state.statusMessage = msg('cm.needSinglePara');
      notify();
      return;
    }
    const paraId = runtime.paraIdMaps[side].get(sel.anchor.blockId);
    const author = t('pane.author');
    const initials = author.slice(0, 1).toUpperCase() || 'T';
    const date = new Date().toISOString();
    await applyCommentMutation(side, async (bytes) => {
      const { addComment: ooxmlAdd } = await commentsModule();
      return ooxmlAdd(bytes, {
        paraId,
        start: Math.min(sel.anchor.offset ?? 0, sel.head.offset ?? 0),
        end: Math.max(sel.anchor.offset ?? 0, sel.head.offset ?? 0),
        text,
        author,
        initials,
        date,
      });
    });
  };

  const replyComment = (side, commentId, text) =>
    applyCommentMutation(side, async (bytes) => {
      const { replyComment: ooxmlReply } = await commentsModule();
      return ooxmlReply(bytes, {
        parentId: commentId,
        text,
        author: t('pane.author'),
        initials: t('pane.author').slice(0, 1).toUpperCase() || 'T',
        date: new Date().toISOString(),
      });
    });

  const deleteComment = (side, commentId) =>
    applyCommentMutation(side, async (bytes) => {
      const { deleteComment: ooxmlDelete } = await commentsModule();
      return ooxmlDelete(bytes, commentId);
    });

  /** Resolution is an app-side toggle (no OOXML representation). */
  const toggleResolveComment = (side, commentId) => {
    const resolved = state.commentResolved[side];
    const key = String(commentId);
    if (resolved.has(key)) resolved.delete(key);
    else resolved.add(key);
    notify();
  };

  /** Scroll the pane to a comment's anchor paragraph. */
  const locateComment = (side, commentId) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    const comment = state.comments[side]?.find((c) => String(c.id) === String(commentId));
    if (!editor || !comment?.paraId) return;
    editor.scrollToAnchor({ paraId: comment.paraId }, { block: 'start', behavior: 'smooth' });
  };

  /** Debounced per-side autosave; failures are silent so typing is never interrupted. */
  const scheduleAutosave = (side) => {
    if (!state.autosaveEnabled[side]) return;
    if (runtime.autosaveTimers[side]) window.clearTimeout(runtime.autosaveTimers[side]);
    runtime.autosaveTimers[side] = window.setTimeout(() => {
      runtime.autosaveTimers[side] = 0;
      void persistSide(side).catch((error) => {
        if (state.mode === 'edit' && error && error.isConflict) {
          // A concurrent edit landed while we were typing; ask the user to reconcile instead of
          // silently dropping their changes.
          void handleConflict(side, error.latestBytes);
        }
        // Best-effort; the dirty flag stays set so a manual save can retry.
      });
    }, AUTOSAVE_DELAY);
  };

  const openFile = async (side, file) => {
    if (!file) return;
    const lower = file.name.toLowerCase();
    const isDocx = lower.endsWith('.docx');
    const isDoc = lower.endsWith('.doc');
    if (!isDocx && !isDoc) {
      state.statusMessage = msg('msg.onlyDocx');
      notify();
      return;
    }
    try {
      let bytes = await file.arrayBuffer();
      // A legacy .doc must be converted to .docx on the server before the editor can
      // open it. The converted bytes then flow through the normal .docx path.
      if (isDoc) {
        try {
          bytes = await docApi.convert(file);
        } catch (error) {
          state.statusMessage = msg('msg.convertFailed', {
            error: error instanceof Error ? error.message : String(error),
          });
          notify();
          return;
        }
      }
      const displayName = isDoc ? file.name.replace(/\.doc$/i, '.docx') : file.name;
      await loadRecordBytes(side, bytes, displayName);
      void saveSide(side, { name: displayName, bytes, originalBytes: bytes });
    } catch (error) {
      state.statusMessage = msg('msg.readFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
      notify();
    }
  };

  /**
   * Creates a fresh blank document and mounts it in the (single) editing pane. Only meaningful
   * in `mode:'edit'`; the blank bytes come from the engine's Word template, so an untouched
   * document loads the built-in style gallery and default Normal formatting.
   */
  const newDocument = async (name = '新建文档.docx') => {
    if (state.mode !== 'edit') return;
    try {
      const bytes = blankDocumentBytes();
      await loadRecordBytes('left', bytes, name);
      ctx.state.dirty.left = false;
      ctx.state.statusMessage = msg('msg.loaded', {
        side: msg('msg.side.left'),
        name,
        note: '',
      });
      notify();
    } catch (error) {
      state.statusMessage = msg('msg.readFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
      notify();
    }
  };

  /**
   * Parses document bytes, writes them into state and mounts them into a pane. Shared by
   * the file-open flow and the compare page (which loads bytes from a stored record).
   */
  const loadRecordBytes = async (side, bytes, name) => {
    // Guard against a newer open of the same side clobbering this one: bump the per-side token
    // and, once the async imports resolve, bail if a newer open has already started.
    const token = ++runtime.loadToken[side];
    const [{ inspectReview }, { readParagraphFormats }] = await Promise.all([
      import('../docx/review'),
      import('../docx/format'),
    ]);
    if (token !== runtime.loadToken[side]) return;
    const meta = inspectReview(bytes);
    const hasRevisions = meta.revisions > 0;
    const formats = hasRevisions ? null : readParagraphFormats(bytes);
    void refreshComments(side, bytes);
    if (side === 'left') {
      state.leftBytes = bytes;
      state.originalBytes.left = bytes;
      state.leftName = name;
      state.leftReady = false;
      runtime.formatMaps.left = formats;
      state.reviewMeta.left = meta;
    } else {
      state.rightBytes = bytes;
      state.originalBytes.right = bytes;
      state.rightName = name;
      state.rightReady = false;
      runtime.formatMaps.right = formats;
      state.reviewMeta.right = meta;
    }
    state.diff = null;
    state.activeId = null;
    state.cardOpen = false;
    state.dirty[side] = false;
    state.keptLeft = new Set();
    state.statusMessage = msg('msg.loaded', {
      side: msg(side === 'left' ? 'msg.side.left' : 'msg.side.right'),
      name,
      note: hasRevisions ? msg('msg.revisionNote') : '',
    });
    notify();
    await hooks.loadDocument(side, bytes);
  };

  const handleExport = async (side, options) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    const name = side === 'left' ? state.leftName : state.rightName;
    if (!editor) {
      state.statusMessage = msg(side === 'left' ? 'msg.needLeft' : 'msg.needRight');
      notify();
      return;
    }
    const keepRevisions = options?.keepRevisions ?? false;
    const generateRevisions = options?.generateRevisions ?? false;
    state.busy = true;
    notify();
    try {
      const saved = await editor.save();
      const { inspectReview, stripRevisions } = await import('../docx/review');
      let bytes;
      let generated = 0;
      if (generateRevisions) {
        const originalBytes = state.originalBytes[side];
        if (!originalBytes) {
          state.statusMessage = msg('msg.exportFailed', { error: '缺少原始文档' });
          notify();
          return;
        }
        const [{ readParagraphs }, { generateRevisions: gen }] = await Promise.all([
          import('../docx/paragraphs'),
          import('../docx/revisions'),
        ]);
        // `toParaInfos` and `alignParagraphs` are statically imported with the local diff engine
        // (top of file), so re-importing their source modules here would duplicate the binding
        // and void the dynamic-chunk intent - reuse the module-level references instead.
        const leftParas = toParaInfos(readParagraphs(originalBytes).paragraphs);
        const rightParas = toParaInfos(editor.getParagraphs());
        const steps = alignParagraphs(leftParas, rightParas, state.rules);
        const outcome = gen(saved, originalBytes, steps, { author: t('pane.author') });
        bytes = new Uint8Array(outcome.bytes);
        generated = outcome.revisions;
      } else {
        const cleaned = keepRevisions ? null : stripRevisions(saved);
        bytes = new Uint8Array(cleaned ? cleaned.bytes : saved);
      }
      download(
        new Blob([bytes.buffer], { type: DOCX_MIME }),
        name
          ? `${name.replace(/\.docx$/i, '')}-${t(generateRevisions || keepRevisions ? 'export.suffixRev' : 'export.suffix')}.docx`
          : `${t('export.defaultName')}.docx`,
      );
      const meta = inspectReview(bytes);
      state.reviewMeta[side] = meta;
      const notes = [];
      if (generateRevisions) {
        notes.push(
          generated > 0
            ? t('note.revisionsGenerated', { count: generated })
            : t('note.noRevisions'),
        );
      } else if (keepRevisions) {
        notes.push(
          meta.revisions > 0
            ? t('note.revisionsKept', { count: meta.revisions })
            : t('note.noRevisions'),
        );
      } else {
        const cleaned = stripRevisions(saved);
        notes.push(
          cleaned.removed > 0
            ? t('note.revisionsAccepted', { count: cleaned.removed })
            : t('note.noRevisions'),
        );
        if (cleaned.structural > 0) {
          notes.push(t('note.structural', { count: cleaned.structural }));
        }
        if (cleaned.error) notes.push(t('note.cleanFailed', { error: cleaned.error }));
      }
      if (meta.revisions > 0 && !keepRevisions && !generateRevisions) {
        notes.push(t('note.remaining', { count: meta.revisions }));
      }
      if (meta.comments > 0) notes.push(t('note.comments', { count: meta.comments }));
      state.statusMessage = {
        text: t('msg.exported', {
          side: t(side === 'left' ? 'msg.side.left' : 'msg.side.right'),
          notes: notes.join(t('note.sep')),
        }),
      };
    } catch (error) {
      state.statusMessage = msg('msg.exportFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
    } finally {
      state.busy = false;
      notify();
    }
  };

  const handleExportText = async (side) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    const name = side === 'left' ? state.leftName : state.rightName;
    if (!editor) {
      state.statusMessage = msg(side === 'left' ? 'msg.needLeft' : 'msg.needRight');
      notify();
      return;
    }
    state.busy = true;
    notify();
    try {
      const saved = await editor.save();
      const { extractText } = await import('../docx/text');
      const text = extractText(saved);
      download(
        new Blob([text], { type: 'text/plain;charset=utf-8' }),
        name
          ? `${name.replace(/\.docx$/i, '')}.txt`
          : `${t('export.defaultName')}.txt`,
      );
      state.statusMessage = {
        text: t('msg.exportedText', {
          side: t(side === 'left' ? 'msg.side.left' : 'msg.side.right'),
        }),
      };
    } catch (error) {
      state.statusMessage = msg('msg.exportFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
    } finally {
      state.busy = false;
      notify();
    }
  };

  const handleExportPdf = async (side) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    const name = side === 'left' ? state.leftName : state.rightName;
    if (!editor) {
      state.statusMessage = msg(side === 'left' ? 'msg.needLeft' : 'msg.needRight');
      notify();
      return;
    }
    state.busy = true;
    notify();
    try {
      const saved = await editor.save();
      const file = new File([saved], name || `${t('export.defaultName')}.docx`);
      const pdf = await docApi.exportPdf(file);
      download(
        new Blob([pdf], { type: 'application/pdf' }),
        name
          ? `${name.replace(/\.docx$/i, '')}.pdf`
          : `${t('export.defaultName')}.pdf`,
      );
      state.statusMessage = {
        text: t('msg.exportedPdf', {
          side: t(side === 'left' ? 'msg.side.left' : 'msg.side.right'),
        }),
      };
    } catch (error) {
      state.statusMessage = msg('msg.exportFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
    } finally {
      state.busy = false;
      notify();
    }
  };

  const handleExportReport = () => {
    const result = state.diff;
    if (!result || result.chunks.length === 0) {
      state.statusMessage = msg('msg.reportEmpty');
      notify();
      return;
    }
    const html = buildDiffReport({
      result,
      similarity: state.similarity,
      leftName: state.leftName,
      rightName: state.rightName,
      rules: { ...state.rules },
      kept: state.keptLeft,
      generatedAt: new Date(),
    });
    download(
      new Blob([html], { type: 'text/html;charset=utf-8' }),
      diffReportFileName(state.leftName),
    );
    state.statusMessage = msg('msg.reportExported');
    notify();
  };

  /** Read the current revision list of a side from its saved bytes. */
  const revisionListOf = async (side) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    if (!editor) return [];
    const { listRevisions } = await import('../docx/review');
    return listRevisions(await editor.save());
  };

  const stepReview = async (side, direction) => {
    const revisions = await revisionListOf(side);
    if (revisions.length === 0) return;
    const count = revisions.length;
    const current = state.reviewIndex[side];
    const next = (current + direction + count) % count;
    state.reviewIndex[side] = next;
    const entry = revisions[next];
    state.statusMessage = {
      text: t('msg.reviewStep', {
        index: String(next + 1),
        total: String(count),
        kind: t(
          entry.kind === 'ins' || entry.kind === 'moveTo' ? 'pane.revInsert' : 'pane.revDelete',
        ),
        text: entry.text || t('pane.revEmpty'),
      }),
    };
    notify();
  };

  /** Reload a side's document after resolving revisions, keeping the file name. */
  const reloadSide = async (side, bytes) => {
    const [{ inspectReview }, { readParagraphFormats }] = await Promise.all([
      import('../docx/review'),
      import('../docx/format'),
    ]);
    const meta = inspectReview(bytes);
    const hasRevisions = meta.revisions > 0;
    const formats = hasRevisions ? null : readParagraphFormats(bytes);
    if (side === 'left') {
      state.leftBytes = bytes;
      runtime.formatMaps.left = formats;
      state.reviewMeta.left = meta;
    } else {
      state.rightBytes = bytes;
      runtime.formatMaps.right = formats;
      state.reviewMeta.right = meta;
    }
    state.reviewIndex[side] = 0;
    state.diff = null;
    state.activeId = null;
    state.cardOpen = false;
    state.keptLeft = new Set();
    state.dirty[side] = false;
    notify();
    const name = side === 'left' ? state.leftName : state.rightName;
    const originalBytes = state.originalBytes[side];
    if (name && originalBytes) {
      void saveSide(side, { name, bytes, originalBytes });
    }
    await hooks.loadDocument(side, bytes);
  };

  const resolveReview = async (side, action) => {
    if (!capabilities.resolve) return;
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    if (!editor) return;
    const revisions = await revisionListOf(side);
    const entry = revisions[state.reviewIndex[side]];
    if (!entry) {
      state.statusMessage = msg('msg.noRevisions');
      notify();
      return;
    }
    state.busy = true;
    notify();
    try {
      const saved = await editor.save();
      const { resolveRevisionById } = await import('../docx/review');
      const outcome = resolveRevisionById(saved, entry.id, action);
      if (outcome.removed === 0) {
        state.statusMessage = msg('msg.reviewResolveFailed');
        notify();
        return;
      }
      await reloadSide(side, outcome.bytes.slice().buffer);
      state.statusMessage = msg(action === 'accept' ? 'msg.reviewAccepted' : 'msg.reviewRejected', {
        count: String(outcome.removed),
      });
    } catch (error) {
      state.statusMessage = msg('msg.reviewResolveFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
    } finally {
      state.busy = false;
      notify();
    }
  };

  const resolveAllReview = async (side, action) => {
    if (!capabilities.resolve) return;
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    if (!editor) return;
    state.busy = true;
    notify();
    try {
      const saved = await editor.save();
      const { rejectRevisions, stripRevisions } = await import('../docx/review');
      const outcome = action === 'accept' ? stripRevisions(saved) : rejectRevisions(saved);
      if (outcome.removed === 0) {
        state.statusMessage = msg('msg.noRevisions');
        notify();
        return;
      }
      await reloadSide(side, outcome.bytes.slice().buffer);
      state.statusMessage = msg(
        action === 'accept' ? 'msg.reviewAllAccepted' : 'msg.reviewAllRejected',
        { count: String(outcome.removed) },
      );
    } catch (error) {
      state.statusMessage = msg('msg.reviewResolveFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
    } finally {
      state.busy = false;
      notify();
    }
  };

  const onRuleChange = (name, checked) => {
    if (name === 'headersFooters') {
      state.includeHeadersFooters = checked;
    } else {
      state.rules[name] = checked;
    }
    recompute();
  };

  let companyDebounceTimer = 0;

  const onCompanyInput = (value) => {
    state.companyText = value;
    state.rules.companyKeywords = value
      .split(/[,，;；\s]+/)
      .map((word) => word.trim())
      .filter(Boolean);
    // Company keywords are high-frequency text input; debounce the full recompute just like
    // content edits (350ms) instead of recomputing on every keystroke.
    if (companyDebounceTimer) window.clearTimeout(companyDebounceTimer);
    companyDebounceTimer = window.setTimeout(() => {
      companyDebounceTimer = 0;
      recompute(false);
    }, 350);
  };

  const onLangChange = (code) => {
    ctx.i18n.setLang(code);
  };

  const applyEditingMode = (side) => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    if (!editor) return;
    if (!capabilities.editable || !state.editMode[side]) {
      editor.setEditingMode('viewing');
    } else if (state.trackChanges[side]) {
      editor.setEditingMode('suggesting');
    } else {
      editor.setEditingMode('editing');
    }
  };

  const toggleEditMode = (side) => {
    if (!capabilities.editable) return;
    state.editMode[side] = !state.editMode[side];
    applyEditingMode(side);
    notify();
  };

  const toggleTrackChanges = (side) => {
    if (!capabilities.editable) return;
    state.trackChanges[side] = !state.trackChanges[side];
    applyEditingMode(side);
    notify();
  };

  const toggleSyncScroll = () => {
    state.syncScroll = !state.syncScroll;
    sync.rebind();
    notify();
  };

  const toggleAutosave = (side) => {
    if (!capabilities.saving) return;
    state.autosaveEnabled[side] = !state.autosaveEnabled[side];
    if (!state.autosaveEnabled[side] && runtime.autosaveTimers[side]) {
      window.clearTimeout(runtime.autosaveTimers[side]);
      runtime.autosaveTimers[side] = 0;
    }
    notify();
  };

  const switchPane = (side) => {
    if (side === state.activePane) return;
    const current = sync.scrollContainerOf(state.activePane);
    if (current) runtime.paneScroll[state.activePane] = current.scrollTop;
    state.activePane = side;
    notify();
    window.requestAnimationFrame(() => {
      const target = sync.scrollContainerOf(side);
      if (target && runtime.paneScroll[side] > 0) target.scrollTop = runtime.paneScroll[side];
    });
  };

  /**
   * The painted layout tags every paragraph element with its `blockId`, so a click can be
   * resolved from the DOM alone. The pointer position is used instead of `event.target`:
   * the editor rebuilds its layout on mousedown, which detaches the node that received the
   * press before the click is dispatched.
   */
  const blockIdAtPoint = (side, event) => {
    const paneEl = runtime.paneEls[side];
    if (!paneEl) return null;
    for (const element of document.elementsFromPoint(event.clientX, event.clientY)) {
      if (!paneEl.contains(element)) continue;
      const blockId = element.getAttribute('data-paragraph-id');
      if (blockId) return blockId;
    }
    return null;
  };

  const onPanePointerDown = (side, event) => {
    const blockId = blockIdAtPoint(side, event);
    runtime.pressedBlockId = blockId ? { side, blockId } : null;
    runtime.fmtTarget = side;
  };

  /**
   * Applies a formatting intent (font size/family, bold/italic/underline/strike, alignment,
   * indent, line spacing, list, color, clear) to the active editor's selection. The intent is
   * mapped to a surface `exec` command by `buildFormatCommand`; real execution is a browser
   * surface behavior, so node tests cover only the command wiring, and E2E covers the effect.
   */
  const format = (intent) => {
    if (!capabilities.editable) return;
    const command = buildFormatCommand(intent);
    if (!command) return;
    const side = runtime.fmtTarget ?? 'left';
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    if (!editor) return;
    let result;
    try {
      result = editor.exec(command);
    } catch (error) {
      state.statusMessage = msg('msg.formatFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
      notify();
      return;
    }
    if (result && result.ok === false) {
      state.statusMessage = msg('msg.formatFailed', {
        error: `${result.code ?? 'error'}: ${result.reason ?? '执行失败'}`,
      });
      notify();
      return;
    }
    // Ensure the side is marked dirty so the change is saved.
    markDirty(side);
    // Refresh the shell (and the formatting panel's selection mirror) so toggle buttons and
    // pickers reflect the just-applied command at the caret.
    notify();
  };

  /**
   * A click inside a pane resolves to the paragraph under the pointer, then to the chunk
   * that owns it. The clicked side keeps its scroll position; only the other side moves.
   */
  const onPaneClick = (side, event) => {
    const pressed = runtime.pressedBlockId;
    runtime.pressedBlockId = null;
    const result = state.diff;
    const blockId = pressed?.side === side ? pressed.blockId : blockIdAtPoint(side, event);
    if (!blockId) return;
    const index = findChunkIndexByBlockId(result?.chunks ?? [], side, blockId);
    const leftBlockId = side === 'left' ? blockId : (result?.rightToLeft.get(blockId) ?? null);
    const rightBlockId = side === 'right' ? blockId : (result?.leftToRight.get(blockId) ?? null);
    hooks.onClickBlock?.({ leftBlockId, rightBlockId, side });
    if (result && index >= 0) {
      goTo(index, side);
    }
  };

  const dispose = () => {
    if (runtime.debounceTimer) window.clearTimeout(runtime.debounceTimer);
    runtime.debounceTimer = 0;
    if (companyDebounceTimer) window.clearTimeout(companyDebounceTimer);
    companyDebounceTimer = 0;
    for (const side of ['left', 'right']) {
      if (runtime.autosaveTimers[side]) window.clearTimeout(runtime.autosaveTimers[side]);
      runtime.autosaveTimers[side] = 0;
    }
    highlightToken += 1;
  };

  return {
    applyHighlights,
    recompute,
    scheduleRecompute,
    goTo,
    step,
    scrollToBlock,
    handleAcceptRight,
    handleKeepLeft,
    handleAcceptAll,
    handleKeepAll,
    openFile,
    newDocument,
    handleExport,
    handleExportText,
    handleExportPdf,
    handleExportReport,
    onRuleChange,
    onCompanyInput,
    onLangChange,
    toggleEditMode,
    toggleTrackChanges,
    toggleSyncScroll,
    toggleAutosave,
    handleSave,
    resolveConflict,
    markDirty,
    scheduleAutosave,
    stepReview,
    resolveReview,
    resolveAllReview,
    switchPane,
    onPanePointerDown,
    onPaneClick,
    format,
    addComment,
    replyComment,
    deleteComment,
    toggleResolveComment,
    locateComment,
    dispose,
  };
}
