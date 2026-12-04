import type { DocxEditorInstance } from '@docx-editor.dev/core';
import { acceptAllChunks, acceptChunkRight } from '../diff/accept';
import { computeScopedDiff, toParaInfos } from '../diff/engine';
import { findChunkIndexByBlockId, type Side } from '../diff/locate';
import { buildDiffReport, diffReportFileName } from '../diff/report';
import { computeSimilarity } from '../diff/similarity';
import { isComparableBlockId } from '../docx/body';
import { buildParaIdMap } from '../docx/paraIds';
import type { RevisionEntry } from '../docx/review';
import type { Lang } from '../i18n';
import { msg } from '../i18nMessage';
import type { AppContext } from './context';
import { createDocApi } from './docApi';
import { activeChunk, activeIndex, anchorBlockId, chunkStoryOf, snippet } from './derive';
import type { RuleName } from './shell';
import type { ScrollSync } from './sync';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export interface Actions {
  applyHighlights(): void;
  recompute(announceEmpty?: boolean): void;
  scheduleRecompute(): void;
  goTo(index: number, origin?: Side | null): void;
  step(direction: 1 | -1): void;
  handleAcceptRight(): Promise<void>;
  handleKeepLeft(): void;
  handleAcceptAll(): Promise<void>;
  handleKeepAll(): void;
  openFile(side: Side, file: File | null): Promise<void>;
  handleExport(
    side: Side,
    options?: { keepRevisions?: boolean; generateRevisions?: boolean },
  ): Promise<void>;
  handleExportReport(): void;
  onRuleChange(name: RuleName, checked: boolean): void;
  onCompanyInput(value: string): void;
  onLangChange(code: Lang): void;
  toggleEditMode(side: Side): void;
  toggleTrackChanges(side: Side): void;
  toggleSyncScroll(): void;
  toggleAutosave(side: Side): void;
  handleSave(side: Side): Promise<void>;
  markDirty(side: Side): void;
  scheduleAutosave(side: Side): void;
  stepReview(side: Side, direction: 1 | -1): void;
  resolveReview(side: Side, action: 'accept' | 'reject'): Promise<void>;
  resolveAllReview(side: Side, action: 'accept' | 'reject'): Promise<void>;
  switchPane(side: Side): void;
  onPanePointerDown(side: Side, event: PointerEvent): void;
  onPaneClick(side: Side, event: MouseEvent): void;
  dispose(): void;
}

function download(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  link.click();
  URL.revokeObjectURL(url);
}

export function createActions(ctx: AppContext, sync: ScrollSync): Actions {
  const { state, runtime, hooks, notify } = ctx;
  const t = ctx.i18n.t;
  const docApi = createDocApi();
  let highlightToken = 0;

  /** Repaints the diff highlights; the module is loaded lazily to keep it out of the entry chunk. */
  const applyHighlights = (): void => {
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

  const recompute = (announceEmpty = true): void => {
    const left = state.leftEditor;
    const right = state.rightEditor;
    if (!left || !right) {
      state.diff = null;
      state.similarity = null;
      runtime.paraIdMaps.left = new Map();
      runtime.paraIdMaps.right = new Map();
      applyHighlights();
      notify();
      return;
    }

    const includeStory = state.includeHeadersFooters;
    const leftParas = toParaInfos(
      left.getParagraphs().filter((para) => isComparableBlockId(para.blockId, includeStory)),
    );
    const rightParas = toParaInfos(
      right.getParagraphs().filter((para) => isComparableBlockId(para.blockId, includeStory)),
    );
    state.paragraphCounts.left = leftParas.length;
    state.paragraphCounts.right = rightParas.length;
    runtime.paraIdMaps.left = buildParaIdMap(left, leftParas);
    runtime.paraIdMaps.right = buildParaIdMap(right, rightParas);

    const result = computeScopedDiff(
      leftParas,
      rightParas,
      state.rules,
      runtime.formatMaps.left && runtime.formatMaps.right
        ? { left: runtime.formatMaps.left, right: runtime.formatMaps.right }
        : undefined,
      includeStory,
    );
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
  };

  const scheduleRecompute = (): void => {
    if (runtime.debounceTimer) window.clearTimeout(runtime.debounceTimer);
    runtime.debounceTimer = window.setTimeout(() => {
      runtime.debounceTimer = 0;
      recompute(false);
    }, 350);
  };

  const scrollToBlock = (side: Side, blockId: string | null): void => {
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

  const goTo = (index: number, origin: Side | null = null): void => {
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

  const step = (direction: 1 | -1): void => {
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
  const rebuildLeftFormats = async (left: DocxEditorInstance): Promise<void> => {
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

  const handleAcceptRight = async (): Promise<void> => {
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

  const handleKeepLeft = (): void => {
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

  const handleAcceptAll = async (): Promise<void> => {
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

  const handleKeepAll = (): void => {
    const result = state.diff;
    if (!result || result.chunks.length === 0) return;
    state.keptLeft = new Set(result.chunks.map((chunk) => chunk.id));
    state.statusMessage = msg('msg.keptAll', { count: result.chunks.length });
    notify();
  };

  const AUTOSAVE_DELAY = 2000;

  /**
   * Persists a side's current editor bytes to the server store and refreshes the in-memory
   * bytes. Revisions are kept as-is (no strip), and the original baseline is left untouched.
   * Returns false when there is no editor or file name to save.
   */
  const persistSide = async (side: Side): Promise<boolean> => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    const name = side === 'left' ? state.leftName : state.rightName;
    if (!editor || !name) return false;
    const saved = await editor.save();
    const bytes = saved;
    if (side === 'left') state.leftBytes = bytes;
    else state.rightBytes = bytes;
    state.dirty[side] = false;
    await docApi.save(side, { name, bytes, originalBytes: state.originalBytes[side] ?? bytes });
    return true;
  };

  const handleSave = async (side: Side): Promise<void> => {
    if (state.busy) return;
    state.busy = true;
    notify();
    try {
      await persistSide(side);
      state.statusMessage = msg('msg.saved', {
        side: msg(side === 'left' ? 'msg.side.left' : 'msg.side.right'),
      });
    } catch (error) {
      state.statusMessage = msg('msg.saveFailed', {
        error: error instanceof Error ? error.message : String(error),
      });
    } finally {
      state.busy = false;
      notify();
    }
  };

  const markDirty = (side: Side): void => {
    if (state.dirty[side]) return;
    state.dirty[side] = true;
    notify();
  };

  /** Debounced autosave; failures are silent so typing is never interrupted. */
  const scheduleAutosave = (side: Side): void => {
    if (!state.autosaveEnabled[side]) return;
    if (runtime.autosaveTimer) window.clearTimeout(runtime.autosaveTimer);
    runtime.autosaveTimer = window.setTimeout(() => {
      runtime.autosaveTimer = 0;
      void persistSide(side).catch(() => {
        // Best-effort; the dirty flag stays set so a manual save can retry.
      });
    }, AUTOSAVE_DELAY);
  };

  const openFile = async (side: Side, file: File | null): Promise<void> => {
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
      void docApi.save(side, { name: displayName, bytes, originalBytes: bytes });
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
  const loadRecordBytes = async (side: Side, bytes: ArrayBuffer, name: string): Promise<void> => {
    const [{ inspectReview }, { readParagraphFormats }] = await Promise.all([
      import('../docx/review'),
      import('../docx/format'),
    ]);
    const meta = inspectReview(bytes);
    const hasRevisions = meta.revisions > 0;
    const formats = hasRevisions ? null : readParagraphFormats(bytes);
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

  const handleExport = async (
    side: Side,
    options?: { keepRevisions?: boolean; generateRevisions?: boolean },
  ): Promise<void> => {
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
      let bytes: Uint8Array;
      let generated = 0;
      if (generateRevisions) {
        const originalBytes = state.originalBytes[side];
        if (!originalBytes) {
          state.statusMessage = msg('msg.exportFailed', { error: '缺少原始文档' });
          notify();
          return;
        }
        const [{ readParagraphs }, { toParaInfos }, { alignParagraphs }, { generateRevisions: gen }] =
          await Promise.all([
            import('../docx/paragraphs'),
            import('../diff/engine'),
            import('../diff/pairing'),
            import('../docx/revisions'),
          ]);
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
        new Blob([bytes.buffer as ArrayBuffer], { type: DOCX_MIME }),
        name
          ? `${name.replace(/\.docx$/i, '')}-${t(generateRevisions || keepRevisions ? 'export.suffixRev' : 'export.suffix')}.docx`
          : `${t('export.defaultName')}.docx`,
      );
      const meta = inspectReview(bytes);
      state.reviewMeta[side] = meta;
      const notes: string[] = [];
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

  const handleExportReport = (): void => {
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
  const revisionListOf = async (side: Side): Promise<RevisionEntry[]> => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    if (!editor) return [];
    const { listRevisions } = await import('../docx/review');
    return listRevisions(await editor.save());
  };

  const stepReview = async (side: Side, direction: 1 | -1): Promise<void> => {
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
        kind: t(entry.kind === 'ins' || entry.kind === 'moveTo' ? 'pane.revInsert' : 'pane.revDelete'),
        text: entry.text || t('pane.revEmpty'),
      }),
    };
    notify();
  };

  /** Reload a side's document after resolving revisions, keeping the file name. */
  const reloadSide = async (side: Side, bytes: ArrayBuffer): Promise<void> => {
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
      void docApi.save(side, { name, bytes, originalBytes });
    }
    await hooks.loadDocument(side, bytes);
  };

  const resolveReview = async (side: Side, action: 'accept' | 'reject'): Promise<void> => {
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
      await reloadSide(side, outcome.bytes.slice().buffer as ArrayBuffer);
      state.statusMessage = msg(
        action === 'accept' ? 'msg.reviewAccepted' : 'msg.reviewRejected',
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

  const resolveAllReview = async (side: Side, action: 'accept' | 'reject'): Promise<void> => {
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
      await reloadSide(side, outcome.bytes.slice().buffer as ArrayBuffer);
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

  const onRuleChange = (name: RuleName, checked: boolean): void => {
    if (name === 'headersFooters') {
      state.includeHeadersFooters = checked;
    } else {
      state.rules[name] = checked;
    }
    recompute();
  };

  const onCompanyInput = (value: string): void => {
    state.companyText = value;
    state.rules.companyKeywords = value
      .split(/[,，;；\s]+/)
      .map((word) => word.trim())
      .filter(Boolean);
    recompute();
  };

  const onLangChange = (code: Lang): void => {
    ctx.i18n.setLang(code);
  };

  const applyEditingMode = (side: Side): void => {
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    if (!editor) return;
    if (!state.editMode[side]) {
      editor.setEditingMode('viewing');
    } else if (state.trackChanges[side]) {
      editor.setEditingMode('suggesting');
    } else {
      editor.setEditingMode('editing');
    }
  };

  const toggleEditMode = (side: Side): void => {
    state.editMode[side] = !state.editMode[side];
    applyEditingMode(side);
    notify();
  };

  const toggleTrackChanges = (side: Side): void => {
    state.trackChanges[side] = !state.trackChanges[side];
    applyEditingMode(side);
    notify();
  };

  const toggleSyncScroll = (): void => {
    state.syncScroll = !state.syncScroll;
    sync.rebind();
    notify();
  };

  const toggleAutosave = (side: Side): void => {
    state.autosaveEnabled[side] = !state.autosaveEnabled[side];
    if (!state.autosaveEnabled[side] && runtime.autosaveTimer) {
      window.clearTimeout(runtime.autosaveTimer);
      runtime.autosaveTimer = 0;
    }
    notify();
  };

  const switchPane = (side: Side): void => {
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
  const blockIdAtPoint = (side: Side, event: MouseEvent): string | null => {
    const paneEl = runtime.paneEls[side];
    if (!paneEl) return null;
    for (const element of document.elementsFromPoint(event.clientX, event.clientY)) {
      if (!paneEl.contains(element)) continue;
      const blockId = element.getAttribute('data-paragraph-id');
      if (blockId) return blockId;
    }
    return null;
  };

  const onPanePointerDown = (side: Side, event: PointerEvent): void => {
    const blockId = blockIdAtPoint(side, event);
    runtime.pressedBlockId = blockId ? { side, blockId } : null;
  };

  /**
   * A click inside a pane resolves to the paragraph under the pointer, then to the chunk
   * that owns it. The clicked side keeps its scroll position; only the other side moves.
   */
  const onPaneClick = (side: Side, event: MouseEvent): void => {
    const pressed = runtime.pressedBlockId;
    runtime.pressedBlockId = null;
    const result = state.diff;
    if (!result) return;
    const blockId = pressed?.side === side ? pressed.blockId : blockIdAtPoint(side, event);
    if (!blockId) return;
    const index = findChunkIndexByBlockId(result.chunks, side, blockId);
    if (index < 0) return;
    goTo(index, side);
  };

  const dispose = (): void => {
    if (runtime.debounceTimer) window.clearTimeout(runtime.debounceTimer);
    runtime.debounceTimer = 0;
    if (runtime.autosaveTimer) window.clearTimeout(runtime.autosaveTimer);
    runtime.autosaveTimer = 0;
    highlightToken += 1;
  };

  return {
    applyHighlights,
    recompute,
    scheduleRecompute,
    goTo,
    step,
    handleAcceptRight,
    handleKeepLeft,
    handleAcceptAll,
    handleKeepAll,
    openFile,
    handleExport,
    handleExportReport,
    onRuleChange,
    onCompanyInput,
    onLangChange,
    toggleEditMode,
    toggleTrackChanges,
    toggleSyncScroll,
    toggleAutosave,
    handleSave,
    markDirty,
    scheduleAutosave,
    stepReview,
    resolveReview,
    resolveAllReview,
    switchPane,
    onPanePointerDown,
    onPaneClick,
    dispose,
  };
}
