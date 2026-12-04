<script setup lang="ts">
import {
  computed,
  nextTick,
  onMounted,
  onUnmounted,
  reactive,
  ref,
  shallowRef,
  watch,
  watchEffect,
  type Component,
} from 'vue';
import type { DocxEditorInstance } from '@docx-editor.dev/core';
import type { ChunkKind, DiffChunk, DiffResult } from './diff/types';
import { computeScopedDiff, toParaInfos } from './diff/engine';
import { DEFAULT_RULES, type IgnoreRules } from './diff/normalize';
import { acceptAllChunks, acceptChunkRight, findInsertAnchor } from './diff/accept';
import { buildDiffReport, diffReportFileName } from './diff/report';
import { findChunkIndexByBlockId, type Side } from './diff/locate';
import { buildSegments, type TextSegment } from './diff/segments';
import { bindScrollSync, findScrollContainer, type ScrollSyncHandle } from './diff/scrollSync';
import { isComparableBlockId, storyKindOf } from './docx/body';
import type { FormatMap } from './docx/formatCompare';
import { buildParaIdMap, type ParaIdMap } from './docx/paraIds';
import type { ReviewMeta } from './docx/review';
import { LANGS, setLang, t, type I18nKey } from './i18n';
import { msg, renderMessage, type StatusMessage } from './i18nMessage';
import { useLang } from './i18nVue';

const PaneEditor = shallowRef<Component | null>(null);

onMounted(() => {
  void import('./components/PaneEditor.vue').then((module) => {
    PaneEditor.value = module.default;
  });
});

const KIND_KEY: Record<ChunkKind, I18nKey> = {
  modified: 'kind.modified',
  added: 'kind.added',
  deleted: 'kind.deleted',
};

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

function snippet(text: string | undefined): string {
  if (!text) return t('detail.empty');
  const flat = text.replace(/\s+/g, ' ').trim();
  if (flat.length === 0) return t('detail.empty');
  return flat.length > 90 ? `${flat.slice(0, 90)}…` : flat;
}

function nearestRightBlockId(chunks: readonly DiffChunk[], index: number): string | null {
  for (let i = index; i >= 0; i -= 1) {
    if (chunks[i].right) return chunks[i].right!.blockId;
  }
  for (let i = index + 1; i < chunks.length; i += 1) {
    if (chunks[i].right) return chunks[i].right!.blockId;
  }
  return null;
}

const lang = useLang();
const leftBytes = shallowRef<ArrayBuffer | null>(null);
const rightBytes = shallowRef<ArrayBuffer | null>(null);
const leftName = ref<string | null>(null);
const rightName = ref<string | null>(null);
const docKeys = reactive({ left: 0, right: 0 });
const leftEditor = shallowRef<DocxEditorInstance | null>(null);
const rightEditor = shallowRef<DocxEditorInstance | null>(null);
const rules = reactive<IgnoreRules>({ ...DEFAULT_RULES });
const companyText = ref('');
const diff = shallowRef<DiffResult | null>(null);
const activeId = ref<string | null>(null);
const keptLeft = shallowRef<Set<string>>(new Set());
const statusMessage = shallowRef<StatusMessage>(msg('msg.initial'));
const message = computed(() => {
  lang.value;
  return renderMessage(statusMessage.value);
});
const busy = ref(false);
const paragraphCounts = reactive({ left: 0, right: 0 });
const syncEnabled = ref(false);
const includeHeadersFooters = ref(false);
const activePane = ref<'left' | 'right'>('left');
const reviewMeta = reactive<{ left: ReviewMeta | null; right: ReviewMeta | null }>({
  left: null,
  right: null,
});

const leftPaneEl = ref<HTMLElement | null>(null);
const rightPaneEl = ref<HTMLElement | null>(null);
const paneScroll: Record<'left' | 'right', number> = { left: 0, right: 0 };
let syncHandle: ScrollSyncHandle | null = null;
let debounceTimer: number | null = null;
let cardFrame = 0;
const paraIdMaps: { left: ParaIdMap; right: ParaIdMap } = { left: new Map(), right: new Map() };
const formatMaps: { left: FormatMap | null; right: FormatMap | null } = { left: null, right: null };

interface CardRect {
  top: number;
  left: number;
  width: number;
}

interface CardView {
  side: Side;
  rect: CardRect;
  present: boolean;
  segments: TextSegment[];
}

const CARD_WIDTH = 360;
const CARD_MAX_HEIGHT = 180;
const CARD_GAP = 8;

const cardOpen = ref(false);
const cardRects = reactive<{ left: CardRect | null; right: CardRect | null }>({
  left: null,
  right: null,
});

const activeChunk = computed<DiffChunk | null>(() => {
  const result = diff.value;
  const id = activeId.value;
  if (!result || !id) return null;
  return result.chunks.find((chunk) => chunk.id === id) ?? null;
});

const activeIndex = computed(() => {
  const result = diff.value;
  const id = activeId.value;
  if (!result || !id) return -1;
  return result.chunks.findIndex((chunk) => chunk.id === id);
});

const stats = computed(() => diff.value?.stats);

function chunkStoryOf(chunk: DiffChunk): ReturnType<typeof storyKindOf> {
  return storyKindOf(chunk.left?.blockId ?? chunk.right?.blockId ?? '');
}

const activeLabel = computed(() => {
  const chunk = activeChunk.value;
  if (!chunk) return null;
  const story = chunkStoryOf(chunk);
  return (
    t(KIND_KEY[chunk.kind]) +
    (story === 'header' ? ` · ${t('scope.header')}` : '') +
    (story === 'footer' ? ` · ${t('scope.footer')}` : '') +
    (chunk.sensitiveOnly ? ` · ${t('detail.sensitive')}` : '') +
    (chunk.formatChanged ? ` · ${t('detail.formatTag')}` : '')
  );
});

function recompute(announceEmpty = true): void {
  const left = leftEditor.value;
  const right = rightEditor.value;
  if (!left || !right) {
    diff.value = null;
    paraIdMaps.left = new Map();
    paraIdMaps.right = new Map();
    return;
  }
  const includeStory = includeHeadersFooters.value;
  const leftParas = toParaInfos(
    left.getParagraphs().filter((para) => isComparableBlockId(para.blockId, includeStory)),
  );
  const rightParas = toParaInfos(
    right.getParagraphs().filter((para) => isComparableBlockId(para.blockId, includeStory)),
  );
  paragraphCounts.left = leftParas.length;
  paragraphCounts.right = rightParas.length;
  paraIdMaps.left = buildParaIdMap(left, leftParas);
  paraIdMaps.right = buildParaIdMap(right, rightParas);
  const result = computeScopedDiff(
    leftParas,
    rightParas,
    rules,
    formatMaps.left && formatMaps.right
      ? { left: formatMaps.left, right: formatMaps.right }
      : undefined,
    includeStory,
  );
  diff.value = result;
  const alive = new Set(result.chunks.map((chunk) => chunk.id));
  const nextKept = new Set([...keptLeft.value].filter((id) => alive.has(id)));
  if (nextKept.size !== keptLeft.value.size) keptLeft.value = nextKept;
  const currentId = activeId.value;
  if (currentId && result.chunks.some((chunk) => chunk.id === currentId)) {
    // keep the active chunk
  } else {
    const nextChunk = result.chunks.find((chunk) => !keptLeft.value.has(chunk.id));
    activeId.value = nextChunk?.id ?? result.chunks[0]?.id ?? null;
  }
  if (announceEmpty && result.chunks.length === 0 && leftParas.length > 0 && rightParas.length > 0) {
    statusMessage.value = msg('msg.noDiff');
  }
}

watch(
  () => lang.value,
  () => {
    document.documentElement.lang = lang.value === 'zh' ? 'zh-CN' : 'en';
    document.title = t('app.title');
  },
  { immediate: true },
);

watch(
  [leftEditor, rightEditor, lang, () => ({ ...rules }), includeHeadersFooters],
  () => recompute(),
  { immediate: true },
);

watch([diff, activeId, leftEditor, rightEditor], (_values, _oldValues, onCleanup) => {
  const left = leftEditor.value;
  const right = rightEditor.value;
  if (!left || !right) return;
  let cancelled = false;
  onCleanup(() => {
    cancelled = true;
  });
  void import('./diff/highlight')
    .then(({ applyDiffHighlights, clearDiffHighlights }) => {
      if (cancelled) return;
      try {
        if (!diff.value) {
          clearDiffHighlights(left);
          clearDiffHighlights(right);
        } else {
          applyDiffHighlights(left, right, diff.value, activeId.value);
        }
      } catch (error) {
        statusMessage.value = { text: error instanceof Error ? error.message : String(error) };
      }
    })
    .catch(() => {
      // Highlighting is best-effort; a failed chunk load leaves the panes usable.
    });
});

watch([diff, activeId, cardOpen, lang, leftPaneEl, rightPaneEl], () => {
  void nextTick(scheduleCardUpdate);
});

watch([leftEditor, rightEditor, leftPaneEl, rightPaneEl], (_values, _oldValues, onCleanup) => {
  const left = leftEditor.value;
  const right = rightEditor.value;
  if (!left || !right) return;
  const leftEl = findScrollContainer(leftPaneEl.value);
  const rightEl = findScrollContainer(rightPaneEl.value);
  if (!leftEl || !rightEl) return;
  const handle = bindScrollSync(leftEl, rightEl);
  syncHandle = handle;
  syncEnabled.value = true;
  leftEl.addEventListener('scroll', scheduleCardUpdate, { passive: true });
  rightEl.addEventListener('scroll', scheduleCardUpdate, { passive: true });
  window.addEventListener('resize', scheduleCardUpdate);
  onCleanup(() => {
    handle.dispose();
    leftEl.removeEventListener('scroll', scheduleCardUpdate);
    rightEl.removeEventListener('scroll', scheduleCardUpdate);
    window.removeEventListener('resize', scheduleCardUpdate);
    if (syncHandle === handle) syncHandle = null;
    syncEnabled.value = false;
  });
});

onUnmounted(() => {
  if (debounceTimer) window.clearTimeout(debounceTimer);
  if (cardFrame) window.cancelAnimationFrame(cardFrame);
});

if (import.meta.env.DEV || import.meta.env.VITE_E2E === '1') {
  watchEffect(() => {
    (window as unknown as { __cd?: unknown }).__cd = {
      left: leftEditor.value,
      right: rightEditor.value,
      paraIds: paraIdMaps,
      diff: diff.value,
    };
  });
}

function scheduleRecompute(): void {
  if (debounceTimer) window.clearTimeout(debounceTimer);
  debounceTimer = window.setTimeout(() => recompute(false), 350);
}

function anchorBlockId(
  chunks: readonly DiffChunk[],
  index: number,
  side: Side,
): string | null {
  const chunk = chunks[index];
  if (side === 'left') {
    if (chunk.left) return chunk.left.blockId;
    const anchor = findInsertAnchor(chunks, index);
    return anchor.afterBlockId ?? anchor.beforeBlockId;
  }
  return chunk.right?.blockId ?? nearestRightBlockId(chunks, index);
}

function scrollToBlock(side: Side, blockId: string | null): void {
  if (!blockId) return;
  const editor = side === 'left' ? leftEditor.value : rightEditor.value;
  if (!editor) return;
  const paraId = paraIdMaps[side].get(blockId) ?? null;
  if (paraId) {
    editor.scrollToAnchor({ paraId }, { block: 'start', behavior: 'smooth' });
  } else {
    editor.scrollToBlock(blockId, { block: 'start', behavior: 'smooth' });
  }
}

/**
 * The painted layout tags every paragraph element with its `blockId`, so a click can be
 * resolved from the DOM alone. The pointer position is used instead of `event.target`:
 * the editor rebuilds its layout on mousedown, which detaches the node that received the
 * press before the click is dispatched.
 */
function blockIdAtPoint(side: Side, event: MouseEvent): string | null {
  const paneEl = side === 'left' ? leftPaneEl.value : rightPaneEl.value;
  if (!paneEl) return null;
  for (const element of document.elementsFromPoint(event.clientX, event.clientY)) {
    if (!paneEl.contains(element)) continue;
    const blockId = element.getAttribute('data-paragraph-id');
    if (blockId) return blockId;
  }
  return null;
}

let pressedBlockId: { side: Side; blockId: string } | null = null;

function onPanePointerDown(side: Side, event: PointerEvent): void {
  const blockId = blockIdAtPoint(side, event);
  pressedBlockId = blockId ? { side, blockId } : null;
}

/**
 * A click inside a pane resolves to the paragraph under the pointer, then to the chunk
 * that owns it. The clicked side keeps its scroll position; only the other side moves.
 */
function onPaneClick(side: Side, event: MouseEvent): void {
  const pressed = pressedBlockId;
  pressedBlockId = null;
  const result = diff.value;
  if (!result) return;
  const blockId = pressed?.side === side ? pressed.blockId : blockIdAtPoint(side, event);
  if (!blockId) return;
  const index = findChunkIndexByBlockId(result.chunks, side, blockId);
  if (index < 0) return;
  goTo(index, side);
}

function findPaintedParagraph(paneEl: HTMLElement, blockId: string): HTMLElement | null {
  for (const element of paneEl.querySelectorAll<HTMLElement>('[data-paragraph-id]')) {
    if (element.getAttribute('data-paragraph-id') !== blockId) continue;
    const box = element.getBoundingClientRect();
    if (box.width > 0 && box.height > 0) return element;
  }
  return null;
}

function cardRectFor(side: Side): CardRect | null {
  const result = diff.value;
  const index = activeIndex.value;
  if (!cardOpen.value || !result || index < 0) return null;
  const paneEl = side === 'left' ? leftPaneEl.value : rightPaneEl.value;
  if (!paneEl) return null;
  const paneRect = paneEl.getBoundingClientRect();
  if (paneRect.width === 0 || paneRect.height === 0) return null;

  const blockId = anchorBlockId(result.chunks, index, side);
  const anchor = blockId ? findPaintedParagraph(paneEl, blockId) : null;
  const anchorRect = anchor?.getBoundingClientRect() ?? null;
  const painted = anchorRect !== null;

  const width = Math.max(160, Math.min(CARD_WIDTH, paneRect.width - 16));
  const rawLeft = painted ? anchorRect!.left : paneRect.left + 8;
  const left = Math.min(Math.max(rawLeft, paneRect.left + 8), paneRect.right - width - 8);
  const below = painted ? anchorRect!.bottom + CARD_GAP : paneRect.top + CARD_GAP;
  const above = painted ? anchorRect!.top - CARD_GAP - CARD_MAX_HEIGHT : below;
  const top =
    below + CARD_MAX_HEIGHT <= paneRect.bottom ? below : Math.max(paneRect.top + 8, above);
  return { top, left, width };
}

function updateCardPositions(): void {
  cardRects.left = cardRectFor('left');
  cardRects.right = cardRectFor('right');
}

function scheduleCardUpdate(): void {
  if (cardFrame) window.cancelAnimationFrame(cardFrame);
  cardFrame = window.requestAnimationFrame(() => {
    cardFrame = 0;
    updateCardPositions();
  });
}

const cardViews = computed<CardView[]>(() => {
  const chunk = activeChunk.value;
  if (!chunk || !cardOpen.value) return [];
  return (['left', 'right'] as const).flatMap((side) => {
    const rect = cardRects[side];
    if (!rect) return [];
    const para = side === 'left' ? chunk.left : chunk.right;
    return [
      {
        side,
        rect,
        present: Boolean(para),
        segments: para
          ? buildSegments(
              para.text,
              side === 'left' ? chunk.leftRanges : chunk.rightRanges,
              side === 'left' ? chunk.leftSensitive : chunk.rightSensitive,
            )
          : [],
      },
    ];
  });
});

function goTo(index: number, origin: Side | null = null): void {
  const result = diff.value;
  if (!result || result.chunks.length === 0) return;
  const count = result.chunks.length;
  const target = ((index % count) + count) % count;
  const chunks = result.chunks;
  activeId.value = chunks[target].id;
  cardOpen.value = true;
  syncHandle?.disable();
  if (origin !== 'left') scrollToBlock('left', anchorBlockId(chunks, target, 'left'));
  if (origin !== 'right') scrollToBlock('right', anchorBlockId(chunks, target, 'right'));
  window.setTimeout(() => {
    syncHandle?.enable();
    scheduleCardUpdate();
  }, 500);
}

function step(direction: 1 | -1): void {
  const result = diff.value;
  if (!result || result.chunks.length === 0) return;
  const start =
    activeIndex.value >= 0 ? activeIndex.value : direction > 0 ? -1 : result.chunks.length;
  for (let offset = 1; offset <= result.chunks.length; offset += 1) {
    const index =
      (((start + direction * offset) % result.chunks.length) + result.chunks.length) %
      result.chunks.length;
    if (!keptLeft.value.has(result.chunks[index].id)) {
      goTo(index);
      return;
    }
  }
}

/**
 * Structural accepts invalidate the left format index (blockId paths shift). Saving and
 * re-parsing rebuilds it; revisions are stripped first because their wrappers move the
 * OOXML structure paths that format blockIds are derived from.
 */
async function rebuildLeftFormats(left: DocxEditorInstance): Promise<void> {
  try {
    const saved = await left.save();
    if (leftEditor.value !== left) return;
    const { stripRevisions } = await import('./docx/review');
    const cleaned = stripRevisions(saved);
    if (leftEditor.value !== left) return;
    const { readParagraphFormats } = await import('./docx/format');
    formatMaps.left = readParagraphFormats(cleaned.bytes);
  } catch {
    if (leftEditor.value === left) formatMaps.left = null;
  }
}

async function handleAcceptRight(): Promise<void> {
  const left = leftEditor.value;
  const result = diff.value;
  const chunk = activeChunk.value;
  if (!left || !result || !chunk || activeIndex.value < 0) return;
  if (chunk.formatChanged && chunk.edits.length === 0) {
    statusMessage.value = msg('msg.formatOnly');
    return;
  }
  const story = chunkStoryOf(chunk);
  if (story === 'header' || story === 'footer') {
    statusMessage.value = msg('msg.storyManual', {
      scope: msg(story === 'header' ? 'scope.header' : 'scope.footer'),
    });
    return;
  }
  busy.value = true;
  try {
    const hadFormats = formatMaps.left !== null;
    const outcome = await acceptChunkRight(
      left,
      chunk,
      result.chunks,
      activeIndex.value,
      paraIdMaps.left,
    );
    statusMessage.value = outcome.ok
      ? { text: outcome.message }
      : msg('msg.acceptFailed', { error: outcome.message });
    if (outcome.ok) {
      if (chunk.kind !== 'modified') {
        formatMaps.left = null;
        if (hadFormats) await rebuildLeftFormats(left);
      }
      if (keptLeft.value.has(chunk.id)) {
        const next = new Set(keptLeft.value);
        next.delete(chunk.id);
        keptLeft.value = next;
      }
      recompute(false);
    }
  } catch (error) {
    statusMessage.value = msg('msg.acceptFailed', {
      error: error instanceof Error ? error.message : String(error),
    });
  } finally {
    busy.value = false;
  }
}

function handleKeepLeft(): void {
  const chunk = activeChunk.value;
  if (!chunk) return;
  const next = new Set(keptLeft.value);
  next.add(chunk.id);
  keptLeft.value = next;
  statusMessage.value = msg('msg.kept', {
    snippet: snippet(chunk.left?.text ?? chunk.right?.text),
  });
  step(1);
}

async function handleAcceptAll(): Promise<void> {
  const left = leftEditor.value;
  const result = diff.value;
  if (!left || !result || result.chunks.length === 0) return;
  const bodyChunks = result.chunks.filter((chunk) => chunkStoryOf(chunk) === 'body');
  const pendingStory = result.chunks.filter(
    (chunk) => chunkStoryOf(chunk) !== 'body' && !keptLeft.value.has(chunk.id),
  ).length;
  if (bodyChunks.length === 0) {
    statusMessage.value =
      pendingStory > 0
        ? msg('accept.batch.storyOnly', { count: pendingStory })
        : msg('accept.batch.none');
    return;
  }
  busy.value = true;
  try {
    const hadFormats = formatMaps.left !== null;
    const outcome = await acceptAllChunks(left, bodyChunks, paraIdMaps.left, keptLeft.value);
    if (outcome.inserted > 0 || outcome.deleted > 0) {
      formatMaps.left = null;
      if (hadFormats) await rebuildLeftFormats(left);
    }
    if (outcome.changed) recompute(false);
    statusMessage.value =
      pendingStory > 0
        ? {
            text: `${outcome.message} ${t('accept.batch.skippedStory', { count: pendingStory })}`,
          }
        : { text: outcome.message };
  } catch (error) {
    statusMessage.value = msg('msg.batchFailed', {
      error: error instanceof Error ? error.message : String(error),
    });
  } finally {
    busy.value = false;
  }
}

function handleKeepAll(): void {
  const result = diff.value;
  if (!result || result.chunks.length === 0) return;
  keptLeft.value = new Set(result.chunks.map((chunk) => chunk.id));
  statusMessage.value = msg('msg.keptAll', { count: result.chunks.length });
}

async function openFile(side: 'left' | 'right', file: File | null | undefined): Promise<void> {
  if (!file) return;
  if (!file.name.toLowerCase().endsWith('.docx')) {
    statusMessage.value = msg('msg.onlyDocx');
    return;
  }
  try {
    const bytes = await file.arrayBuffer();
    const [{ inspectReview }, { readParagraphFormats }] = await Promise.all([
      import('./docx/review'),
      import('./docx/format'),
    ]);
    const meta = inspectReview(bytes);
    const hasRevisions = meta.revisions > 0;
    const formats = hasRevisions ? null : readParagraphFormats(bytes);
    if (side === 'left') {
      leftBytes.value = bytes;
      leftName.value = file.name;
      leftEditor.value = null;
      docKeys.left += 1;
      formatMaps.left = formats;
      reviewMeta.left = meta;
    } else {
      rightBytes.value = bytes;
      rightName.value = file.name;
      rightEditor.value = null;
      docKeys.right += 1;
      formatMaps.right = formats;
      reviewMeta.right = meta;
    }
    diff.value = null;
    activeId.value = null;
    cardOpen.value = false;
    keptLeft.value = new Set();
    statusMessage.value = msg('msg.loaded', {
      side: msg(side === 'left' ? 'msg.side.left' : 'msg.side.right'),
      name: file.name,
      note: hasRevisions ? msg('msg.revisionNote') : '',
    });
  } catch (error) {
    statusMessage.value = msg('msg.readFailed', {
      error: error instanceof Error ? error.message : String(error),
    });
  }
}

async function handleExport(): Promise<void> {
  const left = leftEditor.value;
  if (!left) {
    statusMessage.value = msg('msg.needLeft');
    return;
  }
  busy.value = true;
  try {
    const saved = await left.save();
    const { inspectReview, stripRevisions } = await import('./docx/review');
    const cleaned = stripRevisions(saved);
    const bytes = cleaned.bytes;
    const blob = new Blob([bytes.slice().buffer], { type: DOCX_MIME });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = leftName.value
      ? `${leftName.value.replace(/\.docx$/i, '')}-${t('export.suffix')}.docx`
      : `${t('export.defaultName')}.docx`;
    link.click();
    URL.revokeObjectURL(url);
    const meta = inspectReview(bytes);
    reviewMeta.left = meta;
    const notes: string[] = [];
    notes.push(
      cleaned.removed > 0
        ? t('note.revisionsAccepted', { count: cleaned.removed })
        : t('note.noRevisions'),
    );
    if (cleaned.structural > 0) notes.push(t('note.structural', { count: cleaned.structural }));
    if (cleaned.error) notes.push(t('note.cleanFailed', { error: cleaned.error }));
    if (meta.revisions > 0) notes.push(t('note.remaining', { count: meta.revisions }));
    if (meta.comments > 0) notes.push(t('note.comments', { count: meta.comments }));
    statusMessage.value = { text: t('msg.exported', { notes: notes.join(t('note.sep')) }) };
  } catch (error) {
    statusMessage.value = msg('msg.exportFailed', {
      error: error instanceof Error ? error.message : String(error),
    });
  } finally {
    busy.value = false;
  }
}

function handleExportReport(): void {
  const result = diff.value;
  if (!result || result.chunks.length === 0) {
    statusMessage.value = msg('msg.reportEmpty');
    return;
  }
  const html = buildDiffReport({
    result,
    leftName: leftName.value,
    rightName: rightName.value,
    rules: { ...rules },
    kept: keptLeft.value,
    generatedAt: new Date(),
  });
  const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = diffReportFileName(leftName.value);
  link.click();
  URL.revokeObjectURL(url);
  statusMessage.value = msg('msg.reportExported');
}

function onFileInput(side: 'left' | 'right', event: Event): void {
  const input = event.target as HTMLInputElement;
  void openFile(side, input.files?.[0]);
  input.value = '';
}

function onCompanyInput(event: Event): void {
  const input = event.target as HTMLInputElement;
  companyText.value = input.value;
  rules.companyKeywords = input.value
    .split(/[,，;；\s]+/)
    .map((word) => word.trim())
    .filter(Boolean);
}

function scrollContainerOf(side: 'left' | 'right'): HTMLElement | null {
  return findScrollContainer(side === 'left' ? leftPaneEl.value : rightPaneEl.value);
}

async function switchPane(side: 'left' | 'right'): Promise<void> {
  if (side === activePane.value) return;
  const current = scrollContainerOf(activePane.value);
  if (current) paneScroll[activePane.value] = current.scrollTop;
  activePane.value = side;
  await nextTick();
  requestAnimationFrame(() => {
    const target = scrollContainerOf(side);
    if (target && paneScroll[side] > 0) target.scrollTop = paneScroll[side];
  });
}
</script>

<template>
  <div class="app">
    <header class="app-header">
      <div class="brand">
        <h1>{{ t('app.title') }}</h1>
        <p>{{ t('app.subtitle') }}</p>
      </div>
      <div class="file-bar">
        <label class="file-button">
          {{ t('file.openLeft') }}
          <input type="file" accept=".docx" @change="onFileInput('left', $event)" />
        </label>
        <label class="file-button">
          {{ t('file.openRight') }}
          <input type="file" accept=".docx" @change="onFileInput('right', $event)" />
        </label>
        <button class="primary" :disabled="!leftEditor || busy" @click="handleExport()">
          {{ t('file.exportLeft') }}
        </button>
        <div class="lang-switch" role="group" :aria-label="t('app.langTitle')">
          <button
            v-for="code in LANGS"
            :key="code"
            :class="lang === code ? 'lang-btn lang-btn--active' : 'lang-btn'"
            :aria-pressed="lang === code"
            :title="t('app.langTitle')"
            @click="setLang(code)"
          >
            {{ code === 'zh' ? '中文' : 'EN' }}
          </button>
        </div>
      </div>
    </header>

    <div class="toolbar">
      <div class="stats">
        <span class="chip chip--modified">
          {{ t('stats.modified', { count: stats?.modified ?? 0 }) }}
        </span>
        <span class="chip chip--added">{{ t('stats.added', { count: stats?.added ?? 0 }) }}</span>
        <span class="chip chip--deleted">
          {{ t('stats.deleted', { count: stats?.deleted ?? 0 }) }}
        </span>
        <span class="chip chip--format">
          {{ t('stats.formatted', { count: stats?.formatted ?? 0 }) }}
        </span>
        <span class="chip">{{ t('stats.total', { count: stats?.total ?? 0 }) }}</span>
        <span class="chip chip--muted">{{ t('stats.groups', { count: stats?.groups ?? 0 }) }}</span>
        <span v-if="keptLeft.size > 0" class="chip chip--kept">
          {{ t('stats.kept', { count: keptLeft.size }) }}
        </span>
      </div>

      <div class="nav-group">
        <button :disabled="!diff || diff.chunks.length === 0" @click="step(-1)">
          {{ t('nav.prev') }}
        </button>
        <span class="nav-count">
          {{ diff && activeIndex >= 0 ? `${activeIndex + 1} / ${diff.chunks.length}` : t('nav.placeholder') }}
        </span>
        <button :disabled="!diff || diff.chunks.length === 0" @click="step(1)">
          {{ t('nav.next') }}
        </button>
      </div>

      <div class="action-group">
        <button class="primary" :disabled="!activeChunk || busy" @click="handleAcceptRight()">
          {{ t('action.accept') }}
        </button>
        <button
          :disabled="!diff || diff.chunks.length === 0 || busy"
          :title="t('action.acceptAllTitle')"
          @click="handleAcceptAll()"
        >
          {{ t('action.acceptAll') }}
        </button>
        <button :disabled="!activeChunk || busy" @click="handleKeepLeft">
          {{ t('action.keep') }}
        </button>
        <button
          :disabled="!diff || diff.chunks.length === 0 || busy"
          :title="t('action.keepAllTitle')"
          @click="handleKeepAll"
        >
          {{ t('action.keepAll') }}
        </button>
        <button :disabled="!leftEditor || !rightEditor" @click="recompute(true)">
          {{ t('action.recompute') }}
        </button>
        <button :disabled="!diff || diff.chunks.length === 0 || busy" @click="handleExportReport">
          {{ t('action.report') }}
        </button>
      </div>

      <div class="rules">
        <label>
          <input type="checkbox" v-model="rules.whitespace" />
          {{ t('rules.whitespace') }}
        </label>
        <label>
          <input type="checkbox" v-model="rules.fullwidth" />
          {{ t('rules.fullwidth') }}
        </label>
        <label>
          <input type="checkbox" v-model="rules.dates" />
          {{ t('rules.dates') }}
        </label>
        <label>
          <input type="checkbox" v-model="rules.companyNames" />
          {{ t('rules.companyNames') }}
        </label>
        <input
          class="company-input"
          :placeholder="t('rules.companyPlaceholder')"
          :value="companyText"
          @input="onCompanyInput"
        />
        <label>
          <input type="checkbox" v-model="includeHeadersFooters" />
          {{ t('rules.headersFooters') }}
        </label>
      </div>
    </div>

    <div
      v-if="activeChunk"
      :class="`detail-bar detail-bar--${activeChunk.kind}`"
      aria-live="polite"
    >
      <span class="detail-kind">{{ activeLabel }}</span>
      <div class="detail-texts">
        <span v-if="activeChunk.left" class="detail-left">
          <em>{{ t('detail.left') }}</em> {{ snippet(activeChunk.left.text) }}
        </span>
        <span v-if="activeChunk.right" class="detail-right">
          <em>{{ t('detail.right') }}</em> {{ snippet(activeChunk.right.text) }}
        </span>
        <span v-if="activeChunk.formatChanged" class="detail-format">
          {{ t('detail.formatWith', { summary: activeChunk.formatSummary || t('detail.formatFallback') }) }}
        </span>
      </div>
    </div>

    <div class="mobile-pane-tabs" role="group" :aria-label="t('mobile.tabsTitle')">
      <button
        :class="activePane === 'left' ? 'active' : ''"
        :aria-pressed="activePane === 'left'"
        @click="switchPane('left')"
      >
        {{ t('mobile.left') }}
      </button>
      <button
        :class="activePane === 'right' ? 'active' : ''"
        :aria-pressed="activePane === 'right'"
        @click="switchPane('right')"
      >
        {{ t('mobile.right') }}
      </button>
    </div>

    <main :class="`panes panes--mobile-${activePane}`">
      <div v-if="!PaneEditor" class="panes-fallback">{{ t('pane.editorLoading') }}</div>
      <template v-else>
        <component
          :is="PaneEditor"
          side="left"
          :title="t('pane.leftTitle')"
          :hint="t('pane.leftHint')"
          :file-name="leftName"
          :bytes="leftBytes"
          :document-key="docKeys.left"
          :review-meta="reviewMeta.left"
          @instance="leftEditor = $event"
          @changed="scheduleRecompute"
          @pane-el="leftPaneEl = $event"
          @pointerdown="onPanePointerDown('left', $event)"
          @click="onPaneClick('left', $event)"
        />
        <component
          :is="PaneEditor"
          side="right"
          :title="t('pane.rightTitle')"
          :hint="t('pane.rightHint')"
          :file-name="rightName"
          :bytes="rightBytes"
          :document-key="docKeys.right"
          :review-meta="reviewMeta.right"
          @instance="rightEditor = $event"
          @changed="scheduleRecompute"
          @pane-el="rightPaneEl = $event"
          @pointerdown="onPanePointerDown('right', $event)"
          @click="onPaneClick('right', $event)"
        />
      </template>
    </main>

    <aside
      v-for="card in cardViews"
      :key="card.side"
      :class="`diff-card diff-card--${card.side}`"
      :style="{ top: `${card.rect.top}px`, left: `${card.rect.left}px`, width: `${card.rect.width}px` }"
      role="note"
    >
      <header class="diff-card__head">
        <span class="diff-card__side">{{ t(card.side === 'left' ? 'detail.left' : 'detail.right') }}</span>
        <span class="diff-card__kind">{{ activeLabel }}</span>
        <button
          class="diff-card__close"
          :title="t('card.close')"
          :aria-label="t('card.close')"
          @click="cardOpen = false"
        >
          ×
        </button>
      </header>
      <p v-if="!card.present" class="diff-card__empty">{{ t('card.absent') }}</p>
      <p v-else-if="card.segments.length === 0" class="diff-card__empty">{{ t('detail.empty') }}</p>
      <p v-else class="diff-card__text">
        <span
          v-for="(segment, index) in card.segments"
          :key="index"
          :class="[
            'diff-card__seg',
            segment.changed ? 'diff-card__seg--changed' : '',
            segment.sensitive ? 'diff-card__seg--sensitive' : '',
          ]"
        >{{ segment.text }}</span>
      </p>
      <p v-if="activeChunk?.formatChanged" class="diff-card__format">
        {{ t('detail.formatWith', { summary: activeChunk.formatSummary || t('detail.formatFallback') }) }}
      </p>
    </aside>

    <footer class="status-bar">
      <span class="status-message" role="status" aria-live="polite">{{ message }}</span>
      <span class="status-meta">
        {{ t('status.paragraphs', {
          left: paragraphCounts.left,
          right: paragraphCounts.right,
          state: syncEnabled ? t('status.syncOn') : t('status.syncOff'),
        }) }}
      </span>
    </footer>
  </div>
</template>
