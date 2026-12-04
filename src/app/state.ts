import type { DocxEditorInstance } from '@docx-editor.dev/core';
import type { FormatMap } from '../docx/formatCompare';
import type { ParaIdMap } from '../docx/paraIds';
import type { ReviewMeta } from '../docx/review';
import type { Side } from '../diff/locate';
import { DEFAULT_RULES, type IgnoreRules } from '../diff/normalize';
import type { ScrollSyncHandle } from '../diff/scrollSync';
import type { Similarity } from '../diff/similarity';
import type { DiffResult } from '../diff/types';
import type { Lang } from '../i18n';
import { msg, type StatusMessage } from '../i18nMessage';

/** Everything the chrome renders. Mutated in place; call `notify()` after a change. */
export interface AppState {
  lang: Lang;
  leftBytes: ArrayBuffer | null;
  rightBytes: ArrayBuffer | null;
  /** The bytes as first opened, before any in-session resolution; the diff baseline for export. */
  originalBytes: { left: ArrayBuffer | null; right: ArrayBuffer | null };
  leftName: string | null;
  rightName: string | null;
  leftEditor: DocxEditorInstance | null;
  rightEditor: DocxEditorInstance | null;
  leftReady: boolean;
  rightReady: boolean;
  /** Per-side editing switch; a side in view mode rejects every write. */
  editMode: { left: boolean; right: boolean };
  /** Per-side track-changes switch; when on, edits are recorded as revisions. */
  trackChanges: { left: boolean; right: boolean };
  /** Whether the panes follow each other's scrolling. */
  syncScroll: boolean;
  /** Whether each side auto-saves edits after a debounce. */
  autosaveEnabled: { left: boolean; right: boolean };
  editorModuleReady: boolean;
  rules: IgnoreRules;
  companyText: string;
  diff: DiffResult | null;
  similarity: Similarity | null;
  activeId: string | null;
  keptLeft: Set<string>;
  statusMessage: StatusMessage;
  busy: boolean;
  paragraphCounts: { left: number; right: number };
  syncEnabled: boolean;
  includeHeadersFooters: boolean;
  activePane: Side;
  reviewMeta: { left: ReviewMeta | null; right: ReviewMeta | null };
  /** Index of the currently selected revision for per-side navigation. */
  reviewIndex: { left: number; right: number };
  /** Whether each side has unsaved edits since the last save. */
  dirty: { left: boolean; right: boolean };
  cardOpen: boolean;
}

/** Bookkeeping that never reaches the DOM directly. */
export interface AppRuntime {
  paraIdMaps: { left: ParaIdMap; right: ParaIdMap };
  formatMaps: { left: FormatMap | null; right: FormatMap | null };
  paneEls: { left: HTMLElement | null; right: HTMLElement | null };
  paneScroll: { left: number; right: number };
  syncHandle: ScrollSyncHandle | null;
  debounceTimer: number;
  autosaveTimer: number;
  cardFrame: number;
  pressedBlockId: { side: Side; blockId: string } | null;
}

export interface AppStore {
  state: AppState;
  runtime: AppRuntime;
  subscribe(listener: () => void): () => void;
  /** Re-renders the chrome after a state change. */
  notify(): void;
}

export function createStore(lang: Lang): AppStore {
  const state: AppState = {
    lang,
    leftBytes: null,
    rightBytes: null,
    originalBytes: { left: null, right: null },
    leftName: null,
    rightName: null,
    leftEditor: null,
    rightEditor: null,
    leftReady: false,
    rightReady: false,
    editMode: { left: true, right: true },
    trackChanges: { left: true, right: true },
    syncScroll: true,
    autosaveEnabled: { left: true, right: true },
    editorModuleReady: false,
    rules: { ...DEFAULT_RULES },
    companyText: '',
    diff: null,
    similarity: null,
    activeId: null,
    keptLeft: new Set(),
    statusMessage: msg('msg.initial'),
    busy: false,
    paragraphCounts: { left: 0, right: 0 },
    syncEnabled: false,
    includeHeadersFooters: false,
    activePane: 'left',
    reviewMeta: { left: null, right: null },
    reviewIndex: { left: 0, right: 0 },
    dirty: { left: false, right: false },
    cardOpen: false,
  };

  const runtime: AppRuntime = {
    paraIdMaps: { left: new Map(), right: new Map() },
    formatMaps: { left: null, right: null },
    paneEls: { left: null, right: null },
    paneScroll: { left: 0, right: 0 },
    syncHandle: null,
    debounceTimer: 0,
    autosaveTimer: 0,
    cardFrame: 0,
    pressedBlockId: null,
  };

  const listeners = new Set<() => void>();

  return {
    state,
    runtime,
    subscribe(listener: () => void): () => void {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    notify(): void {
      for (const listener of listeners) listener();
    },
  };
}
