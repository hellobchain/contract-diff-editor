import type { DocxEditorInstance } from '@docx-editor.dev/core';
import type { FormatMap } from '../docx/formatCompare';
import type { ParaIdMap } from '../docx/paraIds';
import type { ReviewMeta } from '../docx/review';
import type { Side } from '../diff/locate';
import { DEFAULT_RULES, type IgnoreRules } from '../diff/normalize';
import type { ScrollSyncHandle } from '../diff/scrollSync';
import type { DiffResult } from '../diff/types';
import { getLang, type Lang } from '../i18n';
import { msg, type StatusMessage } from '../i18nMessage';

/** Everything the chrome renders. Mutated in place; call `notify()` after a change. */
export interface AppState {
  lang: Lang;
  leftBytes: ArrayBuffer | null;
  rightBytes: ArrayBuffer | null;
  leftName: string | null;
  rightName: string | null;
  leftEditor: DocxEditorInstance | null;
  rightEditor: DocxEditorInstance | null;
  leftReady: boolean;
  rightReady: boolean;
  editorModuleReady: boolean;
  rules: IgnoreRules;
  companyText: string;
  diff: DiffResult | null;
  activeId: string | null;
  keptLeft: Set<string>;
  statusMessage: StatusMessage;
  busy: boolean;
  paragraphCounts: { left: number; right: number };
  syncEnabled: boolean;
  includeHeadersFooters: boolean;
  activePane: Side;
  reviewMeta: { left: ReviewMeta | null; right: ReviewMeta | null };
  cardOpen: boolean;
}

export const state: AppState = {
  lang: getLang(),
  leftBytes: null,
  rightBytes: null,
  leftName: null,
  rightName: null,
  leftEditor: null,
  rightEditor: null,
  leftReady: false,
  rightReady: false,
  editorModuleReady: false,
  rules: { ...DEFAULT_RULES },
  companyText: '',
  diff: null,
  activeId: null,
  keptLeft: new Set(),
  statusMessage: msg('msg.initial'),
  busy: false,
  paragraphCounts: { left: 0, right: 0 },
  syncEnabled: false,
  includeHeadersFooters: false,
  activePane: 'left',
  reviewMeta: { left: null, right: null },
  cardOpen: false,
};

/** Bookkeeping that never reaches the DOM directly. */
export const runtime = {
  paraIdMaps: { left: new Map<string, string>(), right: new Map<string, string>() } as {
    left: ParaIdMap;
    right: ParaIdMap;
  },
  formatMaps: { left: null, right: null } as { left: FormatMap | null; right: FormatMap | null },
  paneEls: { left: null, right: null } as { left: HTMLElement | null; right: HTMLElement | null },
  paneScroll: { left: 0, right: 0 },
  syncHandle: null as ScrollSyncHandle | null,
  debounceTimer: 0,
  cardFrame: 0,
  pressedBlockId: null as { side: Side; blockId: string } | null,
};

const listeners = new Set<() => void>();

export function subscribe(listener: () => void): () => void {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}

/** Re-renders the chrome after a state change. */
export function notify(): void {
  for (const listener of listeners) listener();
}
