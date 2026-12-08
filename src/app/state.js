import { DEFAULT_RULES } from '../diff/normalize.js';
import { msg } from '../i18nMessage.js';

/** Everything the chrome renders. Mutated in place; call `notify()` after a change. */

/** Bookkeeping that never reaches the DOM directly. */

export function createStore(lang, options = {}) {
  const state = {
    /** Document shell: 'compare' (dual-pane diff, current behaviour) or 'edit' (single-doc editing). */
    mode: options.mode ?? 'compare',
    /** Where the diff comes from: 'local' (built-in engine) or 'remote' (third-party /diff endpoint). */
    diffMode: options.diffMode ?? 'local',
    /** When set, edits are written back into this record's own directory (there is no shared side store). */
    recordId: options.recordId ?? null,
    lang,
    leftBytes: null,
    rightBytes: null,
    originalBytes: { left: null, right: null },
    /** Per-side base the editor loaded + last-known-free from the server: the optimistic-lock
     * `expect` sent on save. Only maintained in edit mode, where the same document is shared
     * across sessions. */
    baseBytes: { left: null, right: null },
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
    /** Live comment lists (`{ id, author, text, parentId, paraId, ... }[]` or null when unloaded). */
    comments: { left: null, right: null },
    /** App-side resolved ids per side (there is no resolved flag in the OOXML comment model). */
    commentResolved: { left: new Set(), right: new Set() },
    dirty: { left: false, right: false },
    cardOpen: false,
  };

  const runtime = {
    paraIdMaps: { left: new Map(), right: new Map() },
    formatMaps: { left: null, right: null },
    paneEls: { left: null, right: null },
    paneScroll: { left: 0, right: 0 },
    syncHandle: null,
    debounceTimer: 0,
    autosaveTimers: { left: 0, right: 0 },
    cardFrame: 0,
    pressedBlockId: null,
    /** Monotonic token; guards stale remote diffs from overwriting newer open/rule state. */
    diffToken: 0,
    /** Per-side monotonic token; keeps an older loadRecordBytes from overwriting a newer open. */
    loadToken: { left: 0, right: 0 },
    /** The pane the formatting panel targets; updated on pointer-down inside a pane. */
    fmtTarget: 'left',
  };

  const listeners = new Set();

  return {
    state,
    runtime,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    notify() {
      for (const listener of listeners) listener();
    },
  };
}
