import { DEFAULT_RULES } from '../diff/normalize.js';
import { msg } from '../i18nMessage.js';

/** Everything the chrome renders. Mutated in place; call `notify()` after a change. */

/** Bookkeeping that never reaches the DOM directly. */

export function createStore(lang) {
  const state = {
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

  const runtime = {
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
