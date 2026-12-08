import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createI18n } from '../i18n.js';
import { createActions } from './actions.js';
import { createHooks } from './hooks.js';
import { createStore } from './state.js';
import { createScrollSync } from './sync.js';

// The actions module uses window.setTimeout/clearTimeout; provide a minimal global in
// the node test environment.
globalThis.window = globalThis;

vi.mock('./docApi', () => ({
  createDocApi: () => ({ convert: vi.fn() }),
}));
vi.mock('./recordApi', () => ({
  createRecordApi: () => ({}),
}));

function makeContext(mode) {
  const i18n = createI18n({ lang: 'zh', storageKey: null });
  const store = createStore(i18n.getLang(), mode ? { mode } : {});
  const hooks = createHooks();
  return {
    state: store.state,
    runtime: store.runtime,
    i18n,
    hooks,
    subscribe: store.subscribe,
    notify: store.notify,
    capabilities: {},
  };
}

describe('edit mode state', () => {
  it('defaults to compare when mode is omitted', () => {
    const ctx = makeContext();
    expect(ctx.state.mode).toBe('compare');
  });

  it('honours mode edit when passed to createStore', () => {
    const ctx = makeContext('edit');
    expect(ctx.state.mode).toBe('edit');
  });
});

describe('edit mode recompute', () => {
  let ctx;
  let actions;

  beforeEach(() => {
    vi.useFakeTimers();
    ctx = makeContext('edit');
    actions = createActions(ctx, createScrollSync(ctx));
  });

  afterEach(() => {
    vi.useRealTimers();
    actions.dispose();
  });

  it('skips diffing and clears any stale diff', () => {
    ctx.state.diff = { chunks: [], stats: {} };
    ctx.state.similarity = 0.5;

    actions.recompute(false);

    expect(ctx.state.diff).toBeNull();
    expect(ctx.state.similarity).toBeNull();
    expect(ctx.runtime.paraIdMaps.left.size).toBe(0);
    expect(ctx.runtime.paraIdMaps.right.size).toBe(0);
  });

  it('does not require both editors in edit mode', () => {
    // A single-document session has no right editor; recompute must not throw.
    ctx.state.leftEditor = { save: vi.fn().mockResolvedValue(new ArrayBuffer(8)) };
    expect(() => actions.recompute(false)).not.toThrow();
    expect(ctx.state.diff).toBeNull();
  });
});