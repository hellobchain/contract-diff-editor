import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createI18n } from '../i18n.js';
import { renderMessage } from '../i18nMessage.js';
import { createActions } from './actions.js';
import { createHooks } from './hooks.js';
import { createScrollSync } from './sync.js';
import { createStore } from './state.js';

globalThis.window = globalThis;

vi.mock('./docApi', () => ({
  createDocApi: () => ({ convert: vi.fn() }),
}));
vi.mock('./recordApi', () => ({
  createRecordApi: () => ({}),
}));

function makeContext(mode = 'edit') {
  const i18n = createI18n({ lang: 'zh', storageKey: null });
  const store = createStore(i18n.getLang(), { mode });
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

describe('format action', () => {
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

  it('builds and executes a command against the target editor', () => {
    const exec = vi.fn().mockReturnValue({ ok: true, changed: true });
    ctx.state.leftEditor = { exec };
    ctx.runtime.fmtTarget = 'left';

    actions.format({ fontSizePt: 16 });

    expect(exec).toHaveBeenCalledWith({
      type: 'applyFormatting',
      marks: { fontSizePt: 16 },
    });
    expect(ctx.state.dirty.left).toBe(true);
  });

  it('no-ops without an editor', () => {
    const exec = vi.fn();
    ctx.state.leftEditor = null;
    expect(() => actions.format({ toggle: 'bold' })).not.toThrow();
    expect(exec).not.toHaveBeenCalled();
  });

  it('targets the right pane from fmtTarget', () => {
    const rightExec = vi.fn().mockReturnValue({ ok: true, changed: true });
    ctx.state.leftEditor = { exec: vi.fn().mockReturnValue({ ok: true, changed: true }) };
    ctx.state.rightEditor = { exec: rightExec };
    ctx.runtime.fmtTarget = 'right';

    actions.format({ align: 'center' });

    expect(rightExec).toHaveBeenCalledWith({ type: 'setAlignment', align: 'center' });
  });

  it('logs a status message when exec rejects', () => {
    const exec = vi.fn().mockReturnValue({ ok: false, code: 'X1', reason: 'nope' });
    ctx.state.leftEditor = { exec };
    ctx.runtime.fmtTarget = 'left';

    actions.format({ list: 'bullet' });

    expect(renderMessage(ctx.state.statusMessage, ctx.i18n.t)).toContain('nope');
  });
});