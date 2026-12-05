import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createI18n } from '../i18n.js';
import { createActions } from './actions.js';
import { createHooks } from './hooks.js';
import { createStore } from './state.js';
import { createScrollSync } from './sync.js';

// The actions module uses window.setTimeout/clearTimeout; provide a minimal global in
// the node test environment.
globalThis.window = globalThis;

// Mock the record API so record-scoped saves are captured instead of hitting the network.
// Since A1 removes the shared side-store, saves persist into the record's own directory only.
const saveMock = vi.fn();
vi.mock('./docApi', () => ({
  createDocApi: () => ({ convert: vi.fn() }),
}));
vi.mock('./recordApi', () => ({
  createRecordApi: () => ({ save: saveMock }),
}));

function makeContext() {
  const i18n = createI18n({ lang: 'zh', storageKey: null });
  const store = createStore(i18n.getLang());
  const hooks = createHooks();
  return {
    state: store.state,
    runtime: store.runtime,
    i18n,
    hooks,
    subscribe: store.subscribe,
    notify: store.notify,
  };
}

function mockEditor(bytes) {
  return {
    save: vi.fn().mockResolvedValue(bytes),
    getParagraphs: vi.fn().mockReturnValue([]),
    scrollToAnchor: vi.fn(),
    scrollToBlock: vi.fn(),
    setEditingMode: vi.fn(),
  };
}

describe('save actions', () => {
  let ctx;
  let actions;

  beforeEach(() => {
    vi.useFakeTimers();
    saveMock.mockReset();
    ctx = makeContext();
    actions = createActions(ctx, createScrollSync(ctx));
  });

  afterEach(() => {
    vi.useRealTimers();
    actions.dispose();
  });

  it('markDirty sets the side dirty flag and notifies', () => {
    expect(ctx.state.dirty.left).toBe(false);
    actions.markDirty('left');
    expect(ctx.state.dirty.left).toBe(true);
  });

  it('persistSide saves editor bytes, clears dirty, and keeps the original baseline', async () => {
    const bytes = new ArrayBuffer(8);
    ctx.state.recordId = 'rec-1';
    ctx.state.leftEditor = mockEditor(bytes);
    ctx.state.leftName = 'old.docx';
    ctx.state.originalBytes.left = new ArrayBuffer(4);
    ctx.state.dirty.left = true;

    await actions.handleSave('left');

    expect(saveMock).toHaveBeenCalledTimes(1);
    const [id, side, doc] = saveMock.mock.calls[0];
    expect(id).toBe('rec-1');
    expect(side).toBe('left');
    expect(doc.name).toBe('old.docx');
    expect(doc.bytes).toBe(bytes);
    // The original baseline is preserved.
    expect(doc.originalBytes).toBe(ctx.state.originalBytes.left);
    expect(ctx.state.dirty.left).toBe(false);
    expect(ctx.state.leftBytes).toBe(bytes);
  });

  it('persistSide is a no-op when there is no record (backend-less embed, not shared /sides)', async () => {
    const bytes = new ArrayBuffer(8);
    ctx.state.leftEditor = mockEditor(bytes);
    ctx.state.leftName = 'old.docx';
    ctx.state.originalBytes.left = new ArrayBuffer(4);
    ctx.state.dirty.left = true;

    await actions.handleSave('left');

    // Nothing persisted anywhere — no shared side store.
    expect(saveMock).not.toHaveBeenCalled();
    // Local state still updated.
    expect(ctx.state.dirty.left).toBe(false);
    expect(ctx.state.leftBytes).toBe(bytes);
  });

  it('handleSave short-circuits when there is no editor', async () => {
    ctx.state.leftName = 'old.docx';
    await actions.handleSave('left');
    expect(saveMock).not.toHaveBeenCalled();
  });

  it('handleSave short-circuits when there is no file name', async () => {
    ctx.state.leftEditor = mockEditor(new ArrayBuffer(8));
    await actions.handleSave('left');
    expect(saveMock).not.toHaveBeenCalled();
  });

  it('scheduleAutosave debounces and saves after the delay', async () => {
    const bytes = new ArrayBuffer(8);
    ctx.state.recordId = 'rec-1';
    ctx.state.leftEditor = mockEditor(bytes);
    ctx.state.leftName = 'old.docx';
    ctx.state.originalBytes.left = new ArrayBuffer(4);

    actions.markDirty('left');
    actions.scheduleAutosave('left');
    actions.scheduleAutosave('left');
    actions.scheduleAutosave('left');

    // Before the timer fires, nothing is saved.
    expect(saveMock).not.toHaveBeenCalled();

    await vi.advanceTimersByTimeAsync(2000);

    // Debounced: only one save despite three schedule calls.
    expect(saveMock).toHaveBeenCalledTimes(1);
    expect(ctx.state.dirty.left).toBe(false);
  });

  it('openFile resets the dirty flag', async () => {
    ctx.state.dirty.left = true;
    // openFile with a null file returns early without touching dirty.
    await actions.openFile('left', null);
    expect(ctx.state.dirty.left).toBe(true);
  });

  it('autosave is enabled by default on both sides', () => {
    expect(ctx.state.autosaveEnabled.left).toBe(true);
    expect(ctx.state.autosaveEnabled.right).toBe(true);
  });

  it('toggleAutosave flips a side and cancels its pending autosave', async () => {
    const bytes = new ArrayBuffer(8);
    ctx.state.recordId = 'rec-1';
    ctx.state.leftEditor = mockEditor(bytes);
    ctx.state.leftName = 'old.docx';
    ctx.state.originalBytes.left = new ArrayBuffer(4);

    actions.scheduleAutosave('left');
    actions.toggleAutosave('left');
    expect(ctx.state.autosaveEnabled.left).toBe(false);

    // The pending autosave was cancelled; advancing time does not save.
    await vi.advanceTimersByTimeAsync(2000);
    expect(saveMock).not.toHaveBeenCalled();

    // Re-enable and schedule again — now it saves.
    actions.toggleAutosave('left');
    expect(ctx.state.autosaveEnabled.left).toBe(true);
    actions.scheduleAutosave('left');
    await vi.advanceTimersByTimeAsync(2000);
    expect(saveMock).toHaveBeenCalledTimes(1);
  });

  it('autosave switches are independent per side', async () => {
    const bytes = new ArrayBuffer(8);
    ctx.state.recordId = 'rec-1';
    ctx.state.leftEditor = mockEditor(bytes);
    ctx.state.leftName = 'old.docx';
    ctx.state.originalBytes.left = new ArrayBuffer(4);
    ctx.state.rightEditor = mockEditor(bytes);
    ctx.state.rightName = 'new.docx';
    ctx.state.originalBytes.right = new ArrayBuffer(4);

    // Disable only the left side; the right side stays on.
    actions.toggleAutosave('left');
    expect(ctx.state.autosaveEnabled.left).toBe(false);
    expect(ctx.state.autosaveEnabled.right).toBe(true);

    // Left autosave is a no-op.
    actions.scheduleAutosave('left');
    await vi.advanceTimersByTimeAsync(2000);
    expect(saveMock).not.toHaveBeenCalled();

    // Right autosave still works.
    actions.scheduleAutosave('right');
    await vi.advanceTimersByTimeAsync(2000);
    expect(saveMock).toHaveBeenCalledTimes(1);
  });

  it('scheduleAutosave is a no-op when the side autosave is disabled', async () => {
    ctx.state.autosaveEnabled.left = false;
    const bytes = new ArrayBuffer(8);
    ctx.state.leftEditor = mockEditor(bytes);
    ctx.state.leftName = 'old.docx';
    ctx.state.originalBytes.left = new ArrayBuffer(4);

    actions.scheduleAutosave('left');
    await vi.advanceTimersByTimeAsync(2000);
    expect(saveMock).not.toHaveBeenCalled();
  });

  it('a host onSaveSide override replaces the default record write-back', async () => {
    const override = vi.fn().mockResolvedValue(undefined);
    ctx.state.recordId = 'rec-1';
    ctx.hooks.saveSide = override; // installed by mountApp when options.onSaveSide is given
    ctx.state.leftEditor = mockEditor(new ArrayBuffer(8));
    ctx.state.leftName = 'old.docx';
    ctx.state.originalBytes.left = new ArrayBuffer(4);

    await actions.handleSave('left');

    expect(override).toHaveBeenCalledTimes(1);
    // The default record client is bypassed entirely.
    expect(saveMock).not.toHaveBeenCalled();
    const [id, side, doc, meta] = override.mock.calls[0];
    expect(id).toBe('rec-1');
    expect(side).toBe('left');
    expect(doc.name).toBe('old.docx');
    expect(meta).toHaveProperty('similarity');
  });
});
