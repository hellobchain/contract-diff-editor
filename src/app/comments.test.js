import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createI18n } from '../i18n.js';
import { renderMessage } from '../i18nMessage.js';
import { createActions } from './actions.js';
import { createHooks } from './hooks.js';
import { createScrollSync } from './sync.js';
import { createStore } from './state.js';

globalThis.window = globalThis;

const commentsModule = {
  listComments: vi.fn(() => [{ id: '1', author: 'A', text: '你好', parentId: null, paraId: 'pd-1' }]),
  addComment: vi.fn((bytes) => bytes),
  replyComment: vi.fn((bytes) => bytes),
  deleteComment: vi.fn((bytes) => bytes),
  resolveComment: vi.fn((bytes) => bytes),
};
const reviewModule = {
  inspectReview: vi.fn(() => ({ revisions: 0, comments: 1 })),
};

vi.mock('../docx/comments', () => commentsModule);
vi.mock('../docx/review', () => reviewModule);
vi.mock('./docApi', () => ({ createDocApi: () => ({ convert: vi.fn() }) }));
vi.mock('./recordApi', () => ({ createRecordApi: () => ({ save: vi.fn().mockResolvedValue(undefined) }) }));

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
    capabilities: { editable: true },
  };
}

describe('comment actions', () => {
  let ctx;
  let actions;
  let editor;

  beforeEach(() => {
    vi.useFakeTimers();
    vi.clearAllMocks();
    ctx = makeContext('edit');
    const docBytes = new Uint8Array([1, 2, 3]);
    editor = {
      save: vi.fn().mockResolvedValue(docBytes),
      getSelectionRange: vi.fn(),
      scrollToAnchor: vi.fn(),
      scrollToBlock: vi.fn(),
    };
    ctx.state.leftEditor = editor;
    ctx.runtime.paraIdMaps.left.set('blk-1', 'pd-1');
    ctx.hooks.loadDocument = vi.fn().mockResolvedValue(undefined);
    actions = createActions(ctx, createScrollSync(ctx));
  });

  afterEach(() => {
    vi.useRealTimers();
    actions.dispose();
  });

  it('addComment adds a comment anchored to the selection and reloads', async () => {
    editor.getSelectionRange.mockReturnValue({
      anchor: { blockId: 'blk-1', offset: 0 },
      head: { blockId: 'blk-1', offset: 2 },
    });

    await actions.addComment('left', '你好');

    expect(commentsModule.addComment).toHaveBeenCalledWith(
      expect.any(Uint8Array),
      expect.objectContaining({ paraId: 'pd-1' }),
    );
    expect(ctx.hooks.loadDocument).toHaveBeenCalledWith('left', expect.any(Uint8Array));
    expect(ctx.state.comments.left).toEqual([
      { id: '1', author: 'A', text: '你好', parentId: null, paraId: 'pd-1' },
    ]);
    expect(ctx.state.reviewMeta.left).toEqual({ revisions: 0, comments: 1 });
  });

  it('addComment warns when no selection is present', async () => {
    editor.getSelectionRange.mockReturnValue(null);
    await actions.addComment('left', '你好');
    expect(commentsModule.addComment).not.toHaveBeenCalled();
    expect(renderMessage(ctx.state.statusMessage, ctx.i18n.t)).toContain('选中');
  });

  it('addComment warns on a cross-paragraph selection', async () => {
    editor.getSelectionRange.mockReturnValue({
      anchor: { blockId: 'blk-1', offset: 0 },
      head: { blockId: 'blk-2', offset: 2 },
    });
    await actions.addComment('left', '你好');
    expect(commentsModule.addComment).not.toHaveBeenCalled();
    expect(renderMessage(ctx.state.statusMessage, ctx.i18n.t)).toContain('段落');
  });

  it('replyComment passes the parent id', async () => {
    await actions.replyComment('left', '1', '回复文本');
    expect(commentsModule.replyComment).toHaveBeenCalledWith(
      expect.any(Uint8Array),
      expect.objectContaining({ parentId: '1', text: '回复文本' }),
    );
    expect(ctx.hooks.loadDocument).toHaveBeenCalled();
  });

  it('deleteComment removes the comment', async () => {
    await actions.deleteComment('left', '1');
    expect(commentsModule.deleteComment).toHaveBeenCalledWith(expect.any(Uint8Array), '1');
    expect(ctx.hooks.loadDocument).toHaveBeenCalled();
  });

  it('toggleResolveComment flips a local resolved set', () => {
    actions.toggleResolveComment('left', '1');
    expect(ctx.state.commentResolved.left.has('1')).toBe(true);
    actions.toggleResolveComment('left', '1');
    expect(ctx.state.commentResolved.left.has('1')).toBe(false);
  });

  it('locateComment scrolls to the comment anchor', () => {
    ctx.state.comments.left = [{ id: '1', paraId: 'pd-1', parentId: null }];
    actions.locateComment('left', '1');
    expect(editor.scrollToAnchor).toHaveBeenCalledWith(
      { paraId: 'pd-1' },
      expect.any(Object),
    );
  });
});