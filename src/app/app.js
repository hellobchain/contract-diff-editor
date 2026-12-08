import { createI18n } from '../i18n.js';
import { msg } from '../i18nMessage.js';
import { createActions } from './actions.js';
import { createApiClients } from './apiClients.js';
import { createCards } from './cards.js';
import { toPlainDiffState } from './diffState.js';
import { createEmitter } from './events.js';
import { createHooks } from './hooks.js';
import { createPaneHost } from './pane.js';
import { createShell } from './shell.js';
import { createStore } from './state.js';
import { createScrollSync } from './sync.js';

/**
 * Mounts one comparison app into `root`. The container needs a definite height and the
 * scoped `styles.css`; nothing outside `.app` is touched, so several instances can coexist.
 *
 * Data-service options (all optional, per-instance; fall back to `window.__CONTRACT_DIFF_API__`
 * and finally the same-origin `/api`):
 *   - `base` / `recordBase` / `docBase` / `diffBase`: endpoint base URLs for the record store,
 *     `.doc`→`.docx` conversion and remote compare respectively.
 *   - `headers`: extra headers applied to every data request.
 *   - `api`: a complete `{ record, doc, diff }` set of host-built clients, used verbatim and
 *     taking precedence over every base/header override.
 *   - `onSaveSide(id, side, doc, meta)`: optional replacement for the default record write-back;
 *     runs on manual save, autosave and accept/keep write-backs.
 *   - `diffMode`: `'local'` (default) or `'remote'`.
 *   - `recordId`: when set, restores that comparison record instead of starting empty.
 *   - `mode`: `'compare'` (default, dual-pane diff) or `'edit'` (single-doc editing).
 *     In `'edit'` mode only one (left) pane mounts, the diff toolbar is hidden and the
 *     recompute step skips comparison — the single document is edited, saved and exported.
 *   - `lang` / `persistLang`.
 *   - `capabilities`: `{ editable, saving, resolve, recompute }` — the UI behaviors the host
 *     exposes. Each flag defaults to `true` (fully enabled, current behavior); pass `false`
 *     to lock the matching interaction down:
 *       - `editable`: editor content editing. When disabled the panes run in read-only
 *         (`viewing`) mode, so in-editor typing/formatting and any write-back are refused.
 *       - `saving`: manual save and autosave.
 *       - `resolve`: diff write-backs — accept / accept-all / keep / keep-all and the
 *         accept/reject-revision batch actions.
 *       - `recompute`: the "recompare" action (recomputes highlights; never mutates bytes).
 */
export function mountApp(root, options = {}) {
  const i18n = createI18n({
    lang: options.lang,
    storageKey: options.persistLang === false ? null : undefined,
  });
  const diffMode =
    options.diffMode ??
    (typeof window !== 'undefined' ? window.__CONTRACT_DIFF_API__?.diffMode : null) ??
    'local';
  const store = createStore(i18n.getLang(), {
    mode: options.mode ?? 'compare',
    diffMode,
    recordId: options.recordId ?? null,
  });

  /**
   * Per-instance data-service configuration. Installable three ways, highest priority first:
   *  1. `options.api` — a full set of ready-made record/doc/diff clients the host built itself.
   *  2. `options.{recordBase,docBase,diffBase,base,headers}` — per-instance endpoint overrides,
   *     passed to the default clients below.
   *  3. the global `window.__CONTRACT_DIFF_API__` (fallback inside each default client).
   *
   * Always put the clients on `ctx.api` so pages and actions can side-step the lookup logic.
   */
  const apiConfig = {
    base: options.base,
    recordBase: options.recordBase,
    docBase: options.docBase,
    diffBase: options.diffBase,
    headers: options.headers,
    api: options.api,
  };

  const hooks = createHooks();
  const emit = createEmitter();

  /**
   * Host-declared control capabilities, each defaulting to fully enabled so that omitting
   * `options.capabilities` keeps the current behavior exactly. When a flag is `false`, the
   * matching pane control is disabled and its action is guarded in `actions.js`.
   */
  const caps = options.capabilities ?? {};
  const capabilities = {
    editable: caps.editable !== false,
    saving: caps.saving !== false,
    resolve: caps.resolve !== false,
    recompute: caps.recompute !== false,
  };

  const ctx = {
    state: store.state,
    runtime: store.runtime,
    i18n,
    hooks,
    subscribe: store.subscribe,
    notify: store.notify,
    emit,
    apiConfig,
    capabilities,
  };

  // A host may override save behavior entirely with `options.onSaveSide(id, side, doc, meta)`.
  // Leaving it unset keeps the default write-back to the record store (bound in `actions.js`).
  if (options.onSaveSide) hooks.saveSide = options.onSaveSide;

  const sync = createScrollSync(ctx);
  const actions = createActions(ctx, sync);
  const cards = createCards(ctx);
  const panes = createPaneHost(ctx);

  const shell = createShell(ctx, {
    onExport: (side) => {
      void actions.handleExport(side);
    },
    onExportRev: (side) => {
      void actions.handleExport(side, { generateRevisions: true });
    },
    onExportText: (side) => {
      void actions.handleExportText(side);
    },
    onExportPdf: (side) => {
      void actions.handleExportPdf(side);
    },
    onLang: actions.onLangChange,
    onStep: actions.step,
    onAcceptRight: () => {
      void actions.handleAcceptRight();
    },
    onAcceptAll: () => {
      void actions.handleAcceptAll();
    },
    onKeepLeft: actions.handleKeepLeft,
    onKeepAll: actions.handleKeepAll,
    onRecompute: () => {
      // The recompute capability gates only the explicit user "recompare" click; internal
      // re-diffs (open document, rule changes) call `recompute` directly and stay available.
      if (capabilities.recompute) actions.recompute(true);
    },
    onReport: actions.handleExportReport,
    onToggleSync: actions.toggleSyncScroll,
    onRule: actions.onRuleChange,
    onCompany: actions.onCompanyInput,
    onSwitchPane: actions.switchPane,
    onFormat: actions.format,
    onComment: (intent) => {
      const side = ctx.runtime.fmtTarget ?? 'left';
      if (typeof intent.add === 'string') {
        return actions.addComment(side, intent.add);
      }
      if (intent.reply) {
        return actions.replyComment(side, intent.reply.id, intent.reply.text);
      }
      if (intent.resolve !== undefined) {
        return actions.toggleResolveComment(side, intent.resolve);
      }
      if (intent.delete !== undefined) {
        return actions.deleteComment(side, intent.delete);
      }
      if (intent.locate !== undefined) {
        return actions.locateComment(side, intent.locate);
      }
      return undefined;
    },
  });

  const paneHandlers = {
    onPointerDown: actions.onPanePointerDown,
    onClick: actions.onPaneClick,
    onToggleEdit: actions.toggleEditMode,
    onToggleTrack: actions.toggleTrackChanges,
    onToggleAutosave: (side) => {
      actions.toggleAutosave(side);
    },
    onSave: (side) => {
      void actions.handleSave(side);
    },
    onStepReview: (side, direction) => {
      void actions.stepReview(side, direction);
    },
    onResolveReview: (side, action) => {
      void actions.resolveReview(side, action);
    },
    onResolveAllReview: (side, action) => {
      void actions.resolveAllReview(side, action);
    },
  };
  const paneViews = {
    left: panes.create('left', paneHandlers),
    right: store.state.mode === 'edit' ? null : panes.create('right', paneHandlers),
  };
  ctx.runtime.paneEls.left = paneViews.left.root;
  if (paneViews.right) ctx.runtime.paneEls.right = paneViews.right.root;
  shell.panes.append(paneViews.left.root);
  if (paneViews.right) shell.panes.append(paneViews.right.root);

  const closeCards = () => {
    ctx.state.cardOpen = false;
    ctx.notify();
  };

  hooks.scheduleCards = () => cards.schedule(shell.root, closeCards);
  hooks.closeCards = closeCards;
  hooks.loadDocument = (side, bytes) => {
    const view = paneViews[side];
    if (view) panes.loadDocument(view, bytes);
  };
  hooks.onEditor = (side, editor) => {
    if (side === 'left') {
      ctx.state.leftEditor = editor;
      // Only a teardown clears readiness. A fresh mount must not, because the editor can
      // report ready while it mounts, and no later event would restore the flag.
      if (!editor) ctx.state.leftReady = false;
    } else {
      ctx.state.rightEditor = editor;
      if (!editor) ctx.state.rightReady = false;
    }
    actions.recompute();
  };
  hooks.onReady = (side) => {
    if (side === 'left') ctx.state.leftReady = true;
    else ctx.state.rightReady = true;
    ctx.notify();
    if (ctx.state.leftReady && ctx.state.rightReady) {
      emit.emit('ready', { left: ctx.state.leftEditor, right: ctx.state.rightEditor });
    }
  };
  hooks.onChange = (side) => {
    actions.scheduleRecompute();
    actions.markDirty(side);
    actions.scheduleAutosave(side);
  };
  hooks.onPaneLayout = () => {
    sync.rebind();
    ctx.notify();
  };

  /** Reads the current diff and returns it as plain objects for host-side consumption. */
  const getDiffState = () => toPlainDiffState(ctx.state.diff);

  hooks.onDiffComputed = () => {
    emit.emit('diff', getDiffState());
  };
  hooks.onClickBlock = (data) => {
    emit.emit('click-block', data);
  };

  const unsubscribeLang = i18n.subscribeLang(() => {
    ctx.state.lang = i18n.getLang();
    panes.setLanguage(paneViews.left);
    if (paneViews.right) panes.setLanguage(paneViews.right);
    actions.recompute();
  });

  const debug = import.meta.env.DEV || import.meta.env.VITE_E2E === '1';

  const unsubscribeRender = ctx.subscribe(() => {
    shell.render(ctx.state);
    panes.render(paneViews.left);
    if (paneViews.right) panes.render(paneViews.right);
    cards.render(shell.root, closeCards);
    if (debug) {
      window.__cd = {
        left: ctx.state.leftEditor,
        right: ctx.state.rightEditor,
        paraIds: ctx.runtime.paraIdMaps,
        diff: ctx.state.diff,
      };
    }
  });

  ctx.state.editorModuleReady = true;
  // Non-invasive mount: append a dedicated child instead of clearing the host container, so
  // the editor never destroys content the host placed around the mount point.
  root.appendChild(shell.root);
  ctx.notify();

  // Restore documents so a refresh keeps them: from a comparison record when `recordId` is
  // set (compare page), otherwise from the current-session store.
  let disposed = false;
  const restoreDocuments = async () => {
    const restoreSide = async (side, doc) => {
      const [{ inspectReview }, { readParagraphFormats }] = await Promise.all([
        import('../docx/review'),
        import('../docx/format'),
      ]);
      // The resolves above may land after destroy(); never touch a torn-down instance.
      if (disposed) return;
      const meta = inspectReview(doc.bytes);
      const hasRevisions = meta.revisions > 0;
      const formats = hasRevisions ? null : readParagraphFormats(doc.bytes);
      if (side === 'left') {
        ctx.state.leftBytes = doc.bytes;
        ctx.state.originalBytes.left = doc.originalBytes;
        ctx.state.leftName = doc.name;
        ctx.runtime.formatMaps.left = formats;
        ctx.state.reviewMeta.left = meta;
      } else {
        ctx.state.rightBytes = doc.bytes;
        ctx.state.originalBytes.right = doc.originalBytes;
        ctx.state.rightName = doc.name;
        ctx.runtime.formatMaps.right = formats;
        ctx.state.reviewMeta.right = meta;
      }
      // In edit mode the loaded bytes are the optimistic-lock base: the server's current
      // content, which a later save uses as its `expect` guard.
      if (ctx.state.mode === 'edit') ctx.state.baseBytes[side] = doc.bytes;
      ctx.state.diff = null;
      ctx.state.activeId = null;
      ctx.state.cardOpen = false;
      ctx.state.keptLeft = new Set();
      ctx.state.statusMessage = msg('msg.loaded', {
        side: msg(side === 'left' ? 'msg.side.left' : 'msg.side.right'),
        name: doc.name,
        note: hasRevisions ? msg('msg.revisionNote') : '',
      });
      ctx.notify();
      if (disposed) return;
      await ctx.hooks.loadDocument(side, doc.bytes);
    };

    if (options.recordId) {
      const { record, documents } = createApiClients(ctx.apiConfig);
      // Edit mode owns a standalone single document (type:'doc'), loaded via the documents
      // store so we never touch a missing `right` side; compare mode loads a full record.
      const comparison =
        ctx.state.mode === 'edit'
          ? await documents.load(options.recordId)
          : await record.load(options.recordId);
      if (comparison && comparison.left) {
        // In edit mode only the single document (left) is restored from the record.
        const sides =
          ctx.state.mode === 'edit' ? ['left'] : ['left', 'right'];
        await Promise.all(
          sides.map((side) =>
            restoreSide(side, {
              name: comparison[side].name,
              bytes: comparison[side].bytes,
              originalBytes: comparison[side].bytes,
            }),
          ),
        );
        ctx.state.dirty.left = false;
        ctx.state.dirty.right = false;
        actions.recompute();
        return;
      }
    }

    // No record: this is a backend-less embed (mountApp({ }) without recordId). Nothing is
    // restored from a shared store, and edits are not persisted anywhere — the session is a
    // pure in-memory comparison, isolated from every other session.
    ctx.state.dirty.left = false;
    ctx.state.dirty.right = false;
    actions.recompute();
  };
  void restoreDocuments();

  /** Flashes a temporary highlight on the paragraph the host wants called out. */
  const flashBlock = (side, blockId) => {
    const paneEl = ctx.runtime.paneEls[side];
    if (!paneEl) return;
    // blockId may surface from the host; only build a selector from a token-shaped value so a
    // malformed id can't inject selector syntax or throw a SyntaxError.
    if (typeof blockId !== 'string' || !/^[A-Za-z0-9/._:-]+$/.test(blockId)) return;
    const el = paneEl.querySelector(`[data-paragraph-id="${blockId}"]`);
    if (!el) return;
    el.classList.add('cd-locate-flash');
    window.setTimeout(() => {
      el.classList.remove('cd-locate-flash');
    }, 1200);
  };

  /**
   * Scrolls both panes to the paragraph owned by `blockId` on `side`, resolving the paired
   * paragraph on the other side from the diff mapping. Works even for paragraphs with no
   * diff (the paired side just stays put when there is no mapping).
   */
  const locateByBlockId = (blockId, options = {}) => {
    const side = options.side ?? 'left';
    const result = ctx.state.diff;
    const leftBlockId = side === 'left' ? blockId : (result?.rightToLeft.get(blockId) ?? null);
    const rightBlockId = side === 'right' ? blockId : (result?.leftToRight.get(blockId) ?? null);

    if (ctx.state.leftEditor) {
      actions.scrollToBlock('left', leftBlockId);
      if (options.highlight !== false) flashBlock('left', leftBlockId);
    }
    if (ctx.state.rightEditor) {
      actions.scrollToBlock('right', rightBlockId);
      if (options.highlight !== false) flashBlock('right', rightBlockId);
    }
    emit.emit('locate', {
      leftBlockId,
      rightBlockId,
      side,
      requested: blockId,
    });
  };

  return {
    getDiffState,
    locateByBlockId,
    /** Resolves an optimistic-lock conflict: 'keep' | 'adopt' | 'baseline' (see actions). */
    resolveConflict(side, action, latestBytes) {
      return actions.resolveConflict(side, action, latestBytes);
    },
    on: emit.on,
    off: emit.off,
    /** Resolved record/doc/diff data-service clients for this instance (respects `options.api`). */
    getApi() {
      return createApiClients(ctx.apiConfig);
    },
    destroy() {
      disposed = true;
      unsubscribeLang();
      panes.destroyEditor(paneViews.left);
      if (paneViews.right) panes.destroyEditor(paneViews.right);
      unsubscribeRender();
      actions.dispose();
      cards.dispose();
      sync.dispose();
      // Remove only the node this editor appended; never touch the host container.
      shell.root.remove();
      shell.formatting.dispose();
      shell.comments.dispose();
      emit.emit('destroy');
      // None of the instance's events may reach a host after teardown.
      emit.dispose();
    },
  };
}
