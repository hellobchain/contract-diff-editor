import { createI18n } from '../i18n.js';
import { msg } from '../i18nMessage.js';
import { createActions } from './actions.js';
import { createCards } from './cards.js';
import { createHooks } from './hooks.js';
import { createPaneHost } from './pane.js';
import { createShell } from './shell.js';
import { createStore } from './state.js';
import { createScrollSync } from './sync.js';

/**
 * Mounts one comparison app into `root`. The container needs a definite height and the
 * scoped `styles.css`; nothing outside `.app` is touched, so several instances can coexist.
 */
export function mountApp(root, options = {}) {
  const i18n = createI18n({
    lang: options.lang,
    storageKey: options.persistLang === false ? null : undefined,
  });
  const store = createStore(i18n.getLang());
  const hooks = createHooks();
  const ctx = {
    state: store.state,
    runtime: store.runtime,
    i18n,
    hooks,
    subscribe: store.subscribe,
    notify: store.notify,
  };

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
    onRecompute: () => actions.recompute(true),
    onReport: actions.handleExportReport,
    onToggleSync: actions.toggleSyncScroll,
    onRule: actions.onRuleChange,
    onCompany: actions.onCompanyInput,
    onSwitchPane: actions.switchPane,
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
    right: panes.create('right', paneHandlers),
  };
  ctx.runtime.paneEls.left = paneViews.left.root;
  ctx.runtime.paneEls.right = paneViews.right.root;
  shell.panes.append(paneViews.left.root, paneViews.right.root);

  const closeCards = () => {
    ctx.state.cardOpen = false;
    ctx.notify();
  };

  hooks.scheduleCards = () => cards.schedule(shell.root, closeCards);
  hooks.closeCards = closeCards;
  hooks.loadDocument = (side, bytes) => panes.loadDocument(paneViews[side], bytes);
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

  const unsubscribeLang = i18n.subscribeLang(() => {
    ctx.state.lang = i18n.getLang();
    panes.setLanguage(paneViews.left);
    panes.setLanguage(paneViews.right);
    actions.recompute();
  });

  const debug = import.meta.env.DEV || import.meta.env.VITE_E2E === '1';

  const unsubscribeRender = ctx.subscribe(() => {
    shell.render(ctx.state);
    panes.render(paneViews.left);
    panes.render(paneViews.right);
    cards.render(shell.root, closeCards);
    if (debug) {
      (window as { __cd? }).__cd = {
        left: ctx.state.leftEditor,
        right: ctx.state.rightEditor,
        paraIds: ctx.runtime.paraIdMaps,
        diff: ctx.state.diff,
      };
    }
  });

  ctx.state.editorModuleReady = true;
  root.replaceChildren(shell.root);
  ctx.notify();

  // Restore documents so a refresh keeps them: from a comparison record when `recordId` is
  // set (compare page), otherwise from the current-session store.
  const restoreDocuments = async () => {
    const restoreSide = async (
      side,
      doc,
    ) => {
      const [{ inspectReview }, { readParagraphFormats }] = await Promise.all([
        import('../docx/review'),
        import('../docx/format'),
      ]);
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
      await ctx.hooks.loadDocument(side, doc.bytes);
    };

    if (options.recordId) {
      const { createRecordApi } = await import('./recordApi');
      const record = await createRecordApi().load(options.recordId);
      if (record) {
        await Promise.all([
          restoreSide('left', {
            name: record.left.name,
            bytes: record.left.bytes,
            originalBytes: record.left.bytes,
          }),
          restoreSide('right', {
            name: record.right.name,
            bytes: record.right.bytes,
            originalBytes: record.right.bytes,
          }),
        ]);
        ctx.state.dirty.left = false;
        ctx.state.dirty.right = false;
        actions.recompute();
        return;
      }
    }

    const { createDocApi } = await import('./docApi');
    const docApi = createDocApi();
    const restoreFromStore = async (side) => {
      const doc = await docApi.load(side);
      if (!doc) return;
      await restoreSide(side, doc);
    };
    await Promise.all([restoreFromStore('left'), restoreFromStore('right')]);
    ctx.state.dirty.left = false;
    ctx.state.dirty.right = false;
    actions.recompute();
  };
  void restoreDocuments();

  return {
    destroy() {
      unsubscribeLang();
      panes.destroyEditor(paneViews.left);
      panes.destroyEditor(paneViews.right);
      unsubscribeRender();
      actions.dispose();
      cards.dispose();
      sync.dispose();
      shell.root.remove();
    },
  };
}
