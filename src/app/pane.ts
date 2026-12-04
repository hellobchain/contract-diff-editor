import type { Side } from '../diff/locate';
import type { ReviewMeta } from '../docx/review';
import type { AppContext } from './context';
import { h, setClass, setDisabled, setText } from './dom';
import type { MountedEditor } from './editor';

/**
 * The core editor looks the scroll container up by class, so these three are required;
 * `docx-editor` also carries every `--doc-*` token the painted pages rely on.
 */
const VIEWPORT_CLASS =
  'docx-editor docx-editor-one-surface docx-editor-one-surface__viewport docx-editor__scroll-container pane-viewport';

export interface Pane {
  side: Side;
  root: HTMLElement;
  body: HTMLElement;
  nameEl: HTMLElement;
  fileEl: HTMLElement;
  reviewEl: HTMLElement;
  badgeEl: HTMLElement;
  modeEl: HTMLButtonElement;
  trackEl: HTMLButtonElement;
  autosaveEl: HTMLButtonElement;
  saveEl: HTMLButtonElement;
  dirtyEl: HTMLElement;
  revPrevEl: HTMLButtonElement;
  revNextEl: HTMLButtonElement;
  revCountEl: HTMLElement;
  acceptRevEl: HTMLButtonElement;
  rejectRevEl: HTMLButtonElement;
  acceptAllRevEl: HTMLButtonElement;
  rejectAllRevEl: HTMLButtonElement;
  emptyEl: HTMLElement;
  loadingEl: HTMLElement;
  loadingText: HTMLElement;
  viewport: HTMLElement | null;
  editor: MountedEditor | null;
  /** Bumped on every teardown so a superseded load can bail out after its dynamic import. */
  token: number;
}

export interface PaneHandlers {
  onPointerDown(side: Side, event: PointerEvent): void;
  onClick(side: Side, event: MouseEvent): void;
  onToggleEdit(side: Side): void;
  onToggleTrack(side: Side): void;
  onToggleAutosave(side: Side): void;
  onSave(side: Side): void;
  onStepReview(side: Side, direction: 1 | -1): void;
  onResolveReview(side: Side, action: 'accept' | 'reject'): void;
  onResolveAllReview(side: Side, action: 'accept' | 'reject'): void;
}

export interface PaneHost {
  create(side: Side, handlers: PaneHandlers): Pane;
  render(pane: Pane): void;
  setLanguage(pane: Pane): void;
  destroyEditor(pane: Pane): void;
  loadDocument(pane: Pane, bytes: ArrayBuffer): Promise<void>;
}

export function createPaneHost(ctx: AppContext): PaneHost {
  const { state, hooks } = ctx;
  const t = ctx.i18n.t;

  const locale = (): string => (state.lang === 'zh' ? 'zh-CN' : 'en-US');

  const reviewLabel = (meta: ReviewMeta | null): string | null => {
    if (!meta || (meta.revisions <= 0 && meta.comments <= 0)) return null;
    const parts: string[] = [];
    if (meta.revisions > 0) parts.push(t('pane.revisions', { count: meta.revisions }));
    if (meta.comments > 0) parts.push(t('pane.comments', { count: meta.comments }));
    return parts.join(' · ');
  };

  const create = (side: Side, handlers: PaneHandlers): Pane => {
    const nameEl = h('span', { class: 'pane-name' });
    const fileEl = h('span', { class: 'pane-file' });
    const reviewEl = h('span', {
      class: 'pane-review',
      attrs: { title: t('pane.reviewTitle') },
    });
    const badgeEl = h('span', { class: 'pane-badge' });
    const modeEl = h('button', {
      class: 'pane-mode',
      attrs: { type: 'button', title: t('pane.editTitle') },
      on: { click: () => handlers.onToggleEdit(side) },
    });
    const trackEl = h('button', {
      class: 'pane-track',
      attrs: { type: 'button', title: t('pane.trackTitle') },
      on: { click: () => handlers.onToggleTrack(side) },
    });
    const autosaveEl = h('button', {
      class: 'pane-autosave',
      attrs: { type: 'button', title: t('action.autosaveTitle') },
      on: { click: () => handlers.onToggleAutosave(side) },
    });
    const saveEl = h('button', {
      class: 'pane-save',
      attrs: { type: 'button', title: t('pane.saveTitle') },
      on: { click: () => handlers.onSave(side) },
    });
    const dirtyEl = h('span', { class: 'pane-dirty', attrs: { title: t('pane.unsavedTitle') } });
    const revPrevEl = h('button', {
      class: 'pane-rev-nav',
      attrs: { type: 'button', title: t('pane.revPrev') },
      on: { click: () => handlers.onStepReview(side, -1) },
    });
    const revNextEl = h('button', {
      class: 'pane-rev-nav',
      attrs: { type: 'button', title: t('pane.revNext') },
      on: { click: () => handlers.onStepReview(side, 1) },
    });
    const revCountEl = h('span', { class: 'pane-rev-count' });
    const acceptRevEl = h('button', {
      class: 'pane-rev-action',
      attrs: { type: 'button', title: t('pane.acceptRev') },
      on: { click: () => handlers.onResolveReview(side, 'accept') },
    });
    const rejectRevEl = h('button', {
      class: 'pane-rev-action',
      attrs: { type: 'button', title: t('pane.rejectRev') },
      on: { click: () => handlers.onResolveReview(side, 'reject') },
    });
    const acceptAllRevEl = h('button', {
      class: 'pane-rev-action',
      attrs: { type: 'button', title: t('pane.acceptAllRev') },
      on: { click: () => handlers.onResolveAllReview(side, 'accept') },
    });
    const rejectAllRevEl = h('button', {
      class: 'pane-rev-action',
      attrs: { type: 'button', title: t('pane.rejectAllRev') },
      on: { click: () => handlers.onResolveAllReview(side, 'reject') },
    });
    const revBar = h('div', {
      class: 'pane-rev-bar',
      children: [revPrevEl, revCountEl, revNextEl, acceptRevEl, rejectRevEl, acceptAllRevEl, rejectAllRevEl],
    });
    const emptyEl = h('div', {
      class: 'pane-empty',
      children: [
        h('div', {
          class: 'pane-empty__inner',
          children: [
            h('div', {
              class: 'pane-empty__icon',
              attrs: { 'aria-hidden': 'true' },
              children: [
                h('span', { class: 'pane-empty__doc' }),
                h('span', { class: 'pane-empty__doc pane-empty__doc--back' }),
              ],
            }),
            h('p', { class: 'pane-empty__text' }),
          ],
        }),
      ],
    });
    const loadingText = h('span', { class: 'sr-only' });
    const loadingEl = h('div', {
      class: 'pane-loading',
      attrs: { role: 'status' },
      children: [
        loadingText,
        h('div', {
          class: 'pane-skeleton',
          attrs: { 'aria-hidden': 'true' },
          children: Array.from({ length: 9 }, (_unused, index) =>
            h('span', {
              class:
                (index + 1) % 3 === 0 ? 'skeleton-line skeleton-line--short' : 'skeleton-line',
            }),
          ),
        }),
      ],
    });
    const body = h('div', { class: 'pane-body', children: [emptyEl, loadingEl] });

    const root = h('section', {
      class: 'pane',
      attrs: { 'data-side': side },
      on: {
        pointerdown: (event) => handlers.onPointerDown(side, event),
        click: (event) => handlers.onClick(side, event),
      },
      children: [
        h('header', {
          class: 'pane-head',
          children: [
            h('div', { class: 'pane-title', children: [nameEl, fileEl, reviewEl] }),
            h('div', { class: 'pane-tools', children: [modeEl, trackEl, autosaveEl, saveEl, dirtyEl, badgeEl] }),
          ],
        }),
        revBar,
        body,
      ],
    });

    return {
      side,
      root,
      body,
      nameEl,
      fileEl,
      reviewEl,
      badgeEl,
      modeEl,
      trackEl,
      autosaveEl,
      saveEl,
      dirtyEl,
      revPrevEl,
      revNextEl,
      revCountEl,
      acceptRevEl,
      rejectRevEl,
      acceptAllRevEl,
      rejectAllRevEl,
      emptyEl,
      loadingEl,
      loadingText,
      viewport: null,
      editor: null,
      token: 0,
    };
  };

  const render = (pane: Pane): void => {
    const side = pane.side;
    const name = side === 'left' ? state.leftName : state.rightName;
    const bytes = side === 'left' ? state.leftBytes : state.rightBytes;
    const ready = side === 'left' ? state.leftReady : state.rightReady;

    setText(pane.nameEl, t(side === 'left' ? 'pane.leftTitle' : 'pane.rightTitle'));

    pane.fileEl.hidden = !name;
    if (name) {
      setText(pane.fileEl, name);
      pane.fileEl.title = name;
    }

    const review = reviewLabel(state.reviewMeta[side]);
    pane.reviewEl.hidden = !review;
    if (review) setText(pane.reviewEl, review);

    setText(pane.badgeEl, ready ? t('pane.ready') : t('pane.notLoaded'));
    setClass(pane.badgeEl, 'pane-badge--ready', ready);

    const editing = state.editMode[side];
    const editor = side === 'left' ? state.leftEditor : state.rightEditor;
    setText(pane.modeEl, t(editing ? 'pane.editOn' : 'pane.editOff'));
    pane.modeEl.setAttribute('aria-pressed', String(editing));
    pane.modeEl.title = t('pane.editTitle');
    setDisabled(pane.modeEl, !editor || state.busy);

    const tracking = state.trackChanges[side];
    setText(pane.trackEl, t(tracking ? 'pane.trackOn' : 'pane.trackOff'));
    pane.trackEl.setAttribute('aria-pressed', String(tracking));
    pane.trackEl.title = t('pane.trackTitle');
    setDisabled(pane.trackEl, !editor || state.busy);

    const autosave = state.autosaveEnabled[side];
    setText(pane.autosaveEl, t(autosave ? 'action.autosaveOn' : 'action.autosaveOff'));
    pane.autosaveEl.setAttribute('aria-pressed', String(autosave));
    pane.autosaveEl.title = t('action.autosaveTitle');
    setDisabled(pane.autosaveEl, !editor || state.busy);

    const dirty = state.dirty[side];
    setText(pane.saveEl, t('pane.save'));
    pane.saveEl.title = t('pane.saveTitle');
    setDisabled(pane.saveEl, !editor || state.busy || !dirty);
    pane.dirtyEl.hidden = !dirty;
    if (dirty) setText(pane.dirtyEl, t('pane.unsaved'));

    const meta = state.reviewMeta[side];
    const hasRevisions = Boolean(meta && meta.revisions > 0);
    const revIndex = state.reviewIndex[side];
    setText(pane.revCountEl, t('pane.revCount', { index: String(revIndex + 1), total: String(meta?.revisions ?? 0) }));
    setDisabled(pane.revPrevEl, !hasRevisions || state.busy);
    setDisabled(pane.revNextEl, !hasRevisions || state.busy);
    setDisabled(pane.acceptRevEl, !hasRevisions || state.busy);
    setDisabled(pane.rejectRevEl, !hasRevisions || state.busy);
    setDisabled(pane.acceptAllRevEl, !hasRevisions || state.busy);
    setDisabled(pane.rejectAllRevEl, !hasRevisions || state.busy);
    pane.revPrevEl.title = t('pane.revPrev');
    pane.revNextEl.title = t('pane.revNext');
    pane.acceptRevEl.title = t('pane.acceptRev');
    pane.rejectRevEl.title = t('pane.rejectRev');
    pane.acceptAllRevEl.title = t('pane.acceptAllRev');
    pane.rejectAllRevEl.title = t('pane.rejectAllRev');
    setText(pane.acceptRevEl, t('pane.acceptRev'));
    setText(pane.rejectRevEl, t('pane.rejectRev'));
    setText(pane.acceptAllRevEl, t('pane.acceptAllRev'));
    setText(pane.rejectAllRevEl, t('pane.rejectAllRev'));

    pane.emptyEl.hidden = Boolean(bytes);
    const emptyText = pane.emptyEl.querySelector<HTMLElement>('.pane-empty__text');
    if (emptyText) setText(emptyText, t(side === 'left' ? 'pane.leftHint' : 'pane.rightHint'));

    pane.loadingEl.hidden = !bytes || ready;
    setText(pane.loadingText, t('pane.loading'));
  };

  const setLanguage = (pane: Pane): void => {
    pane.editor?.setLanguage(locale(), t('pane.author'));
  };

  const destroyEditor = (pane: Pane): void => {
    pane.token += 1;
    const editor = pane.editor;
    pane.editor = null;
    if (editor) editor.destroy();
    pane.viewport?.remove();
    pane.viewport = null;
    hooks.onEditor(pane.side, null);
    hooks.onPaneLayout();
  };

  const loadDocument = async (pane: Pane, bytes: ArrayBuffer): Promise<void> => {
    destroyEditor(pane);
    const token = pane.token;

    const surface = h('div', { class: 'docx-paginated-surface' });
    const viewport = h('div', {
      class: VIEWPORT_CLASS,
      attrs: {
        'data-testid': 'docx-editor-scroll',
        tabindex: 0,
        role: 'region',
        'aria-label': t(pane.side === 'left' ? 'pane.leftTitle' : 'pane.rightTitle'),
        style: '--docx-nav-shift: 0px',
      },
      children: [h('div', { class: 'docx-content-mount', children: [surface] })],
    });
    pane.body.insertBefore(viewport, pane.emptyEl);
    pane.viewport = viewport;
    hooks.onPaneLayout();

    const { mountEditor } = await import('./editor');
    if (token !== pane.token) return;

    const mounted = mountEditor({
      bytes,
      container: surface,
      locale: locale(),
      author: t('pane.author'),
      onReady: () => {
        if (token === pane.token) hooks.onReady(pane.side);
      },
      onChange: () => {
        if (token === pane.token) hooks.onChange(pane.side);
      },
    });
    pane.editor = mounted;
    hooks.onEditor(pane.side, mounted.instance);
    const side = pane.side;
    if (!state.editMode[side]) {
      mounted.instance.setEditingMode('viewing');
    } else if (state.trackChanges[side]) {
      mounted.instance.setEditingMode('suggesting');
    } else {
      mounted.instance.setEditingMode('editing');
    }
    hooks.onPaneLayout();
  };

  return { create, render, setLanguage, destroyEditor, loadDocument };
}
