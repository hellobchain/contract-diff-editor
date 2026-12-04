import type { Side } from '../diff/locate';
import type { ReviewMeta } from '../docx/review';
import type { AppContext } from './context';
import { h, setClass, setText } from './dom';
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
    const emptyEl = h('div', { class: 'pane-empty' });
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
            badgeEl,
          ],
        }),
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

    pane.emptyEl.hidden = Boolean(bytes);
    setText(pane.emptyEl, t(side === 'left' ? 'pane.leftHint' : 'pane.rightHint'));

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
        if (token === pane.token) hooks.onChange();
      },
    });
    pane.editor = mounted;
    hooks.onEditor(pane.side, mounted.instance);
    hooks.onPaneLayout();
  };

  return { create, render, setLanguage, destroyEditor, loadDocument };
}
