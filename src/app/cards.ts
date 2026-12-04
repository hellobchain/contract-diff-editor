import type { Side } from '../diff/locate';
import { buildSegments } from '../diff/segments';
import type { AppContext } from './context';
import { activeChunk, activeLabel, anchorBlockId } from './derive';
import { h } from './dom';

const CARD_WIDTH = 360;
const CARD_MAX_HEIGHT = 180;
const CARD_GAP = 8;

interface CardRect {
  top: number;
  left: number;
  width: number;
}

export interface Cards {
  /** Rebuilds both cards; positions come from the live layout, so this also follows scrolling. */
  render(root: HTMLElement, onClose: () => void): void;
  schedule(root: HTMLElement, onClose: () => void): void;
  dispose(): void;
}

export function createCards(ctx: AppContext): Cards {
  const { state, runtime } = ctx;
  const t = ctx.i18n.t;
  let rendered: HTMLElement[] = [];

  const findPaintedParagraph = (paneEl: HTMLElement, blockId: string): HTMLElement | null => {
    for (const element of paneEl.querySelectorAll<HTMLElement>('[data-paragraph-id]')) {
      if (element.getAttribute('data-paragraph-id') !== blockId) continue;
      const box = element.getBoundingClientRect();
      if (box.width > 0 && box.height > 0) return element;
    }
    return null;
  };

  /** Docks the card under the counterpart paragraph, above it when the pane runs out of room. */
  const cardRectFor = (side: Side): CardRect | null => {
    const result = state.diff;
    if (!state.cardOpen || !result || !state.activeId) return null;
    const index = result.chunks.findIndex((chunk) => chunk.id === state.activeId);
    if (index < 0) return null;
    const paneEl = runtime.paneEls[side];
    if (!paneEl) return null;
    const paneRect = paneEl.getBoundingClientRect();
    if (paneRect.width === 0 || paneRect.height === 0) return null;

    const blockId = anchorBlockId(result.chunks, index, side);
    const anchor = blockId ? findPaintedParagraph(paneEl, blockId) : null;
    const anchorRect = anchor?.getBoundingClientRect() ?? null;
    const painted = anchorRect !== null;

    const width = Math.max(160, Math.min(CARD_WIDTH, paneRect.width - 16));
    const rawLeft = painted ? anchorRect!.left : paneRect.left + 8;
    const left = Math.min(Math.max(rawLeft, paneRect.left + 8), paneRect.right - width - 8);
    const below = painted ? anchorRect!.bottom + CARD_GAP : paneRect.top + CARD_GAP;
    const above = painted ? anchorRect!.top - CARD_GAP - CARD_MAX_HEIGHT : below;
    const top =
      below + CARD_MAX_HEIGHT <= paneRect.bottom ? below : Math.max(paneRect.top + 8, above);
    return { top, left, width };
  };

  const cardElement = (side: Side, onClose: () => void): HTMLElement => {
    const chunk = activeChunk(state)!;
    const para = side === 'left' ? chunk.left : chunk.right;
    const segments = para
      ? buildSegments(
          para.text,
          side === 'left' ? chunk.leftRanges : chunk.rightRanges,
          side === 'left' ? chunk.leftSensitive : chunk.rightSensitive,
        )
      : [];

    const body =
      !para || segments.length === 0
        ? h('p', {
            class: 'diff-card__empty',
            text: para ? t('detail.empty') : t('card.absent'),
          })
        : h('p', {
            class: 'diff-card__text',
            children: segments.map((segment) =>
              h('span', {
                class: [
                  'diff-card__seg',
                  segment.changed ? 'diff-card__seg--changed' : '',
                  segment.sensitive ? 'diff-card__seg--sensitive' : '',
                ]
                  .filter(Boolean)
                  .join(' '),
                text: segment.text,
              }),
            ),
          });

    return h('aside', {
      class: `diff-card diff-card--${side}`,
      attrs: { role: 'note' },
      children: [
        h('header', {
          class: 'diff-card__head',
          children: [
            h('span', {
              class: 'diff-card__side',
              text: t(side === 'left' ? 'detail.left' : 'detail.right'),
            }),
            h('span', { class: 'diff-card__kind', text: activeLabel(state, t) ?? '' }),
            h('button', {
              class: 'diff-card__close',
              text: '×',
              attrs: { title: t('card.close'), 'aria-label': t('card.close') },
              on: { click: onClose },
            }),
          ],
        }),
        body,
        chunk.formatChanged
          ? h('p', {
              class: 'diff-card__format',
              text: t('detail.formatWith', {
                summary: chunk.formatSummary || t('detail.formatFallback'),
              }),
            })
          : null,
      ],
    });
  };

  const clear = (): void => {
    for (const card of rendered) card.remove();
    rendered = [];
  };

  const render = (root: HTMLElement, onClose: () => void): void => {
    clear();
    const chunk = activeChunk(state);
    if (!chunk || !state.cardOpen) return;
    for (const side of ['left', 'right'] as const) {
      const rect = cardRectFor(side);
      if (!rect) continue;
      const card = cardElement(side, onClose);
      card.style.top = `${rect.top}px`;
      card.style.left = `${rect.left}px`;
      card.style.width = `${rect.width}px`;
      root.append(card);
      rendered.push(card);
    }
  };

  const schedule = (root: HTMLElement, onClose: () => void): void => {
    if (runtime.cardFrame) window.cancelAnimationFrame(runtime.cardFrame);
    runtime.cardFrame = window.requestAnimationFrame(() => {
      runtime.cardFrame = 0;
      render(root, onClose);
    });
  };

  const dispose = (): void => {
    if (runtime.cardFrame) window.cancelAnimationFrame(runtime.cardFrame);
    runtime.cardFrame = 0;
    clear();
  };

  return { render, schedule, dispose };
}
