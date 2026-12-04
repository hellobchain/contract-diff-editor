import { buildSegments } from '../diff/segments.js';
import { activeChunk, activeLabel, anchorBlockId } from './derive.js';
import { h } from './dom.js';

const CARD_WIDTH = 360;
const CARD_MAX_HEIGHT = 180;
const CARD_GAP = 8;

export function createCards(ctx) {
  const { state, runtime } = ctx;
  const t = ctx.i18n.t;
  let rendered = [];

  const findPaintedParagraph = (paneEl, blockId) => {
    for (const element of paneEl.querySelectorAll('[data-paragraph-id]')) {
      if (element.getAttribute('data-paragraph-id') !== blockId) continue;
      const box = element.getBoundingClientRect();
      if (box.width > 0 && box.height > 0) return element;
    }
    return null;
  };

  /** Docks the card under the counterpart paragraph, above it when the pane runs out of room. */
  const cardRectFor = (side) => {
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
    const rawLeft = painted ? anchorRect.left : paneRect.left + 8;
    const left = Math.min(Math.max(rawLeft, paneRect.left + 8), paneRect.right - width - 8);
    const below = painted ? anchorRect.bottom + CARD_GAP : paneRect.top + CARD_GAP;
    const above = painted ? anchorRect.top - CARD_GAP - CARD_MAX_HEIGHT : below;
    const top =
      below + CARD_MAX_HEIGHT <= paneRect.bottom ? below : Math.max(paneRect.top + 8, above);
    return { top, left, width };
  };

  const cardElement = (side, onClose) => {
    const chunk = activeChunk(state);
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

  const clear = () => {
    for (const card of rendered) card.remove();
    rendered = [];
  };

  const render = (root, onClose) => {
    clear();
    const chunk = activeChunk(state);
    if (!chunk || !state.cardOpen) return;
    for (const side of ['left', 'right']) {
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

  const schedule = (root, onClose) => {
    if (runtime.cardFrame) window.cancelAnimationFrame(runtime.cardFrame);
    runtime.cardFrame = window.requestAnimationFrame(() => {
      runtime.cardFrame = 0;
      render(root, onClose);
    });
  };

  const dispose = () => {
    if (runtime.cardFrame) window.cancelAnimationFrame(runtime.cardFrame);
    runtime.cardFrame = 0;
    clear();
  };

  return { render, schedule, dispose };
}
