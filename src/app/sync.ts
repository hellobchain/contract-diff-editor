import { bindScrollSync, findScrollContainer, type ScrollSyncHandle } from '../diff/scrollSync';
import type { Side } from '../diff/locate';
import { hooks } from './hooks';
import { runtime, state } from './state';

interface Binding {
  handle: ScrollSyncHandle;
  leftEl: HTMLElement;
  rightEl: HTMLElement;
}

let binding: Binding | null = null;

const onFollow = (): void => {
  hooks.scheduleCards();
};

export function scrollContainerOf(side: Side): HTMLElement | null {
  return findScrollContainer(runtime.paneEls[side]);
}

function unbind(): void {
  if (!binding) return;
  binding.handle.dispose();
  binding.leftEl.removeEventListener('scroll', onFollow);
  binding.rightEl.removeEventListener('scroll', onFollow);
  window.removeEventListener('resize', onFollow);
  binding = null;
  runtime.syncHandle = null;
  state.syncEnabled = false;
}

/** Re-resolves the scroll containers and rebinds sync; panes rebuild their viewport per document. */
export function rebindScrollSync(): void {
  unbind();
  if (!state.leftEditor || !state.rightEditor) return;
  const leftEl = scrollContainerOf('left');
  const rightEl = scrollContainerOf('right');
  if (!leftEl || !rightEl) return;
  const handle = bindScrollSync(leftEl, rightEl);
  leftEl.addEventListener('scroll', onFollow, { passive: true });
  rightEl.addEventListener('scroll', onFollow, { passive: true });
  window.addEventListener('resize', onFollow);
  binding = { handle, leftEl, rightEl };
  runtime.syncHandle = handle;
  state.syncEnabled = true;
}
