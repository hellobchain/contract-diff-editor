import type { Side } from '../diff/locate';
import { bindScrollSync, findScrollContainer, type ScrollSyncHandle } from '../diff/scrollSync';
import type { AppContext } from './context';

interface Binding {
  handle: ScrollSyncHandle;
  leftEl: HTMLElement;
  rightEl: HTMLElement;
}

export interface ScrollSync {
  scrollContainerOf(side: Side): HTMLElement | null;
  /** Re-resolves the scroll containers and rebinds sync; panes rebuild their viewport per document. */
  rebind(): void;
  dispose(): void;
}

export function createScrollSync(ctx: AppContext): ScrollSync {
  const { state, runtime, hooks } = ctx;
  let binding: Binding | null = null;

  const onFollow = (): void => {
    hooks.scheduleCards();
  };

  const unbind = (): void => {
    if (!binding) return;
    binding.handle.dispose();
    binding.leftEl.removeEventListener('scroll', onFollow);
    binding.rightEl.removeEventListener('scroll', onFollow);
    window.removeEventListener('resize', onFollow);
    binding = null;
    runtime.syncHandle = null;
    state.syncEnabled = false;
  };

  const scrollContainerOf = (side: Side): HTMLElement | null =>
    findScrollContainer(runtime.paneEls[side]);

  const rebind = (): void => {
    unbind();
    if (!state.syncScroll) return;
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
  };

  return { scrollContainerOf, rebind, dispose: unbind };
}
