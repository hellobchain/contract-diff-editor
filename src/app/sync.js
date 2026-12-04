import { bindScrollSync, findScrollContainer } from '../diff/scrollSync.js';

export function createScrollSync(ctx) {
  const { state, runtime, hooks } = ctx;
  let binding = null;

  const onFollow = () => {
    hooks.scheduleCards();
  };

  const unbind = () => {
    if (!binding) return;
    binding.handle.dispose();
    binding.leftEl.removeEventListener('scroll', onFollow);
    binding.rightEl.removeEventListener('scroll', onFollow);
    window.removeEventListener('resize', onFollow);
    binding = null;
    runtime.syncHandle = null;
    state.syncEnabled = false;
  };

  const scrollContainerOf = (side) =>
    findScrollContainer(runtime.paneEls[side]);

  const rebind = () => {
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
