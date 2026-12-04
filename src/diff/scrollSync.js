export const SCROLL_CONTAINER_SELECTOR = '.docx-editor__scroll-container';

export function findScrollContainer(root) {
  if (!root) return null;
  return root.querySelector(SCROLL_CONTAINER_SELECTOR);
}

export function bindScrollSync(
  left,
  right,
) {
  let enabled = true;
  let locked = null;
  let unlockTimer = 0;
  let frame = 0;

  const sync = (from, to) => {
    if (!enabled || (locked && locked !== from)) return;
    locked = from;
    if (frame) cancelAnimationFrame(frame);
    frame = requestAnimationFrame(() => {
      const fromRange = from.scrollHeight - from.clientHeight;
      const toRange = to.scrollHeight - to.clientHeight;
      if (fromRange > 0 && toRange > 0) {
        const target = (from.scrollTop / fromRange) * toRange;
        if (Math.abs(to.scrollTop - target) > 2) {
          to.scrollTop = target;
        }
      }
      if (unlockTimer) clearTimeout(unlockTimer);
      unlockTimer = window.setTimeout(() => {
        locked = null;
      }, 80);
    });
  };

  const onLeft = () => sync(left, right);
  const onRight = () => sync(right, left);

  const attach = () => {
    left.addEventListener('scroll', onLeft, { passive: true });
    right.addEventListener('scroll', onRight, { passive: true });
  };
  const detach = () => {
    left.removeEventListener('scroll', onLeft);
    right.removeEventListener('scroll', onRight);
  };

  attach();

  return {
    enable() {
      if (enabled) return;
      enabled = true;
      attach();
    },
    disable() {
      if (!enabled) return;
      enabled = false;
      detach();
    },
    dispose() {
      enabled = false;
      detach();
      if (frame) cancelAnimationFrame(frame);
      if (unlockTimer) clearTimeout(unlockTimer);
    },
  };
}
