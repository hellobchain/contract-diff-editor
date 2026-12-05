/**
 * Minimal emitter for the embed API. Keeps handlers per event name; `emit` is a no-op when no
 * handler is registered, so hosts that never subscribe pay nothing and nothing can break.
 */
export function createEmitter() {
  const handlers = new Map();

  const on = (event, fn) => {
    if (typeof fn !== 'function') return () => {};
    const list = handlers.get(event) ?? new Set();
    list.add(fn);
    handlers.set(event, list);
    return () => {
      list.delete(fn);
      if (list.size === 0) handlers.delete(event);
    };
  };

  const off = (event, fn) => {
    const list = handlers.get(event);
    if (list) list.delete(fn);
  };

  const emit = (event, data) => {
    const list = handlers.get(event);
    if (!list) return;
    for (const fn of list) {
      try {
        fn(data);
      } catch {
        // A host handler must never break the editor; swallow and keep the rest running.
      }
    }
  };

  return {
    on,
    off,
    emit,
    /** Drops every registered handler after the instance is torn down, so late async emits no-op. */
    dispose() {
      handlers.clear();
    },
  };
}
