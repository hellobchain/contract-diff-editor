import { describe, expect, it, vi } from 'vitest';
import { createEmitter } from './events.js';

describe('createEmitter', () => {
  it('calls handlers for a subscribed event', () => {
    const emitter = createEmitter();
    const handler = vi.fn();
    emitter.on('diff', handler);
    const data = { chunks: [] };
    emitter.emit('diff', data);
    expect(handler).toHaveBeenCalledTimes(1);
    expect(handler).toHaveBeenCalledWith(data);
  });

  it('emitting an unsubscribed event is a no-op', () => {
    const emitter = createEmitter();
    const handler = vi.fn();
    emitter.emit('ready');
    expect(handler).not.toHaveBeenCalled();
  });

  it('off stops a handler from receiving further events', () => {
    const emitter = createEmitter();
    const handler = vi.fn();
    emitter.on('diff', handler);
    emitter.off('diff', handler);
    emitter.emit('diff', {});
    expect(handler).not.toHaveBeenCalled();
  });

  it('the unsubscribe function returned by on also removes the handler', () => {
    const emitter = createEmitter();
    const handler = vi.fn();
    const off = emitter.on('diff', handler);
    off();
    emitter.emit('diff', {});
    expect(handler).not.toHaveBeenCalled();
  });

  it('a throwing handler does not break other handlers or the emitter', () => {
    const emitter = createEmitter();
    const bad = vi.fn(() => {
      throw new Error('boom');
    });
    const good = vi.fn();
    emitter.on('diff', bad);
    emitter.on('diff', good);
    expect(() => emitter.emit('diff', {})).not.toThrow();
    expect(good).toHaveBeenCalledTimes(1);
  });

  it('only matching handlers receive an event among several events', () => {
    const emitter = createEmitter();
    const onReady = vi.fn();
    const onDiff = vi.fn();
    emitter.on('ready', onReady);
    emitter.on('diff', onDiff);
    emitter.emit('diff', {});
    expect(onReady).not.toHaveBeenCalled();
    expect(onDiff).toHaveBeenCalledTimes(1);
  });
});
