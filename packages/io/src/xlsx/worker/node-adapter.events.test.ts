import { EventEmitter } from 'node:events';

// The adapter's wiring of the events of a thread, on a stand-in for `worker_threads.Worker` (the real thread, its crash and its exit are in `node-adapter.test.ts`):
// a message that cannot be deserialised (`messageerror`) reaches the client's handler, and so does a thread that ends by itself, but not one the caller stopped.
class FakeWorker extends EventEmitter {
  static last: FakeWorker;
  terminated = 0;
  constructor() {
    super();
    FakeWorker.last = this;
  }
  postMessage = jest.fn();
  terminate(): Promise<number> {
    this.terminated++;
    return Promise.resolve(0);
  }
}
jest.mock('node:worker_threads', () => ({ Worker: FakeWorker }));

import { fromNodeWorker } from './node-adapter';

describe('fromNodeWorker events', () => {
  it('passes a message that cannot be deserialised to onmessageerror, a message to onmessage (in a task of its own) and an error to onerror', async () => {
    const adapter = fromNodeWorker('/b.mjs', '/e.mjs');
    const seen: unknown[] = [];
    adapter.onmessage = (e) => seen.push(['message', e.data]);
    adapter.onerror = (e) => seen.push(['error', e.message]);
    adapter.onmessageerror = (e) => seen.push(['messageerror', e]);
    const w = FakeWorker.last;
    w.emit('message', { type: 'ready' });
    w.emit('error', new Error('boom'));
    w.emit('messageerror', 'bad clone');
    adapter.postMessage({ type: 'x' });
    expect(seen).toEqual([['error', 'boom'], ['messageerror', 'bad clone']]);
    await new Promise((resolve) => setImmediate(resolve));
    expect(seen).toEqual([['error', 'boom'], ['messageerror', 'bad clone'], ['message', { type: 'ready' }]]);
    expect(w.postMessage).toHaveBeenCalledWith({ type: 'x' }, []);
  });

  it('tells onerror when the thread exits by itself, and not when the caller terminated it', () => {
    const a = fromNodeWorker('/b.mjs', '/e.mjs');
    const errors: string[] = [];
    a.onerror = (e) => errors.push(String(e.message));
    FakeWorker.last.emit('exit', 3);
    expect(errors).toEqual(['the worker exited with code 3']);
    const b = fromNodeWorker('/b.mjs', '/e.mjs');
    b.onerror = (e) => errors.push(String(e.message));
    const w = FakeWorker.last;
    b.terminate();
    w.emit('exit', 1);
    expect(w.terminated).toBe(1);
    expect(errors).toHaveLength(1);
  });
});
