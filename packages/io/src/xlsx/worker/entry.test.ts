import { MessageChannel } from 'node:worker_threads';
import { PROTOCOL_VERSION } from './protocol';
import { smallBook } from './test-books';

describe('the worker script', () => {
  const self = globalThis as { self?: unknown };
  afterEach(() => {
    delete self.self;
    jest.resetModules();
  });

  it('serves import requests on `self`: says ready at load and reads a file sent to it', async () => {
    const { port1, port2 } = new MessageChannel();
    // what a worker's scope is to its script: the port the page talks to
    const messages: Array<{ type: string }> = [];
    const done = new Promise<void>((resolve) =>
      port1.on('message', (data: { type: string }) => {
        messages.push(data);
        if (data.type === 'done') resolve();
      })
    );
    self.self = Object.assign(port2, { onmessage: null as unknown });
    // (a port's own `onmessage` is how the script listens)
    await import('./entry');
    expect(messages).toEqual([]);
    port1.postMessage({ v: PROTOCOL_VERSION, type: 'import', bytes: await smallBook(1, 2), options: { chunkCells: 10 } });
    await done;
    expect(messages.map((m) => m.type)).toEqual(['ready', 'begin', 'cells', 'sheet', 'done']);
    port1.close();
    port2.close();
  });
});
