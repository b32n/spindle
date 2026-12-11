import { MessageChannel } from 'node:worker_threads';
import { smallBook } from '../../io/src/xlsx/worker/test-books';

describe('the worker script', () => {
  const self = globalThis as { self?: unknown };
  afterEach(() => {
    delete self.self;
    jest.resetModules();
  });

  it('serves on `self`: says it can scan, scans a file sent to it before reading it, holds for `go`, and reads', async () => {
    const { port1, port2 } = new MessageChannel();
    const messages: Array<{ type: string; scan?: boolean; report?: { items: unknown[] } }> = [];
    const done = new Promise<void>((resolve) =>
      port1.on('message', (data: { type: string }) => {
        messages.push(data);
        if (data.type === 'loss') port1.postMessage({ v: 1, type: 'go' });
        if (data.type === 'done') resolve();
      })
    );
    self.self = Object.assign(port2, { onmessage: null as unknown });
    await import('./import-worker');
    port1.postMessage({ v: 1, type: 'import', bytes: await smallBook(1, 2), options: { chunkCells: 10, scan: true, hold: true } });
    await done;
    expect(messages[0]).toEqual({ v: 1, type: 'ready', scan: true });
    expect(messages.map((m) => m.type)).toEqual(['ready', 'scan', 'loss', 'begin', 'cells', 'sheet', 'done']);
    expect(messages.find((m) => m.type === 'loss')?.report).toEqual({ format: 'xlsx', items: [] });
    port1.close();
    port2.close();
  });
});
