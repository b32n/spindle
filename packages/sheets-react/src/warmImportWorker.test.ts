import type { ImportWorker } from '@b32nio/spindle-io/xlsx';
import { resetWarmImportWorker, warmImportWorker } from './defaultImportWorker';

// The editor's own worker is started once, when the toolbar offers Open, and stopped when it says it is ready, fails, or is not heard from: the page pays for loading its script while it is idle.

const made: Array<ImportWorker & { terminated: number }> = [];
let failToMake = false;
jest.mock('./defaultWorkerGlue', () => ({
  createDefaultImportWorker: () => {
    if (failToMake) throw new Error('blocked');
    const worker = { terminated: 0, onmessage: null, onerror: null, onmessageerror: null, postMessage: () => undefined, terminate: () => void worker.terminated++ };
    made.push(worker);
    return worker;
  },
}));

const globals = globalThis as { Worker?: unknown };

describe('warmImportWorker', () => {
  beforeEach(() => {
    made.length = 0;
    failToMake = false;
    resetWarmImportWorker();
    globals.Worker = class {};
    jest.useFakeTimers();
  });
  afterEach(() => {
    jest.useRealTimers();
    delete globals.Worker;
  });

  it('starts the editor\'s own worker once, and stops it when it says it is ready', () => {
    warmImportWorker(undefined);
    warmImportWorker(undefined);
    expect(made).toHaveLength(1);
    expect(made[0].terminated).toBe(0);
    made[0].onmessage?.({ data: { type: 'ready' } });
    expect(made[0].terminated).toBe(1);
    warmImportWorker(undefined);
    expect(made).toHaveLength(1);
  });

  it.each(['onerror', 'onmessageerror'] as const)('stops it on %s', (handler) => {
    warmImportWorker(undefined);
    made[0][handler]?.({} as never);
    expect(made[0].terminated).toBe(1);
  });

  it('stops it when it is not heard from in the time given, and not before', () => {
    warmImportWorker(undefined, 5_000);
    jest.advanceTimersByTime(4_999);
    expect(made[0].terminated).toBe(0);
    jest.advanceTimersByTime(1);
    expect(made[0].terminated).toBe(1);
  });

  it('starts nothing for a host\'s own factory, for the opt-out (null), or where there is no Worker, and never throws when the worker cannot be made', () => {
    warmImportWorker(() => {
      throw new Error('the host\'s to call');
    });
    warmImportWorker(null);
    delete globals.Worker;
    warmImportWorker(undefined);
    expect(made).toHaveLength(0);
    globals.Worker = class {};
    failToMake = true;
    expect(() => warmImportWorker(undefined)).not.toThrow();
    expect(made).toHaveLength(0);
    // (it tried once: a page whose worker cannot be made does not try again at every render)
    failToMake = false;
    warmImportWorker(undefined);
    expect(made).toHaveLength(0);
  });
});
