import { made } from './test-support/defaultWorkerGlue';
import { defaultImportWorker, resolveImportWorker } from './defaultImportWorker';

describe('the import worker an open uses', () => {
  const globals = globalThis as { Worker?: unknown };
  afterEach(() => {
    delete globals.Worker;
  });

  it('is the editor\'s own worker where a Worker can be made, and none where it cannot (a server, a test): the file is then read on the calling thread', () => {
    expect(defaultImportWorker()).toBeUndefined();
    globals.Worker = class {};
    const factory = defaultImportWorker();
    expect(typeof factory).toBe('function');
    const before = made.count;
    factory?.();
    expect(made.count).toBe(before + 1);
  });

  it('is the host\'s own factory as it is, none for the opt-out (null), and the editor\'s worker when nothing was given', () => {
    globals.Worker = class {};
    const own = (): never => {
      throw new Error('unused');
    };
    expect(resolveImportWorker(own)).toBe(own);
    expect(resolveImportWorker(null)).toBeUndefined();
    expect(resolveImportWorker(undefined)).toBe(defaultImportWorker());
    expect(resolveImportWorker(undefined)).toBeDefined();
    delete globals.Worker;
    expect(resolveImportWorker(undefined)).toBeUndefined();
    expect(resolveImportWorker(null)).toBeUndefined();
  });
});
