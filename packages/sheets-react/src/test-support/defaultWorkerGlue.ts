import type { ImportWorker } from '@b32nio/spindle-io/xlsx';
import { channelWorker } from './channelWorker';

/** What the tests use for `defaultWorkerGlue.ts` (Jest cannot load `import.meta`): a worker on a `MessageChannel`, counted. */
export const made = { count: 0 };
export const createDefaultImportWorker = (): ImportWorker => {
  made.count++;
  return channelWorker();
};
