// What the editor tells a person while a file opens (S20): the state, its words (a polite status for a screen reader, the same text for the eye) and a small store the
// progress panel listens to, so a chunk of progress re-renders the panel and not the whole editor.

/** Where an Open is: `checking` (what the file holds that the editor cannot take), `reading` (the file is being read; `cells` so far), `building` (the editor's model is made from what was read), `cancelled` (the person stopped it). */
export interface OpeningState {
  phase: 'checking' | 'reading' | 'building' | 'cancelled';
  fileName: string;
  /** Cells read so far (`reading`). */
  cells: number;
  /** How far the build is, a whole number from 0 to 100 (`building`, once the build has begun). */
  percent?: number;
}

const count = (n: number): string => n.toLocaleString('en-US');

/** The words of a state. A file name is shown as it is (it is text in the page, never markup). */
export function describeOpening(state: OpeningState): string {
  switch (state.phase) {
    case 'checking':
      return `Checking ${state.fileName}…`;
    case 'reading':
      return state.cells === 0 ? `Opening ${state.fileName}…` : `Opening ${state.fileName}: ${count(state.cells)} cells read`;
    case 'building':
      return state.percent === undefined ? `Building the workbook from ${state.fileName}…` : `Building the workbook from ${state.fileName}: ${state.percent}%`;
    default:
      return `Opening ${state.fileName} was cancelled. The workbook is unchanged.`;
  }
}

/** A report of the import: the worker's (`start`, `scan`, `cells`, `finish`) or the build of the model (`build`: `done` of `total` cells of its `model` stage, then of its `load` stage). */
export type OpenProgress = { phase: 'start' | 'scan' | 'cells' | 'finish'; cells: number } | { phase: 'build'; stage: 'model' | 'load'; done: number; total: number };

/**
 * The state for a progress report of the import: `scan` is `checking`, `start` and `cells` are `reading`, `finish` is `building` (the editor's own model is made next), and so is
 * `build`, with the percent of the two stages together (the model is the first half, the load the second).
 */
export function openingFromProgress(fileName: string, progress: OpenProgress): OpeningState {
  switch (progress.phase) {
    case 'scan':
      return { phase: 'checking', fileName, cells: 0 };
    case 'finish':
      return { phase: 'building', fileName, cells: progress.cells };
    case 'build': {
      const fraction = progress.total <= 0 ? 0 : Math.min(1, progress.done / progress.total);
      return { phase: 'building', fileName, cells: progress.total, percent: Math.floor(50 * ((progress.stage === 'load' ? 1 : 0) + fraction)) };
    }
    default:
      return { phase: 'reading', fileName, cells: progress.cells };
  }
}

/** A value other code can read, change and listen to (what `useSyncExternalStore` takes). */
export interface OpeningStore {
  get(): OpeningState | undefined;
  set(state: OpeningState | undefined): void;
  subscribe(listener: () => void): () => void;
}

export function createOpeningStore(): OpeningStore {
  let state: OpeningState | undefined;
  const listeners = new Set<() => void>();
  return {
    get: () => state,
    set: (next) => {
      state = next;
      for (const listener of [...listeners]) listener();
    },
    subscribe: (listener) => {
      listeners.add(listener);
      return () => void listeners.delete(listener);
    },
  };
}
