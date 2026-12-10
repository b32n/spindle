// What the editor tells a person while a file opens (S20): the state, its words (a polite status for a screen reader, the same text for the eye) and a small store the
// progress panel listens to, so a chunk of progress re-renders the panel and not the whole editor.

/** Where an Open is: `checking` (what the file holds that the editor cannot take), `reading` (the file is being read; `cells` so far), `building` (the editor's model is made from what was read), `cancelled` (the person stopped it). */
export interface OpeningState {
  phase: 'checking' | 'reading' | 'building' | 'cancelled';
  fileName: string;
  /** Cells read so far (`reading`). */
  cells: number;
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
      return `Building the workbook from ${state.fileName}…`;
    default:
      return `Opening ${state.fileName} was cancelled. The workbook is unchanged.`;
  }
}

/** The state for a progress report of the import (`start` and `cells` are `reading`, `finish` is `building`: the editor's own model is made next). */
export function openingFromProgress(fileName: string, progress: { phase: 'start' | 'cells' | 'finish'; cells: number }): OpeningState {
  return { phase: progress.phase === 'finish' ? 'building' : 'reading', fileName, cells: progress.cells };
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
