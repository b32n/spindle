import { createOpeningStore, describeOpening, openingFromProgress, type OpeningState } from './importProgress';

describe('describeOpening', () => {
  const at = (phase: OpeningState['phase'], cells = 0): OpeningState => ({ phase, fileName: 'big.xlsx', cells });

  it('says what is happening, in words a screen reader can read as they are', () => {
    expect(describeOpening(at('checking'))).toBe('Checking big.xlsx…');
    expect(describeOpening(at('reading'))).toBe('Opening big.xlsx…');
    expect(describeOpening(at('reading', 1234567))).toBe('Opening big.xlsx: 1,234,567 cells read');
    expect(describeOpening(at('building'))).toBe('Building the workbook from big.xlsx…');
    expect(describeOpening({ ...at('building'), percent: 7 })).toBe('Building the workbook from big.xlsx: 7%');
    expect(describeOpening(at('cancelled'))).toBe('Opening big.xlsx was cancelled. The workbook is unchanged.');
  });

  it('shows a file name as text, whatever it holds', () => {
    expect(describeOpening({ phase: 'checking', fileName: '<img src=x onerror=1>.xlsx', cells: 0 })).toBe('Checking <img src=x onerror=1>.xlsx…');
  });
});

describe('openingFromProgress', () => {
  it('is reading from the start of the import and while cells arrive, and building when the read is whole', () => {
    expect(openingFromProgress('a.xlsx', { phase: 'start', cells: 0 })).toEqual({ phase: 'reading', fileName: 'a.xlsx', cells: 0 });
    expect(openingFromProgress('a.xlsx', { phase: 'cells', cells: 40 })).toEqual({ phase: 'reading', fileName: 'a.xlsx', cells: 40 });
    expect(openingFromProgress('a.xlsx', { phase: 'finish', cells: 90 })).toEqual({ phase: 'building', fileName: 'a.xlsx', cells: 90 });
  });

  it('is checking while the scan runs, and building, with the percent of the two stages of the build together, once the model is made', () => {
    expect(openingFromProgress('a.xlsx', { phase: 'scan', cells: 0 })).toEqual({ phase: 'checking', fileName: 'a.xlsx', cells: 0 });
    expect(openingFromProgress('a.xlsx', { phase: 'build', stage: 'model', done: 0, total: 200 })).toEqual({ phase: 'building', fileName: 'a.xlsx', cells: 200, percent: 0 });
    expect(openingFromProgress('a.xlsx', { phase: 'build', stage: 'model', done: 100, total: 200 })).toMatchObject({ percent: 25 });
    expect(openingFromProgress('a.xlsx', { phase: 'build', stage: 'load', done: 0, total: 200 })).toMatchObject({ percent: 50 });
    expect(openingFromProgress('a.xlsx', { phase: 'build', stage: 'load', done: 200, total: 200 })).toMatchObject({ percent: 100 });
    // (a count that is past the total, or a file with no cells, stays in range)
    expect(openingFromProgress('a.xlsx', { phase: 'build', stage: 'load', done: 900, total: 200 })).toMatchObject({ percent: 100 });
    expect(openingFromProgress('a.xlsx', { phase: 'build', stage: 'model', done: 0, total: 0 })).toMatchObject({ percent: 0 });
  });
});

describe('createOpeningStore', () => {
  it('holds a state, tells its listeners on each change, and lets one go', () => {
    const store = createOpeningStore();
    expect(store.get()).toBeUndefined();
    const heard: Array<OpeningState | undefined> = [];
    const unsubscribe = store.subscribe(() => heard.push(store.get()));
    store.set({ phase: 'checking', fileName: 'a', cells: 0 });
    store.set(undefined);
    expect(heard).toEqual([{ phase: 'checking', fileName: 'a', cells: 0 }, undefined]);
    unsubscribe();
    store.set({ phase: 'building', fileName: 'a', cells: 0 });
    expect(heard).toHaveLength(2);
  });

  it('is safe against a listener that unsubscribes while it is told', () => {
    const store = createOpeningStore();
    let calls = 0;
    const off = store.subscribe(() => {
      calls++;
      off();
    });
    store.subscribe(() => calls++);
    store.set(undefined);
    expect(calls).toBe(2);
  });
});
