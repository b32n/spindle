import React from 'react';
import * as ReactModule from 'react';
import { WorkbookImpl, exportToXlsx, importFromXlsx, preloadXlsxImport } from '@b32nio/spindle-sheets-core';
import { channelWorker } from '../test-support/channelWorker';
import { resetWarmImportWorker } from '../defaultImportWorker';
import { made } from '../test-support/defaultWorkerGlue';
import { findAll, flushEffects, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';

// WorkbookCanvas mounted with the mini renderer (no DOM under node, as the other canvas tests): Open on a file goes through the progress panel (S20): the
// words while the file is read in a worker, Cancel stopping it with the workbook untouched, one open at a time, and the workbook replaced when it is done.
// The grid, the toolbar and the rest of the editor are stood in by functions that render nothing; the panel is the real component.

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});
jest.mock('@b32nio/spindle-sheets-core', () => {
  const actual = jest.requireActual('@b32nio/spindle-sheets-core');
  return { ...actual, preloadXlsxImport: jest.fn(actual.preloadXlsxImport) };
});
jest.mock('lucide-react', () => ({ X: () => null, Check: () => null, RotateCcw: () => null, Trash2: () => null, MessageSquare: () => null }));
const mockWb: { current: WorkbookImpl } = { current: undefined as unknown as WorkbookImpl };
jest.mock('../context/WorkbookContext', () => ({ useWorkbook: () => ({ workbook: mockWb.current, mentionableUsers: [] }) }));
jest.mock('../hooks/useComments', () => ({
  useComments: () => ({
    threads: [],
    getThreadsForCell: () => [],
    cellLabelForThread: () => 'A1',
    addThreadAtCell: () => {},
    addReply: () => {},
    editComment: () => {},
    deleteComment: () => {},
    deleteThread: () => {},
    resolveThread: () => {},
    reopenThread: () => {},
  }),
}));
jest.mock('../hooks/useFormulaAssist', () => ({ useFormulaAssist: () => ({}) }));
jest.mock('@b32nio/spindle-shared/react', () => ({ ...jest.requireActual('@b32nio/spindle-shared/react'), useImportConfirm: () => ({ decide: async () => true, dialog: null }), downloadFile: () => {} }));
const gridProps: { current: Record<string, (...a: unknown[]) => void> } = { current: {} };
jest.mock('./CanvasGrid', () => ({
  CanvasGrid: (props: Record<string, (...a: unknown[]) => void>) => {
    gridProps.current = props;
    return null;
  },
}));
jest.mock('./EditOverlay', () => ({ EditOverlay: () => null }));
jest.mock('./FormulaAutocomplete', () => ({ FormulaAutocomplete: () => null }));
jest.mock('./FormulaSignatureHint', () => ({ FormulaSignatureHint: () => null }));
jest.mock('./FormulaBar', () => ({ FormulaBar: () => null }));
const toolbarProps: { current: Record<string, (...a: unknown[]) => void> } = { current: {} };
jest.mock('./Toolbar', () => ({
  Toolbar: (props: Record<string, (...a: unknown[]) => void>) => {
    toolbarProps.current = props;
    return null;
  },
}));
jest.mock('./SheetTabs', () => ({ SheetTabs: () => null }));
jest.mock('./ContextMenu', () => ({ ContextMenu: () => null }));
jest.mock('./HeaderContextMenu', () => ({ HeaderContextMenu: () => null }));
jest.mock('./FilterModal', () => ({ FilterModal: () => null }));
jest.mock('./FormatCellsModal', () => ({ FormatCellsModal: () => null }));
jest.mock('./FindReplaceModal', () => ({ FindReplaceModal: () => null }));
jest.mock('./NameManagerModal', () => ({ NameManagerModal: () => null }));
jest.mock('./nameManager', () => ({ ...jest.requireActual('./nameManager'), focusGridCanvas: jest.fn() }));

import { WorkbookCanvas } from './WorkbookCanvas';

void mockHooks;
beforeAll(() => {
  (globalThis as unknown as { document: unknown }).document = {
    body: {},
    documentElement: {},
    activeElement: null,
    addEventListener: () => undefined,
    removeEventListener: () => undefined,
  };
});
afterEach(() => {
  reset();
  jest.clearAllMocks();
});

const byId = (tree: unknown, id: string): MiniElement | undefined => findAll(tree, (el) => el.props['data-testid'] === id)[0];

/** The canvas mounted on `wb`, with its refs given what the effects ask of them. */
function mount(wb: WorkbookImpl, props: React.ComponentProps<typeof WorkbookCanvas> = {}) {
  mockWb.current = wb;
  const root = <WorkbookCanvas fileActions {...props} />;
  const tree = settle(root);
  const refs = findAll(tree, (el) => el.props.ref !== undefined && el.props['data-testid'] === undefined).map((el) => el.props.ref as { current: unknown });
  refs[0].current = { contains: () => true, querySelector: () => null, addEventListener: () => undefined, removeEventListener: () => undefined };
  refs[1].current = { querySelector: () => null };
  flushEffects();
  return { render: () => settle(root) };
}


async function xlsxFile(rows: number): Promise<File> {
  const wb = new WorkbookImpl('b', 'Book');
  for (let r = 0; r < rows; r++) {
    wb.getSheet().setCellValue(r, 0, r);
    wb.getSheet().setCellValue(r, 1, `text ${r}`);
  }
  return new File([new Uint8Array(await exportToXlsx(wb))], 'book.xlsx');
}

const open = (file: File): Promise<void> => (toolbarProps.current.onOpenFile as unknown as (f: File) => Promise<void>)(file);
const until = async (done: () => boolean): Promise<void> => {
  for (let i = 0; i < 2000 && !done(); i++) await new Promise((resolve) => setImmediate(resolve));
  expect(done()).toBe(true);
};

describe('WorkbookCanvas opens a file through the progress panel (S20)', () => {
  it('gives the toolbar an Open that reads in the worker it is given, tells the host, and has the panel say nothing again when it is done', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const opened: Array<{ fileName: string }> = [];
    const errors: Error[] = [];
    const m = mount(wb, { createImportWorker: () => channelWorker(), importMemoryBudget: 512 * 1000, onFileOpened: (i) => opened.push(i), onFileError: (e) => errors.push(e) });
    m.render();
    expect(typeof toolbarProps.current.onOpenFile).toBe('function');
    await open(await xlsxFile(40));
    expect(errors).toEqual([]);
    expect(opened.map((o) => o.fileName)).toEqual(['book.xlsx']);
    expect(wb.getSheet().getCell(39, 1)?.value).toBe('text 39');
    const tree = m.render();
    expect(byId(tree, 'import-progress-cancel')).toBeUndefined();
    expect(textOf(byId(tree, 'import-progress'))).toBe('');
  });

  it('makes the swap of the workbook and the reset of the editor\'s state that follows transitions (the render of a big workbook is cut into slices, not one task)', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const swapped: string[] = [];
    wb.on('workbookChange', () => swapped.push('swap'));
    const transition = jest.spyOn(ReactModule, 'startTransition').mockImplementation((scope) => {
      swapped.push('transition');
      scope();
    });
    try {
      const m = mount(wb, { createImportWorker: () => channelWorker(), onFileOpened: () => swapped.push('opened') });
      m.render();
      await open(await xlsxFile(10));
    } finally {
      transition.mockRestore();
    }
    // (the swap's event comes inside the first transition; the host is told after the reset, which is the second)
    expect(swapped).toEqual(['transition', 'swap', 'transition', 'opened']);
  });

  it('hands the host the error of a change that throws inside the real startTransition: the open fails with that error and React reports nothing of its own', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const boom = new Error('the swap failed');
    jest.spyOn(wb, '_adoptStaged').mockImplementation(() => {
      throw boom;
    });
    const logged = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      await expect(importFromXlsx(new Uint8Array(await (await xlsxFile(10)).arrayBuffer()), wb, { applyChange: ReactModule.startTransition })).rejects.toBe(boom);
      expect(logged).not.toHaveBeenCalled();
    } finally {
      logged.mockRestore();
    }
  });

  it('shows the words and a Cancel button while the file is read; Cancel stops it: no error to the host, the workbook as it was, a notice with Dismiss', async () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.getSheet().setCellValue(0, 0, 'mine');
    const errors: Error[] = [];
    const opened: unknown[] = [];
    // a worker that holds its answers until the test lets them go
    let release: () => void = () => undefined;
    const held = new Promise<void>((resolve) => (release = resolve));
    const m = mount(wb, {
      onFileError: (e) => errors.push(e),
      onFileOpened: (i) => opened.push(i),
      createImportWorker: () => {
        const inner = channelWorker();
        const post = inner.postMessage;
        inner.postMessage = (message) => void held.then(() => post(message));
        return inner;
      },
    });
    const done = open(await xlsxFile(200));
    let tree = m.render();
    await until(() => byId((tree = m.render()), 'import-progress-cancel') !== undefined && /Opening book\.xlsx/.test(textOf(byId(tree, 'import-progress-text'))));
    expect(byId(tree, 'import-progress')?.props['aria-live']).toBe('polite');
    // a second open while this one runs is ignored
    await open(await xlsxFile(1));
    (byId(tree, 'import-progress-cancel')?.props.onClick as () => void)();
    release();
    await done;
    tree = m.render();
    expect(errors).toEqual([]);
    expect(opened).toEqual([]);
    expect(wb.getSheet().getCell(0, 0)?.value).toBe('mine');
    expect(textOf(byId(tree, 'import-progress-text'))).toBe('Opening book.xlsx was cancelled. The workbook is unchanged.');
    (byId(tree, 'import-progress-dismiss')?.props.onClick as () => void)();
    expect(byId(m.render(), 'import-progress-dismiss')).toBeUndefined();
    // and a new open is possible again
    await open(await xlsxFile(2));
    expect(opened).toHaveLength(1);
  });

  it('tells the host about a file that cannot be read, and is ready for the next', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const errors: Array<[Error, string]> = [];
    const m = mount(wb, { onFileError: (e, action) => errors.push([e, action]) });
    m.render();
    await open(new File([new Uint8Array([1, 2, 3, 4])], 'bad.xlsx'));
    expect(errors.map(([e, a]) => [(e as Error & { code: string }).code, a])).toEqual([['not-a-package', 'open']]);
    await open(await xlsxFile(2));
    expect(wb.getSheet().getCell(1, 1)?.value).toBe('text 1');
  });

  it('is ready for the next Open after a host onFileError that throws', async () => {
    const wb = new WorkbookImpl('w', 'W');
    let calls = 0;
    const m = mount(wb, {
      onFileError: () => {
        calls++;
        throw new Error('host failed');
      },
    });
    m.render();
    await expect(open(new File([new Uint8Array([1, 2, 3, 4])], 'bad.xlsx'))).rejects.toThrow('host failed');
    expect(calls).toBe(1);
    await expect(open(new File([new Uint8Array([1, 2, 3, 4])], 'bad.xlsx'))).rejects.toThrow('host failed');
    expect(calls).toBe(2);
  });

  it('is ready for the next Open after a host onFileOpened that throws: the throw is reported to onFileError, and when that throws too, to the caller', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const errors: Error[] = [];
    let reporting = false;
    const m = mount(wb, {
      onFileOpened: () => {
        throw new Error('opened failed');
      },
      onFileError: (e) => {
        errors.push(e);
        if (reporting) throw new Error('error handler failed');
      },
    });
    m.render();
    await open(await xlsxFile(2));
    expect(errors.map((e) => e.message)).toEqual(['opened failed']);
    reporting = true;
    await expect(open(await xlsxFile(3))).rejects.toThrow('error handler failed');
    await expect(open(await xlsxFile(4))).rejects.toThrow('error handler failed');
    expect(errors).toHaveLength(3);
  });

  it('stops an open that is still running when the canvas goes away', async () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.getSheet().setCellValue(0, 0, 'mine');
    const opened: unknown[] = [];
    let release: () => void = () => undefined;
    const held = new Promise<void>((resolve) => (release = resolve));
    const m = mount(wb, {
      onFileOpened: (i) => opened.push(i),
      createImportWorker: () => {
        const inner = channelWorker();
        const post = inner.postMessage;
        inner.postMessage = (message) => void held.then(() => post(message));
        return inner;
      },
    });
    const done = open(await xlsxFile(200));
    await until(() => byId(m.render(), 'import-progress-cancel') !== undefined);
    reset(); // the canvas unmounts: its effects clean up
    release();
    await done;
    expect(opened).toEqual([]);
    expect(wb.getSheet().getCell(0, 0)?.value).toBe('mine');
  });

  it('opens in the editor\'s own worker when the host gives none (the default), reads on the calling thread for null (the opt-out) and where there is no Worker', async () => {
    const globals = globalThis as { Worker?: unknown };
    try {
      globals.Worker = class {};
      const wb = new WorkbookImpl('w', 'W');
      const before = made.count;
      resetWarmImportWorker();
      mount(wb).render();
      await open(await xlsxFile(5));
      // (two: the warm-up the toolbar starts once, and the open's own)
      expect(made.count).toBe(before + 2);
      expect(wb.getSheet().getCell(4, 1)?.value).toBe('text 4');
      // the opt-out: no worker is made though a Worker could be
      const second = new WorkbookImpl('w2', 'W2');
      mount(second, { createImportWorker: null }).render();
      await open(await xlsxFile(5));
      expect(made.count).toBe(before + 2);
      expect(second.getSheet().getCell(4, 1)?.value).toBe('text 4');
      // no Worker (a server, a test): the file is read on the calling thread
      delete globals.Worker;
      const third = new WorkbookImpl('w3', 'W3');
      mount(third).render();
      await open(await xlsxFile(5));
      expect(made.count).toBe(before + 2);
      expect(third.getSheet().getCell(4, 1)?.value).toBe('text 4');
    } finally {
      delete globals.Worker;
    }
  });

  it('loads the reader when the toolbar offers file actions (so the first open does not pay for it), and not when it does not', () => {
    mount(new WorkbookImpl('w', 'W')).render();
    expect(preloadXlsxImport).toHaveBeenCalledTimes(1);
    reset();
    jest.clearAllMocks();
    mount(new WorkbookImpl('w2', 'W2'), { fileActions: false }).render();
    expect(preloadXlsxImport).not.toHaveBeenCalled();
  });

  it('starts the editor\'s own worker once when the toolbar offers file actions (the page pays for its script while idle), and none for a host\'s factory, the opt-out or a toolbar without them', () => {
    const globals = globalThis as { Worker?: unknown };
    globals.Worker = class {};
    try {
      resetWarmImportWorker();
      const before = made.count;
      mount(new WorkbookImpl('w3', 'W3'), { createImportWorker: null }).render();
      mount(new WorkbookImpl('w4', 'W4'), { fileActions: false }).render();
      mount(new WorkbookImpl('w5', 'W5'), { createImportWorker: () => channelWorker() }).render();
      expect(made.count).toBe(before);
      reset();
      mount(new WorkbookImpl('w6', 'W6')).render();
      expect(made.count).toBe(before + 1);
    } finally {
      delete globals.Worker;
    }
  });

  it('is ready for the next Open after a worker that died while the file was scanned: the host is told, the workbook is as it was, the notice is gone', async () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.getSheet().setCellValue(0, 0, 'mine');
    const errors: Error[] = [];
    let dying = true;
    const m = mount(wb, {
      onFileError: (e) => errors.push(e),
      createImportWorker: () => {
        if (!dying) return channelWorker();
        const worker = {
          onmessage: null as ((e: { data: unknown }) => void) | null,
          onerror: null as ((e: { message?: string }) => void) | null,
          onmessageerror: null,
          terminate: () => undefined,
          postMessage: () => void setTimeout(() => worker.onerror?.({ message: 'crashed' }), 5),
        };
        setTimeout(() => worker.onmessage?.({ data: { v: 2, type: 'ready', scan: true } }), 0);
        return worker;
      },
    });
    m.render();
    await open(await xlsxFile(3));
    expect(errors.map((e) => (e as Error & { code: string }).code)).toEqual(['worker-failed']);
    expect(wb.getSheet().getCell(0, 0)?.value).toBe('mine');
    expect(textOf(byId(m.render(), 'import-progress'))).toBe('');
    dying = false;
    await open(await xlsxFile(3));
    expect(wb.getSheet().getCell(2, 1)?.value).toBe('text 2');
  });
});
