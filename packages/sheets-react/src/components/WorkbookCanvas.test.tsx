import React, { startTransition } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { WorkbookProvider } from '../context/WorkbookContext';
import { WorkbookCanvas } from './WorkbookCanvas';
import * as fileIo from '../file-io';
import { quiesce, waitFor } from '../../../sheets-core/src/test-support/wait-for';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { InMemoryProvider, __resetInMemoryRooms } from '@b32nio/spindle-shared';
import type { ImportLossReport } from '@b32nio/spindle-shared';

// The toolbar is replaced by a stub that keeps the `onOpenFile` the canvas gives it, so the test can open a file as the Open button would.
let onOpenFile: ((file: File) => Promise<void>) | undefined;
let onDownload: ((format: 'xlsx' | 'csv') => Promise<void>) | undefined;
type ToolbarProps = {
  onOpenFile?: (file: File) => Promise<void>;
  onDownload?: (format: 'xlsx' | 'csv') => Promise<void>;
  onUnderline?: () => void;
  onStrikethrough?: () => void;
  onBackgroundColor?: (color: string | undefined) => void;
};
let toolbar: ToolbarProps = {};
jest.mock('./Toolbar', () => ({
  Toolbar: (props: ToolbarProps) => {
    toolbar = props;
    onOpenFile = props.onOpenFile;
    onDownload = props.onDownload;
    return null;
  },
}));
// the browser download is not what is tested
const mockDownload = jest.fn();
jest.mock('@b32nio/spindle-shared/react', () => ({ ...jest.requireActual('@b32nio/spindle-shared/react'), downloadFile: (...args: unknown[]) => mockDownload(...args) }));

// (the grid draws on a canvas, which is not what is tested)
jest.mock('./CanvasGrid', () => ({ CanvasGrid: () => null }));

describe('WorkbookCanvas importLimits', () => {
  beforeAll(() => {
    // layout effects under server rendering
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => jest.restoreAllMocks());

  const render = (props: React.ComponentProps<typeof WorkbookCanvas>) => {
    onOpenFile = undefined;
    renderToStaticMarkup(
      <WorkbookProvider workbook={new WorkbookImpl('wb', 'WB')}>
        <WorkbookCanvas importConfirmation="never" fileActions {...props} />
      </WorkbookProvider>
    );
    return onOpenFile as unknown as (file: File) => Promise<void>;
  };

  const csv = (): File => new File(['a,b\n1,2\n'], 'data.csv');

  it('hands the limits to the import and the loss, with the warnings, to onFileOpened', async () => {
    const spy = jest.spyOn(fileIo, 'importWorkbookFile');
    const opened: unknown[] = [];
    await render({ importLimits: { maxTotalCells: 7 }, onFileOpened: (info) => opened.push(info) })(csv());
    expect(spy).toHaveBeenCalledWith(expect.any(WorkbookImpl), expect.any(File), { limits: { maxTotalCells: 7 }, applyChange: startTransition, replaceSharedWorkbook: false, signal: expect.any(AbortSignal), onProgress: expect.any(Function), confirmLoss: expect.any(Function) });
    expect(opened).toMatchObject([{ fileName: 'data.csv', warnings: [], loss: { items: [] } }]);
    spy.mockRestore();
  });

  it('passes no limits when the prop is not given (the reader defaults)', async () => {
    const spy = jest.spyOn(fileIo, 'importWorkbookFile');
    await render({})(csv());
    expect(spy).toHaveBeenCalledWith(expect.any(WorkbookImpl), expect.any(File), { limits: undefined, applyChange: startTransition, replaceSharedWorkbook: false, signal: expect.any(AbortSignal), onProgress: expect.any(Function), confirmLoss: expect.any(Function) });
    spy.mockRestore();
  });

  it('hands recalculateOnLoad to the import (off unless the host asks)', async () => {
    const spy = jest.spyOn(fileIo, 'importWorkbookFile');
    await render({ recalculateOnLoad: true })(csv());
    expect(spy).toHaveBeenLastCalledWith(expect.any(WorkbookImpl), expect.any(File), { limits: undefined, recalculateOnLoad: true, applyChange: startTransition, replaceSharedWorkbook: false, signal: expect.any(AbortSignal), onProgress: expect.any(Function), confirmLoss: expect.any(Function) });
    await render({})(csv());
    expect(spy.mock.lastCall?.[2]?.recalculateOnLoad).toBeUndefined();
    spy.mockRestore();
  });

  it('hands maxArrayCells to the import (the reader default unless the host sets it)', async () => {
    const spy = jest.spyOn(fileIo, 'importWorkbookFile');
    await render({ maxArrayCells: 50 })(csv());
    expect(spy).toHaveBeenLastCalledWith(expect.any(WorkbookImpl), expect.any(File), { limits: undefined, maxArrayCells: 50, applyChange: startTransition, replaceSharedWorkbook: false, signal: expect.any(AbortSignal), onProgress: expect.any(Function), confirmLoss: expect.any(Function) });
    await render({})(csv());
    expect(spy.mock.lastCall?.[2]?.maxArrayCells).toBeUndefined();
    spy.mockRestore();
  });

  it('hands maxStyles to the import (the default unless the host sets it)', async () => {
    const spy = jest.spyOn(fileIo, 'importWorkbookFile');
    await render({ maxStyles: 7 })(csv());
    expect(spy).toHaveBeenLastCalledWith(expect.any(WorkbookImpl), expect.any(File), { limits: undefined, maxStyles: 7, applyChange: startTransition, replaceSharedWorkbook: false, signal: expect.any(AbortSignal), onProgress: expect.any(Function), confirmLoss: expect.any(Function) });
    await render({})(csv());
    expect(spy.mock.lastCall?.[2]?.maxStyles).toBeUndefined();
    spy.mockRestore();
  });

  it('hands what an xlsx download cut to onExportWarning, and still downloads the file', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const warnings: string[] = [];
    const file = { data: new Uint8Array([1]), fileName: 'WB.xlsx', mimeType: 'x/y' };
    // the export's own caps are tested in sheets-core: here the helper reports a cut, as it does for a result over them
    const spy = jest.spyOn(fileIo, 'exportWorkbookFile').mockImplementation(async (_wb, _format, _name, options) => {
      options?.onWarning?.('Sheet1!A1: cut');
      return file;
    });
    onDownload = undefined;
    mockDownload.mockClear();
    renderToStaticMarkup(
      <WorkbookProvider workbook={wb}>
        <WorkbookCanvas fileActions onExportWarning={(m) => warnings.push(m)} />
      </WorkbookProvider>
    );
    await onDownload!('xlsx');
    expect(warnings).toEqual(['Sheet1!A1: cut']);
    expect(mockDownload).toHaveBeenCalledWith(file.data, 'WB.xlsx', 'x/y');
    spy.mockRestore();
  });

  it('reports a file the reader refuses to onFileError', async () => {
    const errors: Array<[Error, string]> = [];
    const bad = new File([new Uint8Array([1, 2, 3])], 'bad.xlsx');
    await render({ importLimits: { maxEntries: 1 }, onFileError: (e, action) => errors.push([e, action]) })(bad);
    expect(errors).toHaveLength(1);
    expect(errors[0][1]).toBe('open');
  });
});

describe('WorkbookCanvas toolbar: underline, strike and fill', () => {
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => jest.restoreAllMocks());

  /** A workbook with cell A1 selected and styled, rendered so the toolbar's handlers are the canvas's. */
  function setup(style: Record<string, unknown>): WorkbookImpl {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCell(undefined, 0, 0, { value: 'x', style } as never);
    wb.setSelection({ ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], activeCell: { row: 0, col: 0 } });
    renderToStaticMarkup(
      <WorkbookProvider workbook={wb}>
        <WorkbookCanvas fileActions />
      </WorkbookProvider>
    );
    return wb;
  }
  const styleOf = (wb: WorkbookImpl) => wb.getStylePool().get(wb.getCell(undefined, 0, 0)!.styleId!);

  it('removes the strike of an imported underline plus strike, keeping the underline and its variant', () => {
    const wb = setup({ textDecoration: 'underline', underlineKind: 'double', strikethrough: true });
    toolbar.onStrikethrough?.();
    expect(styleOf(wb)).toEqual({ textDecoration: 'underline', underlineKind: 'double' });
    toolbar.onStrikethrough?.();
    expect(styleOf(wb)).toEqual({ textDecoration: 'underline', underlineKind: 'double', strikethrough: true });
  });

  it('removes the underline of an imported underline plus strike, keeping the strike', () => {
    const wb = setup({ textDecoration: 'underline', strikethrough: true });
    toolbar.onUnderline?.();
    expect(styleOf(wb)).toEqual({ textDecoration: 'line-through' });
  });

  it('a fill colour replaces a pattern fill, and removing the fill removes the pattern', () => {
    const wb = setup({ backgroundColor: '#ffffff', fillPattern: 'darkGray', patternColor: '#112233' });
    toolbar.onBackgroundColor?.('#ff0000');
    expect(styleOf(wb)).toEqual({ backgroundColor: '#ff0000' });
    const again = setup({ fillPattern: 'darkGray', patternColor: '#112233' });
    toolbar.onBackgroundColor?.(undefined);
    expect(styleOf(again)?.fillPattern).toBeUndefined();
    expect(styleOf(again)?.patternColor).toBeUndefined();
  });
});

describe('WorkbookCanvas opening a file with kept content in a shared workbook (S15)', () => {
  beforeAll(() => {
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });
  afterAll(() => jest.restoreAllMocks());
  afterEach(() => __resetInMemoryRooms());

  const file = (): File => new File([readFileSync(resolve(__dirname, '../../../../fixtures/xlsx/charts.xlsx'))], 'charts.xlsx');
  async function ask(wb: WorkbookImpl, accept = false): Promise<ImportLossReport> {
    const reports: ImportLossReport[] = [];
    onOpenFile = undefined;
    renderToStaticMarkup(
      <WorkbookProvider workbook={wb}>
        <WorkbookCanvas
          fileActions
          importConfirmation={async (report) => {
            reports.push(report);
            return accept;
          }}
        />
      </WorkbookProvider>
    );
    await (onOpenFile as unknown as (f: File) => Promise<void>)(file());
    return reports[0];
  }

  it('tells before the file is opened that it replaces the shared workbook for everyone, and says nothing of the kind in a workbook that is not shared', async () => {
    const plain = await ask(new WorkbookImpl('wb', 'WB'));
    expect(plain.items.map((i) => i.id)).not.toContain('xlsx.package.roomReplaced');
    expect(plain.items.length).toBeGreaterThan(0);
    const shared = new WorkbookImpl('wb', 'WB');
    const handle = await shared.attachCollab(new InMemoryProvider(), { userId: 'a', displayName: 'A', color: '#123456' }, { roomId: 'canvas-room' });
    const report = await ask(shared);
    expect(report.items.find((i) => i.id === 'xlsx.package.roomReplaced')).toMatchObject({ state: 'lost', count: 1 });
    handle.detach();
  });

  it('declined, the shared workbook is as it was; confirmed, it is replaced for the peers too and a peer keeps the kept content', async () => {
    const identity = (n: string) => ({ userId: n, displayName: n, color: '#123456' });
    const shared = new WorkbookImpl('wb', 'WB');
    shared.setCellValue(undefined, 0, 0, 'room');
    const ha = await shared.attachCollab(new InMemoryProvider(), identity('a'), { roomId: 'canvas-replace' });
    const peer = new WorkbookImpl('p', 'P');
    const hb = await peer.attachCollab(new InMemoryProvider(), identity('b'), { roomId: 'canvas-replace' });
    await waitFor('the peer holds the cell of the room', () => expect(peer.getSheet().getCell(0, 0)?.value).toBe('room'));
    await ask(shared, false);
    // (declined: nothing changes, so nothing more arrives)
    await quiesce('the peer', () => [peer.getSheet().getCell(0, 0)?.value, peer.opaque]);
    expect(peer.getSheet().getCell(0, 0)?.value).toBe('room');
    expect(peer.opaque).toBeUndefined();
    await ask(shared, true);
    await waitFor('the peer holds the kept content of the replacing file', () => {
      expect(peer.opaque).toBeDefined();
      expect(peer.opaqueParts.size).toBe(shared.opaqueParts.size);
      expect(peer.getSheet().getCell(0, 0)?.value).not.toBe('room');
    });
    ha.detach();
    hb.detach();
  });
});
