import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { InMemoryProvider } from '@b32nio/spindle-shared';
import JSZip from 'jszip';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { converge, waitFor } from '../../sheets-core/src/test-support/wait-for';
import { channelWorker } from './test-support/channelWorker';
import { exportWorkbookFile, importWorkbookFile, inspectWorkbookFile, SHEETS_EXPORT_FORMATS, workerOptions } from './file-io';

function makeWorkbook(): WorkbookImpl {
  const wb = new WorkbookImpl('wb1', 'Budget');
  const sheet = wb.getSheet();
  sheet.setCellValue(0, 0, 'Item');
  sheet.setCellValue(0, 1, 'Cost');
  sheet.setCellValue(1, 0, 'Pens');
  sheet.setCellValue(1, 1, 12);
  return wb;
}

function asFile(data: Uint8Array | string, name: string): File {
  return new File([typeof data === 'string' ? data : new Uint8Array(data)], name);
}

describe('sheets file I/O', () => {
  it('offers XLSX and the CSV family (comma, semicolon, every field quoted, tab) for download', () => {
    expect(SHEETS_EXPORT_FORMATS.map((f) => f.id)).toEqual(['xlsx', 'csv', 'csv-semicolon', 'csv-quoted', 'tsv']);
  });

  it('exports CSV with a sanitized file name', async () => {
    const out = await exportWorkbookFile(makeWorkbook(), 'csv', 'Q1/Budget');
    expect(out.fileName).toBe('Q1_Budget.csv');
    expect(out.mimeType).toContain('text/csv');
    expect(String(out.data)).toContain('Pens,12');
  });

  it('defaults the file name to the workbook name', async () => {
    const out = await exportWorkbookFile(makeWorkbook(), 'xlsx');
    expect(out.fileName).toBe('Budget.xlsx');
    expect(out.data).toBeInstanceOf(Uint8Array);
  });

  it('round-trips through XLSX', async () => {
    const out = await exportWorkbookFile(makeWorkbook(), 'xlsx');
    const target = new WorkbookImpl('wb2', 'Empty');
    await importWorkbookFile(target, asFile(out.data, out.fileName));
    expect(target.getSheet().getCell(1, 0)?.value).toBe('Pens');
    expect(target.getSheet().getCell(1, 1)?.value).toBe(12);
  });

  it('opens a CSV as a fresh workbook, replacing existing content', async () => {
    const target = makeWorkbook();
    await importWorkbookFile(target, asFile('x,y\n1,2\n', 'data.csv'));
    const sheet = target.getSheet();
    expect(sheet.getCell(0, 0)?.value).toBe('x');
    expect(sheet.getCell(1, 1)?.value).toBe(2);
    // Old content (row 1 "Pens") is gone.
    expect(sheet.getCell(1, 0)?.value).not.toBe('Pens');
    expect(target.sheets.size).toBe(1);
  });

  it('rejects unsupported file types without touching the workbook', async () => {
    const target = makeWorkbook();
    await expect(importWorkbookFile(target, asFile('hi', 'notes.txt'))).rejects.toThrow(/Unsupported file type/);
    expect(target.getSheet().getCell(1, 0)?.value).toBe('Pens');
  });
});

describe('sheets import loss report', () => {
  async function xlsxWithConditionalFormatting(): Promise<File> {
    const out = await exportWorkbookFile(makeWorkbook(), 'xlsx');
    const zip = await JSZip.loadAsync(out.data as Uint8Array);
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    zip.file(
      'xl/worksheets/sheet1.xml',
      xml.replace('</sheetData>', // (a colour scale of four stops: valid for the file format, not one the editor applies, so it is kept as written and reported; a rule of an unknown type is not kept at all, xlsx.cf.unsupported)
      `</sheetData><conditionalFormatting sqref="A1"><cfRule type="colorScale" priority="1"><colorScale>${'<cfvo type="num" val="1"/>'.repeat(4)}${'<color rgb="FF000000"/>'.repeat(4)}</colorScale></cfRule></conditionalFormatting>`)
    );
    return asFile(await zip.generateAsync({ type: 'uint8array' }), 'cf.xlsx');
  }

  it('inspectWorkbookFile adds that the file replaces the shared workbook for everyone only for a workbook in a room (inRoom), an .xlsx or a .csv', async () => {
    const bytes = new Uint8Array(readFileSync(resolve(__dirname, '../../../fixtures/xlsx/charts.xlsx')));
    const file = asFile(bytes, 'charts.xlsx');
    expect((await inspectWorkbookFile(file)).items.map((i) => i.id)).not.toContain('xlsx.package.roomReplaced');
    expect((await inspectWorkbookFile(file, { inRoom: false })).items.map((i) => i.id)).not.toContain('xlsx.package.roomReplaced');
    expect((await inspectWorkbookFile(file, { inRoom: true })).items.map((i) => i.id)).toContain('xlsx.package.roomReplaced');
    expect((await inspectWorkbookFile(asFile('a,b\n1,2', 'ok.csv'))).items).toEqual([]);
    expect((await inspectWorkbookFile(asFile('a,b\n1,2', 'ok.csv'), { inRoom: true })).items.map((i) => i.id)).toEqual(['xlsx.package.roomReplaced']);
  });

  it('a .csv opened into a shared workbook becomes the content of the room for the peers too, and says so', async () => {
    const identity = (n: string) => ({ userId: n, displayName: n, color: '#123456' });
    const a = makeWorkbook();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'csv-room' });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'csv-room' });
    await converge('the peers joined', [a, b], (w) => w.getData().sheets.map((sh) => sh.id));
    await expect(importWorkbookFile(a, asFile('x,y\n1,2', 'ok.csv'))).rejects.toMatchObject({ name: 'ImportError', code: 'room-replace-unconfirmed' });
    await expect(importWorkbookFile(a, asFile(new Uint8Array([1]), 'x.xlsx'), { replaceSharedWorkbook: false })).rejects.toMatchObject({ code: 'room-replace-unconfirmed' });
    expect(a.getSheet().getCell(0, 0)?.value).not.toBe('x');
    const { loss } = await importWorkbookFile(a, asFile('x,y\n1,2', 'ok.csv'), { replaceSharedWorkbook: true });
    expect(loss.items.map((i) => i.id)).toEqual(['xlsx.package.roomReplaced']);
    await waitFor('b holds the content of the replacing file', () => {
      expect(b.getSheet().getCell(0, 0)?.value).toBe('x');
      expect(b.getSheet().getCell(1, 1)?.value).toBe(2);
    });
    ha.detach();
    hb.detach();
  });

  it('a .csv opened into a room that has been replaced as often as a room can be is refused with a clear message, the workbook as it was', async () => {
    const identity = (n: string) => ({ userId: n, displayName: n, color: '#123456' });
    const a = makeWorkbook();
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'csv-room-limit' });
    ha.ydoc.getMap('meta').set('generation', { n: 256, id: 'limit1' });
    await expect(importWorkbookFile(a, asFile('x,y\n1,2', 'ok.csv'), { replaceSharedWorkbook: true })).rejects.toMatchObject({ name: 'ImportError', code: 'room-generation-limit' });
    expect(a.getSheet().getCell(0, 0)?.value).toBe('Item');
    ha.detach();
  });

  it('inspectWorkbookFile reports losses without touching the workbook', async () => {
    const wb = makeWorkbook();
    const report = await inspectWorkbookFile(await xlsxWithConditionalFormatting());
    expect(report.items.map((i) => i.id)).toEqual(['xlsx.conditionalFormatting']);
    expect(wb.getCellValue(undefined, 1, 1)).toBe(12);
  });

  it('importWorkbookFile returns the same report alongside the warnings', async () => {
    const wb = new WorkbookImpl('wb2', 'Other');
    const result = await importWorkbookFile(wb, await xlsxWithConditionalFormatting());
    expect(result.loss.items.map((i) => i.id)).toEqual(['xlsx.conditionalFormatting']);
    expect(wb.getCellValue(undefined, 1, 1)).toBe(12);
  });

  it('a clean file and a comma CSV report no loss; a semicolon CSV is flagged', async () => {
    const clean = await exportWorkbookFile(makeWorkbook(), 'xlsx');
    expect((await inspectWorkbookFile(asFile(clean.data, 'ok.xlsx'))).items).toEqual([]);
    expect((await inspectWorkbookFile(asFile('a,b\n1,2', 'ok.csv'))).items).toEqual([]);
    expect((await inspectWorkbookFile(asFile('a;b\n1;2', 'semi.csv'))).items.map((i) => i.id)).toEqual(['csv.delimiter']);
    const wb = new WorkbookImpl('wb3', 'X');
    expect((await importWorkbookFile(wb, asFile('a;b\n1;2', 'semi.csv'))).loss.items).toHaveLength(1);
  });

  it('rejects unsupported file types', async () => {
    await expect(inspectWorkbookFile(asFile('x', 'a.pdf'))).rejects.toThrow(/Unsupported/);
  });
});

describe('sheets file I/O: unsafe files', () => {
  const legacyXls = Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...Array(512).fill(0), ...Array.from('Workbook').flatMap((c) => [c.charCodeAt(0), 0])]);

  it('answers a legacy .xls with the reader\'s clear error instead of "unsupported type", and leaves the workbook alone', async () => {
    const wb = makeWorkbook();
    await expect(importWorkbookFile(wb, asFile(legacyXls, 'old.xls'))).rejects.toMatchObject({ name: 'ImportError', code: 'legacy-binary' });
    expect(wb.getSheet().getCell(1, 0)?.value).toBe('Pens');
    expect((await inspectWorkbookFile(asFile(legacyXls, 'old.xls'))).items).toEqual([]);
  });

  it('refuses a CSV over the size limit before reading it', async () => {
    const big = asFile('a,b', 'big.csv');
    Object.defineProperty(big, 'size', { value: 100 * 1024 * 1024 + 1 });
    const wb = makeWorkbook();
    await expect(importWorkbookFile(wb, big)).rejects.toMatchObject({ name: 'ImportError', code: 'size-limit' });
    await expect(importWorkbookFile(wb, big)).rejects.toThrow(/over the limit of 100 MB/);
    await expect(inspectWorkbookFile(big)).rejects.toMatchObject({ code: 'size-limit' });
    expect(wb.getSheet().getCell(1, 0)?.value).toBe('Pens');
  });
});

describe('CSV and TSV export and import options', () => {
  const sample = (): WorkbookImpl => {
    const wb = makeWorkbook();
    wb.getSheet().setCellValue(2, 0, 'a;b');
    wb.getSheet().setCellValue(2, 1, '=1+1');
    return wb;
  };

  it('exports with the delimiter and quoting of the format, a name and a type that fit', async () => {
    const semi = await exportWorkbookFile(sample(), 'csv-semicolon', 'Q');
    expect(semi).toMatchObject({ fileName: 'Q.csv', mimeType: 'text/csv;charset=utf-8', data: 'Item;Cost\nPens;12\n"a;b";\'=1+1' });
    const tsv = await exportWorkbookFile(sample(), 'tsv', 'Q');
    expect(tsv).toMatchObject({ fileName: 'Q.tsv', mimeType: 'text/tab-separated-values;charset=utf-8', data: 'Item\tCost\nPens\t12\na;b\t\'=1+1' });
    const quoted = await exportWorkbookFile(sample(), 'csv-quoted', 'Q');
    expect(quoted.data).toBe('"Item","Cost"\n"Pens","12"\n"a;b","\'=1+1"');
  });

  it('lets the export options override the format (a semicolon file under a .csv name, quote-all on a tsv)', async () => {
    expect((await exportWorkbookFile(sample(), 'csv', 'Q', { csv: { delimiter: ';' } })).data).toBe('Item;Cost\nPens;12\n"a;b";\'=1+1');
    expect((await exportWorkbookFile(sample(), 'tsv', 'Q', { csv: { quoteAll: true } })).data).toBe('"Item"\t"Cost"\n"Pens"\t"12"\n"a;b"\t"\'=1+1"');
  });

  it('opens a .tsv split at tabs, and a .csv at commas unless told another delimiter', async () => {
    const tsv = new WorkbookImpl('t', 'T');
    await importWorkbookFile(tsv, asFile('a\tb\n"c\td"\t2\n', 'data.tsv'));
    expect([tsv.getSheet().getCell(0, 1)?.value, tsv.getSheet().getCell(1, 0)?.value, tsv.getSheet().getCell(1, 1)?.value]).toEqual(['b', 'c\td', 2]);
    const semi = new WorkbookImpl('s', 'S');
    await importWorkbookFile(semi, asFile('a;b\n1;2\n', 'data.csv'), { csvDelimiter: ';' });
    expect([semi.getSheet().getCell(0, 1)?.value, semi.getSheet().getCell(1, 1)?.value]).toEqual(['b', 2]);
  });

  it('reads a UTF-8 or UTF-16 file by its byte order mark, and UTF-16 without one', async () => {
    const utf16 = (text: string, le: boolean, bom: boolean): Uint8Array => {
      const out: number[] = bom ? (le ? [0xff, 0xfe] : [0xfe, 0xff]) : [];
      for (const c of text) out.push(...(le ? [c.charCodeAt(0) & 255, c.charCodeAt(0) >> 8] : [c.charCodeAt(0) >> 8, c.charCodeAt(0) & 255]));
      return Uint8Array.from(out);
    };
    const files: Array<[string, Uint8Array]> = [
      ['utf8-bom', Uint8Array.from([0xef, 0xbb, 0xbf, ...Buffer.from('é,b\n1,2\n')])],
      ['utf16le-bom', utf16('é,b\n1,2\n', true, true)],
      ['utf16be-bom', utf16('é,b\n1,2\n', false, true)],
      ['utf16le', utf16('é,b\n1,2\n', true, false)],
      ['utf16be', utf16('é,b\n1,2\n', false, false)],
    ];
    for (const [name, bytes] of files) {
      const wb = new WorkbookImpl(name, name);
      const { loss } = await importWorkbookFile(wb, asFile(bytes, `${name}.csv`));
      expect([wb.getSheet().getCell(0, 0)?.value, wb.getSheet().getCell(0, 1)?.value, wb.getSheet().getCell(1, 1)?.value]).toEqual(['é', 'b', 2]);
      expect(loss.items).toEqual([]);
    }
  });

  it('accepting the delimiter the report offered opens the file in columns, and the report that comes back no longer has csv.delimiter', async () => {
    for (const [text, delimiter] of [['a;b\n1;2\n', ';'], ['a\tb\n1\t2\n', '\t']] as const) {
      const asked: Array<{ items: Array<{ id: string; delimiter?: string }> }> = [];
      const wb = new WorkbookImpl('w', 'W');
      const { loss } = await importWorkbookFile(wb, asFile(text, 'd.csv'), {
        confirmLoss: (report) => {
          asked.push(report);
          return { delimiter: report.items[0].delimiter as ';' | '\t' };
        },
      });
      expect(asked[0].items.map((i) => [i.id, i.delimiter])).toEqual([['csv.delimiter', delimiter]]);
      expect([wb.getSheet().getCell(0, 1)?.value, wb.getSheet().getCell(1, 1)?.value]).toEqual(['b', 2]);
      expect(loss).toEqual({ format: 'csv', items: [] });
    }
  });

  it('importing anyway leaves a semicolon file in one column and keeps the csv.delimiter item; an unknown delimiter in the answer is not used', async () => {
    for (const answer of [true, { delimiter: 'x' as ';' }]) {
      const wb = new WorkbookImpl('w', 'W');
      const { loss } = await importWorkbookFile(wb, asFile('a;b\n1;2\n', 'd.csv'), { confirmLoss: () => answer });
      expect(wb.getSheet().getCell(0, 0)?.value).toBe('a;b');
      expect(loss.items.map((i) => i.id)).toEqual(['csv.delimiter']);
    }
  });

  it('an accepted delimiter in a shared workbook keeps the room note in the report', async () => {
    const room = { getCollabHandle: () => ({}), _assertRoomReplaceable: () => undefined, setData: () => undefined, _mirrorLoadToRoom: () => undefined, id: 'r', name: 'R' } as unknown as WorkbookImpl;
    const { loss } = await importWorkbookFile(room, asFile('a;b\n', 'd.csv'), { replaceSharedWorkbook: true, confirmLoss: () => ({ delimiter: ';' }) });
    expect(loss.items.map((i) => i.id)).toEqual(['xlsx.package.roomReplaced']);
  });

  it('a falsy answer (a host that returns nothing) declines', async () => {
    const wb = makeWorkbook();
    await expect(importWorkbookFile(wb, asFile('a,b\n', 'd.csv'), { confirmLoss: () => undefined as unknown as boolean })).rejects.toMatchObject({ code: 'declined' });
    expect(wb.getSheet().getCell(1, 0)?.value).toBe('Pens');
  });

  it('inspects a .tsv for tabs and a .csv for the delimiter asked, and refuses a .tsv over the size limit like a .csv', async () => {
    expect((await inspectWorkbookFile(asFile('a\tb\n1\t2\n', 'd.tsv'))).items).toEqual([]);
    expect((await inspectWorkbookFile(asFile('a,b\n1,2\n', 'd.tsv'))).items[0]).toMatchObject({ id: 'csv.delimiter', delimiter: ',' });
    expect((await inspectWorkbookFile(asFile('a;b\n1;2\n', 'd.csv'), { csvDelimiter: ';' })).items).toEqual([]);
    const big = asFile('a', 'big.tsv');
    Object.defineProperty(big, 'size', { value: 100 * 1024 * 1024 + 1 });
    await expect(importWorkbookFile(makeWorkbook(), big)).rejects.toMatchObject({ code: 'size-limit' });
  });

  it('names the three accepted types when a file is none of them', async () => {
    await expect(importWorkbookFile(makeWorkbook(), asFile('x', 'a.txt'))).rejects.toThrow('Open an .xlsx, .csv or .tsv file.');
    await expect(inspectWorkbookFile(asFile('x', 'a.txt'))).rejects.toThrow('Open an .xlsx, .csv or .tsv file.');
    // (a name with no extension at all)
    await expect(importWorkbookFile(makeWorkbook(), asFile('x', 'noextension'))).rejects.toThrow('Unsupported file type: ".?"');
    await expect(inspectWorkbookFile(asFile('x', 'noextension'))).rejects.toThrow('Unsupported file type: ".?"');
  });
});

describe('importWorkbookFile limits', () => {
  it('passes the reader limits on: a file over a limit loses cells and says so in the loss it returns, with the limit that raises it', async () => {
    const bytes = (await exportWorkbookFile(makeWorkbook(), 'xlsx')).data as Uint8Array;
    const cut = new WorkbookImpl('w', 'W');
    const { loss } = await importWorkbookFile(cut, asFile(bytes, 'b.xlsx'), { limits: { maxTotalCells: 2 } });
    expect(loss.items).toContainEqual(expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: 'sheet(s) cut at the cell limit', effect: expect.stringContaining('maxTotalCells (2)') }));
    expect(cut.getSheet().getCell(1, 1)).toBeUndefined();

    // the default limits (and no options at all) keep everything
    const whole = new WorkbookImpl('w', 'W');
    const result = await importWorkbookFile(whole, asFile(bytes, 'b.xlsx'));
    expect(result.loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit')).toEqual([]);
    expect(whole.getSheet().getCell(1, 1)?.value).toBe(12);
    const raised = new WorkbookImpl('w', 'W');
    await importWorkbookFile(raised, asFile(bytes, 'b.xlsx'), { limits: { maxTotalCells: 100 } });
    expect(raised.getSheet().getCell(1, 1)?.value).toBe(12);
  });

  it('refuses a file over a limit the host lowered, with the reader\'s own error', async () => {
    const bytes = (await exportWorkbookFile(makeWorkbook(), 'xlsx')).data as Uint8Array;
    await expect(importWorkbookFile(new WorkbookImpl('w', 'W'), asFile(bytes, 'b.xlsx'), { limits: { maxEntries: 1 } })).rejects.toMatchObject({ code: 'size-limit' });
  });

  it('keeps the results the file saved unless the host asks to recalculate on load', async () => {
    // a file whose saved result for B1 is not what the engine computes
    const JSZip = (await import('jszip')).default;
    const zip = await JSZip.loadAsync((await exportWorkbookFile(makeWorkbook(), 'xlsx')).data as Uint8Array);
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    zip.file(
      'xl/worksheets/sheet1.xml',
      xml.replace(/<sheetData>[\s\S]*<\/sheetData>/, '<sheetData><row r="1"><c r="A1"><v>10</v></c><c r="B1" t="str"><f>A1*2</f><v>SAVED</v></c></row></sheetData>')
    );
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    const kept = new WorkbookImpl('w', 'W');
    await importWorkbookFile(kept, asFile(bytes, 'f.xlsx'));
    expect(kept.getSheet().getCell(0, 1)?.value).toBe('SAVED');
    const recalculated = new WorkbookImpl('w', 'W');
    await importWorkbookFile(recalculated, asFile(bytes, 'f.xlsx'), { recalculateOnLoad: true });
    expect(recalculated.getSheet().getCell(0, 1)?.value).toBe(20);
  });

  it('takes the array budget from maxArrayCells and reports what it cut', async () => {
    const zip = await JSZip.loadAsync((await exportWorkbookFile(makeWorkbook(), 'xlsx')).data as Uint8Array);
    zip.file(
      'xl/worksheets/sheet1.xml',
      (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace(
        /<sheetData>[\s\S]*<\/sheetData>/,
        '<sheetData><row r="1"><c r="A1"><f t="array" ref="A1:B2">1+1</f><v>2</v></c></row></sheetData>'
      )
    );
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    const kept = new WorkbookImpl('w', 'W');
    const { loss } = await importWorkbookFile(kept, asFile(bytes, 'f.xlsx'), { maxArrayCells: 2 });
    expect(kept.getSheet().getCell(0, 0)?.cachedOnly).toBe(true);
    expect(loss.items.find((i) => i.id === 'xlsx.package.sizeLimit')?.effect).toContain('over 2 cells');
    const whole = new WorkbookImpl('w', 'W');
    await importWorkbookFile(whole, asFile(bytes, 'f.xlsx'));
    expect(whole.getSheet().getCell(0, 0)?.cachedOnly).toBeUndefined();
  });

  it('takes the style limit from maxStyles and reports what it cut', async () => {
    const wb = makeWorkbook();
    for (let i = 0; i < 5; i++) {
      wb.setCell(undefined, i, 0, { value: i, style: { backgroundColor: `#00000${i}` } } as never);
    }
    const bytes = (await exportWorkbookFile(wb, 'xlsx')).data as Uint8Array;
    const kept = new WorkbookImpl('w', 'W');
    const { loss } = await importWorkbookFile(kept, asFile(bytes, 'f.xlsx'), { maxStyles: 2 });
    expect(loss.items.find((i) => i.id === 'xlsx.package.sizeLimit')?.effect).toContain('maxStyles');
    const whole = new WorkbookImpl('w', 'W');
    expect((await importWorkbookFile(whole, asFile(bytes, 'f.xlsx'))).loss.items.some((i) => i.id === 'xlsx.package.sizeLimit')).toBe(false);
  });

  it('does not use the limits for a CSV', async () => {
    const wb = new WorkbookImpl('w', 'W');
    await importWorkbookFile(wb, asFile('a,b\n1,2\n', 'd.csv'), { limits: { maxTotalCells: 1 } });
    expect(wb.getSheet().getCell(1, 1)?.value).toBe(2);
  });
});

describe('the worker options of importWorkbookFile (S20)', () => {
  it('workerOptions keeps the options that were given and leaves out the others', () => {
    expect(workerOptions({})).toEqual({});
    const signal = new AbortController().signal;
    const createWorker = (): never => {
      throw new Error('unused');
    };
    const applyChange = (run: () => void): void => run();
    expect(workerOptions({ signal, createWorker, memoryBudget: 0, chunkCells: 5, stallTimeoutMs: 1, startTimeoutMs: 2, onProgress: undefined, applyChange })).toEqual({
      applyChange,
      signal,
      createWorker,
      memoryBudget: 0,
      chunkCells: 5,
      stallTimeoutMs: 1,
      startTimeoutMs: 2,
    });
  });

  it('reads an .xlsx in the worker it is given (same workbook as without), reports progress, and a memory budget cuts into the loss', async () => {
    const bytes = (await exportWorkbookFile(makeWorkbook(), 'xlsx')).data as Uint8Array;
    const plain = new WorkbookImpl('p', 'P');
    await importWorkbookFile(plain, asFile(bytes, 'b.xlsx'));
    const phases: string[] = [];
    const viaWorker = new WorkbookImpl('w', 'W');
    await importWorkbookFile(viaWorker, asFile(bytes, 'b.xlsx'), { createWorker: () => channelWorker(), onProgress: (p) => p.phase !== 'build' && phases.push(`${p.phase}:${p.mainThread}`) });
    expect(phases).toContain('start:false');
    expect(phases[phases.length - 1]).toBe('finish:false');
    for (const [r, c] of [[0, 0], [0, 1], [1, 0], [1, 1]]) expect(viaWorker.getSheet().getCell(r, c)?.value).toBe(plain.getSheet().getCell(r, c)?.value);
    const cut = new WorkbookImpl('c', 'C');
    const { loss } = await importWorkbookFile(cut, asFile(bytes, 'b.xlsx'), { createWorker: () => channelWorker(), memoryBudget: 512 * 2 });
    expect(loss.items.find((i) => i.label === 'sheet(s) cut at the cell limit')?.effect).toContain('memoryBudget');
  });

  it('is cancelled by the signal with the workbook untouched, and a .csv ignores the worker options', async () => {
    const bytes = (await exportWorkbookFile(makeWorkbook(), 'xlsx')).data as Uint8Array;
    const wb = makeWorkbook();
    const controller = new AbortController();
    controller.abort();
    await expect(importWorkbookFile(wb, asFile(bytes, 'b.xlsx'), { signal: controller.signal })).rejects.toMatchObject({ name: 'ImportError', code: 'cancelled' });
    expect(wb.getSheet().getCell(1, 0)?.value).toBe('Pens');
    const csv = new WorkbookImpl('c', 'C');
    await importWorkbookFile(csv, asFile('x,y\n1,2\n', 'd.csv'), { createWorker: () => channelWorker(), memoryBudget: 1 });
    expect(csv.getSheet().getCell(0, 0)?.value).toBe('x');
  });
});

describe('importWorkbookFile: the question before the read', () => {
  it('asks confirmLoss with the report for an .xlsx before anything is read, and a no is an ImportError with code declined, the workbook untouched', async () => {
    const bytes = (await exportWorkbookFile(makeWorkbook(), 'xlsx')).data as Uint8Array;
    const wb = makeWorkbook();
    const asked: unknown[] = [];
    const phases: string[] = [];
    await expect(
      importWorkbookFile(wb, asFile(bytes, 'b.xlsx'), { createWorker: () => channelWorker(), onProgress: (p) => phases.push(p.phase), confirmLoss: (r) => (asked.push(r), false) })
    ).rejects.toMatchObject({ name: 'ImportError', code: 'declined' });
    expect(asked).toEqual([{ format: 'xlsx', items: [] }]);
    expect(phases).not.toContain('cells');
    expect(wb.getSheet().getCell(1, 0)?.value).toBe('Pens');
    const target = new WorkbookImpl('t', 'T');
    await importWorkbookFile(target, asFile(bytes, 'b.xlsx'), { confirmLoss: () => true });
    expect(target.getSheet().getCell(1, 0)?.value).toBe('Pens');
  });

  it('gives the bytes to the worker by transfer (the file is held once) and a worker that scans is asked for the report there', async () => {
    const bytes = (await exportWorkbookFile(makeWorkbook(), 'xlsx')).data as Uint8Array;
    const sent: Array<{ bytes?: Uint8Array; transfer?: unknown[] }> = [];
    const wb = new WorkbookImpl('w', 'W');
    await importWorkbookFile(wb, asFile(bytes, 'b.xlsx'), {
      createWorker: () => {
        const worker = channelWorker(true);
        const post = worker.postMessage.bind(worker);
        worker.postMessage = (message, transfer) => {
          const m = message as { type: string; bytes?: Uint8Array; options?: { scan?: boolean } };
          if (m.type === 'import') sent.push({ bytes: m.bytes, transfer });
          post(message, transfer);
        };
        return worker;
      },
      confirmLoss: () => true,
    });
    expect(sent).toHaveLength(1);
    expect(sent[0].transfer).toHaveLength(1);
    expect(wb.getSheet().getCell(1, 0)?.value).toBe('Pens');
  });

  it('asks about a .csv too (the report is the CSV\'s, with the room note in a shared workbook), and a no leaves the workbook as it was', async () => {
    const wb = makeWorkbook();
    const asked: unknown[] = [];
    await expect(importWorkbookFile(wb, asFile('x,y\n1,2\n', 'd.csv'), { confirmLoss: (r) => (asked.push(r), false) })).rejects.toMatchObject({ code: 'declined' });
    expect(asked).toHaveLength(1);
    expect(wb.getSheet().getCell(1, 0)?.value).toBe('Pens');
    const csv = new WorkbookImpl('c', 'C');
    await importWorkbookFile(csv, asFile('x,y\n1,2\n', 'd.csv'), { confirmLoss: () => true });
    expect(csv.getSheet().getCell(0, 0)?.value).toBe('x');
    const room = { getCollabHandle: () => ({}), _assertRoomReplaceable: () => undefined } as unknown as WorkbookImpl;
    const noted: Array<{ items: Array<{ id: string }> }> = [];
    await expect(importWorkbookFile(room, asFile('x,y\n', 'd.csv'), { replaceSharedWorkbook: true, confirmLoss: (r) => (noted.push(r), false) })).rejects.toMatchObject({ code: 'declined' });
    expect(noted[0].items.map((i) => i.id)).toContain('xlsx.package.roomReplaced');
  });
});
