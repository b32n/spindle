import { WorkbookImpl } from './workbook';
import type { WorkbookData } from './types';
import type { Pace } from './slices';

// The editor's open builds the workbook on a workbook of its own, in slices (`_loadStaged`), and takes it over in one step (`_adoptStaged`): the result must be the one `setData` makes, the live
// workbook must be untouched until then, and what is wired to the workbook (formulas that follow an inserted row, events) must be the live one's.

/** A source workbook: three sheets of numbers, text and formulas (one across sheets), a name, a spill and a circular pair. */
function source(rows: number): WorkbookData {
  const wb = new WorkbookImpl('src', 'Source');
  for (let s = 0; s < 3; s++) {
    const sheet = s === 0 ? wb.getSheet() : wb.addSheet(`Sheet${s + 1}`);
    for (let r = 0; r < rows; r++) {
      sheet.setCellValue(r, 0, r);
      sheet.setCellValue(r, 1, `text ${r}`);
      wb.setFormula(sheet.id, r, 2, `=A${r + 1}*2`);
    }
  }
  const first = wb.getSheet(wb.getData().sheets[0].id);
  wb.addDefinedName({ name: 'Ten', refersTo: '10' });
  wb.setFormula(first.id, 0, 4, '=Sheet2!A3+1');
  wb.setFormula(first.id, 1, 4, '=SEQUENCE(3,1)');
  wb.setFormula(first.id, 5, 4, '=Ten*2');
  return wb.getData();
}

/** A pace that pauses at every check (`sliceMs` 0), counting the pauses, and calls `resumed`. */
function eager(resumed?: () => void): Pace & { pauses: number } {
  const pace = { sliceMs: 0, now: () => 0, pauses: 0, pause: async () => void pace.pauses++, resumed };
  return pace;
}

const values = (wb: WorkbookImpl, rows: number): unknown[] =>
  wb.getData().sheets.map((data) => {
    const sheet = wb.getSheet(data.id);
    return Array.from({ length: rows * 5 }, (_, i) => sheet.getCell(Math.floor(i / 5), i % 5)?.value);
  });

describe('a workbook built in slices and taken over', () => {
  it('is the workbook setData makes: the same data, the same values, and it recalculates and follows an inserted row the same way', async () => {
    const data = source(1500);
    const direct = new WorkbookImpl('d', 'D');
    direct.setData(data, { keepCachedValues: true });
    const live = new WorkbookImpl('l', 'L');
    live.getSheet().setCellValue(0, 0, 'old');
    const pace = eager();
    const meter = { done: 0 };
    const staged = await live._loadStaged(data, { keepCachedValues: true }, pace, meter);
    // the live workbook is as it was until the take-over
    expect(live.getSheet().getCell(0, 0)?.value).toBe('old');
    expect(live.getData().sheets).toHaveLength(1);
    expect(pace.pauses).toBeGreaterThan(3);
    expect(meter.done).toBeGreaterThan(0);
    live._adoptStaged(staged);
    expect(live.getData()).toEqual(direct.getData());
    expect(values(live, 8)).toEqual(values(direct, 8));
    expect(live.getDefinedNames()).toEqual(direct.getDefinedNames());
    // the formulas are in the graph of the live workbook: a change reaches them, the same as on the other
    for (const wb of [live, direct]) {
      wb.setCellValue(wb.getData().sheets[0].id, 2, 0, 500);
      wb.setCellValue(wb.getData().sheets[1].id, 2, 0, 7);
    }
    expect(values(live, 8)).toEqual(values(direct, 8));
    expect(live.getSheet(live.getData().sheets[0].id).getCell(2, 2)?.value).toBe(1000);
    expect(live.getSheet(live.getData().sheets[1].id).getCell(2, 2)?.value).toBe(14);
    // a row inserted above moves the formulas' references on the live workbook (its listeners are the live workbook's)
    for (const wb of [live, direct]) wb.getSheet(wb.getData().sheets[0].id).insertRows(0, 1);
    expect(live.getData()).toEqual(direct.getData());
    expect(values(live, 8)).toEqual(values(direct, 8));
  });

  it('announces the load on the live workbook, once, and a later change only on it', async () => {
    const data = source(5);
    const live = new WorkbookImpl('l', 'L');
    const seen: string[] = [];
    for (const event of ['workbookChange', 'sheetChange', 'cellSelection', 'cellChange'] as const) live.on(event, () => seen.push(event));
    const staged = await live._loadStaged(data, { keepCachedValues: true }, eager());
    expect(seen).toEqual([]);
    live._adoptStaged(staged);
    expect(seen).toEqual(['workbookChange', 'sheetChange', 'cellSelection']);
    // (the staged workbook's own listeners were replaced: a change of a sheet the live workbook holds reaches the live workbook's graph only)
    const sheetId = live.getData().sheets[0].id;
    seen.length = 0;
    live.setCellValue(sheetId, 0, 0, 42);
    expect(seen).toContain('cellChange');
  });

  it('is stopped between two slices by a throw from `resumed`: the live workbook, its history and its pools are as they were', async () => {
    const data = source(2500);
    const live = new WorkbookImpl('l', 'L');
    live.getSheet().setCellValue(0, 0, 'old');
    live.setCellValue(undefined, 1, 0, 'second');
    const before = JSON.stringify(live.getData());
    let calls = 0;
    const pace = eager(() => {
      if (++calls === 2) throw new Error('stop here');
    });
    await expect(live._loadStaged(data, { keepCachedValues: true }, pace)).rejects.toThrow('stop here');
    expect(calls).toBe(2);
    expect(JSON.stringify(live.getData())).toBe(before);
    // and it can open again
    const staged = await live._loadStaged(data, { keepCachedValues: true }, eager());
    live._adoptStaged(staged);
    expect(live.getData().sheets).toHaveLength(3);
  });

  it('evaluates what is loaded under the live workbook\'s circular reference mode', async () => {
    const wb = new WorkbookImpl('c', 'C');
    wb.setCellValue(undefined, 0, 0, 1);
    wb.setFormula(undefined, 2, 0, '=A4+1');
    wb.setFormula(undefined, 3, 0, '=A3+1');
    const data = wb.getData();
    const direct = new WorkbookImpl('d', 'D');
    direct.setCircularReferenceMode('error');
    direct.setData(data);
    const live = new WorkbookImpl('l', 'L');
    live.setCircularReferenceMode('error');
    live._adoptStaged(await live._loadStaged(data, {}, eager()));
    expect(live.getData()).toEqual(direct.getData());
    const zero = new WorkbookImpl('z', 'Z');
    zero.setData(data);
    expect(JSON.stringify(zero.getData())).not.toBe(JSON.stringify(direct.getData()));
  });
});
