import type { CfKind } from './conditional-format';
import { CF_SCAN_CHUNK, CellWalker, MAX_CF_FORMULA_COST, MAX_CF_RUN_OUTPUT, MAX_CF_SLOW_REMEMBERED, MAX_CF_STATS_RETAINED, scanCells } from './cf-eval';
import type { SheetImpl } from './sheet';
import { BOLD, CfFixture, isBold } from './test-support/cf-eval-support';

// The statistics of a rule and the cost of its formulas are charged to the frame (S17, WP5): the walk of a rule's ranges is resumable and shared, an edit outside the ranges does not make it again, a rule is not applied until its
// walk is complete, a formula too expensive to run is not run, and a volatile threshold is made again for each frame. Everything through the real workbook, rules and painter, with small limits.

const scale: CfKind = { kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] };
const many = (n: number, value: (i: number) => unknown = (i) => i): CfFixture => {
  const f = new CfFixture();
  f.put(0, Array.from({ length: n }, (_, i) => value(i)));
  return f;
};
/** Count the calls of `getCell` of the sheet (the walk of the ranges reads each cell with it). */
function countGets(sheet: SheetImpl): { calls: () => number; during: (run: () => void) => number } {
  let calls = 0;
  const real = sheet.getCell.bind(sheet);
  sheet.getCell = (row: number, col: number) => {
    calls++;
    return real(row, col);
  };
  // (an edit reads cells of its own: `during` counts the reads of what is run, the walk's)
  return { calls: () => calls, during: (run) => ((calls = 0), run(), calls) };
}

describe('CellWalker', () => {
  it('walks the stored cells of the ranges in steps: it stops where the caller says and the next step goes on from the next cell, each cell once', () => {
    const f = many(3 * CF_SCAN_CHUNK + 10);
    const seen: unknown[] = [];
    const walker = new CellWalker(f.sheet, [{ startRow: 0, startCol: 0, endRow: 3 * CF_SCAN_CHUNK + 9, endCol: 0 }], 1_000_000, (v) => seen.push(v));
    const told: number[] = [];
    // (stop after the first chunk, then after the second, then let it run)
    let steps = 0;
    expect(walker.step((n) => (told.push(n), ++steps >= 3))).toBe('more');
    expect(seen).toHaveLength(CF_SCAN_CHUNK);
    expect(walker.step((n) => (told.push(n), false))).toBe('more');
    expect(seen).toHaveLength(2 * CF_SCAN_CHUNK);
    expect(walker.step((n) => (told.push(n), true))).toBe('done');
    expect(seen).toEqual(Array.from({ length: 3 * CF_SCAN_CHUNK + 10 }, (_, i) => i));
    // (every chunk was charged, and the rest at the end)
    expect(told).toEqual([CF_SCAN_CHUNK, CF_SCAN_CHUNK, CF_SCAN_CHUNK, 10]);
  });

  it('walks the stored cells when they are fewer than the range holds, in steps too, and is over the bound when it passes it', () => {
    const f = many(2 * CF_SCAN_CHUNK + 5);
    const seen: unknown[] = [];
    const big = [{ startRow: 10, startCol: 0, endRow: 10_000_000, endCol: 3 }];
    const walker = new CellWalker(f.sheet, big, 1_000_000, (v) => seen.push(v));
    expect(walker.step(() => false)).toBe('more');
    expect(walker.step(() => true)).toBe('done');
    expect(seen).toHaveLength(2 * CF_SCAN_CHUNK + 5 - 10);
    expect(new CellWalker(f.sheet, big, 100, () => undefined).step(() => true)).toBe('over');
    expect(new CellWalker(f.sheet, [{ startRow: 0, startCol: 0, endRow: 1000, endCol: 0 }], 100, () => undefined).step(() => true)).toBe('over');
    // (the whole walk in one go: scanCells)
    expect(scanCells(f.sheet, big, 1_000_000, () => undefined)).toBe(true);
    expect(scanCells(f.sheet, big, 3, () => undefined)).toBe(false);
  });
});

describe('the statistics are charged to the frame and the walk goes on over several', () => {
  it.each([
    ['top10', { kind: 'top10', rank: 2 }],
    ['aboveAverage', { kind: 'aboveAverage' }],
    ['duplicateValues', { kind: 'duplicateValues' }],
    ['colorScale', scale],
    ['dataBar', { kind: 'dataBar', min: { type: 'min' }, max: { type: 'max' }, color: '#638ec6' }],
    ['iconSet', { kind: 'iconSet', iconSet: '3Arrows', thresholds: [{ type: 'percent', value: 0 }, { type: 'percent', value: 33 }, { type: 'percent', value: 67 }] }],
  ] as Array<[string, CfKind]>)('%s: nothing is applied while its walk goes on, the same as a walk in one go when it is done', (_name, kind) => {
    const n = 3 * CF_SCAN_CHUNK;
    const values = (i: number): number => (i * 37) % 11;
    const reference = many(n, values);
    reference.add(kind, { format: BOLD, ranges: [[0, 0, n - 1, 0]] }).apply();
    const whole = reference.paint();
    whole.begin();
    const wanted = Array.from({ length: n }, (_, r) => JSON.stringify(whole.resolve(r, 0, { value: values(r) })));
    const f = many(n, values);
    f.add(kind, { format: BOLD, ranges: [[0, 0, n - 1, 0]] }).apply();
    const painter = f.paint({ limits: { workPerFrame: 400 } });
    // (the first frame cannot finish the walk: no cell has a format, and the cells waited)
    painter.begin();
    const first = Array.from({ length: n }, (_, r) => painter.resolve(r, 0, { value: values(r) }));
    expect(first.every((p) => p === undefined)).toBe(true);
    expect(painter.status.overBudget).toBeGreaterThan(0);
    // (the frames go on until none was cut: then every cell is what the walk in one go gave)
    let frames = 1;
    let got: string[] = [];
    do {
      painter.status.overBudget = 0;
      painter.begin();
      got = Array.from({ length: n }, (_, r) => JSON.stringify(painter.resolve(r, 0, { value: values(r) })));
      frames++;
    } while (painter.status.overBudget > 0 && frames < 50);
    expect(frames).toBeGreaterThan(2);
    expect(got).toEqual(wanted);
  });

  it('a rule whose walk does not fit a frame is not applied until the walk is done: its cells wait (counted, the host told once for a frame) and the next frames go on where the walk stopped', () => {
    const n = 5 * CF_SCAN_CHUNK;
    const f = many(n);
    f.add({ kind: 'top10', rank: 3 }, { format: BOLD, ranges: [[0, 0, n - 1, 0]] }).apply();
    let told = 0;
    // (one chunk of the walk takes the whole frame's work)
    const painter = f.paint({ limits: { workPerFrame: 500 }, onInvalidate: () => told++ });
    const gets = countGets(f.sheet);
    const frames: number[][] = [];
    for (let frame = 0; frame < 20; frame++) {
      painter.begin();
      const bold = [n - 1, n - 2, n - 3, 0, 1].filter((r) => isBold(painter.resolve(r, 0, { value: r })));
      frames.push(bold);
      if (painter.status.overBudget === 0) break;
      painter.status.overBudget = 0;
    }
    // (the first frames gave nothing: the rule was not applied while its walk was going on; the last gave the top three)
    expect(frames[0]).toEqual([]);
    expect(frames.length).toBeGreaterThan(2);
    expect(frames[frames.length - 1]).toEqual([n - 1, n - 2, n - 3]);
    expect(told).toBe(frames.length - 1);
    // (the walk read each cell once, however many frames it took)
    expect(gets.calls()).toBe(n);
  });

  it('rules with the same ranges share one walk (a thousand cells are read once for the top ten, the average and the colour scale), and the rules about repeats have their own', () => {
    const f = many(1000, (i) => i % 7);
    const ranges: Array<[number, number, number, number]> = [[0, 0, 999, 0]];
    f.add({ kind: 'top10', rank: 3 }, { format: BOLD, ranges });
    f.add({ kind: 'aboveAverage' }, { format: { italic: true }, ranges });
    f.add(scale, { ranges });
    f.add({ kind: 'duplicateValues' }, { format: { underline: true }, ranges }).apply();
    const painter = f.paint();
    const gets = countGets(f.sheet);
    painter.begin();
    painter.resolve(0, 0, { value: 0 });
    painter.resolve(6, 0, { value: 6 });
    expect(gets.calls()).toBe(2000);
    // (the same rules over ranges that are written differently are another walk, and the same ranges over another rule's are one)
    const g = many(100);
    g.add({ kind: 'top10', rank: 1 }, { format: BOLD, ranges: [[0, 0, 49, 0], [50, 0, 99, 0]] });
    g.add({ kind: 'aboveAverage' }, { format: BOLD, ranges: [[0, 0, 99, 0]] }).apply();
    const painter2 = g.paint();
    const gets2 = countGets(g.sheet);
    painter2.begin();
    painter2.resolve(0, 0, { value: 0 });
    expect(gets2.calls()).toBe(200);
  });

  it('an edit of a cell outside the ranges does not make the walk again, one inside does (and the rule is right after it), and so does a clear', () => {
    const f = many(300);
    f.put(2, [1, 2, 3]);
    f.add({ kind: 'top10', rank: 1 }, { format: BOLD, ranges: [[0, 0, 299, 0]] }).apply();
    const painter = f.paint();
    const gets = countGets(f.sheet);
    const bold = (): number[] => {
      painter.begin();
      return [0, 298, 299].filter((r) => isBold(painter.resolve(r, 0, { value: r === 0 ? 0 : r })));
    };
    let seen: number[] = [];
    expect(gets.during(() => (seen = bold()))).toBe(300);
    expect(seen).toEqual([299]);
    // outside the ranges: another column, a row below
    f.wb.setCellValue(undefined, 5, 2, 99);
    f.wb.setCellValue(undefined, 400, 0, 5000);
    expect(gets.during(() => (seen = bold()))).toBe(0);
    expect(seen).toEqual([299]);
    // inside: the cell's own change makes the walk again (the resolved value is the one given, the statistics are the sheet's)
    f.wb.setCellValue(undefined, 10, 0, 1000);
    expect(gets.during(() => (seen = bold()))).toBe(300);
    // (row 10 is the top one now)
    expect(seen).toEqual([]);
    painter.begin();
    expect(isBold(painter.resolve(10, 0, { value: 1000 }))).toBe(true);
    expect(isBold(painter.resolve(299, 0, { value: 299 }))).toBe(false);
  });

  it('a formula cell of the ranges that is calculated again (its precedent changed outside the ranges) is a change inside them: the statistics follow it', () => {
    const f = many(10);
    f.put(2, [5]);
    f.wb.setFormula(undefined, 0, 0, '=C1');
    f.add({ kind: 'top10', rank: 1 }, { format: BOLD, ranges: [[0, 0, 9, 0]] }).apply();
    const painter = f.paint();
    painter.begin();
    expect(isBold(painter.resolve(0, 0))).toBe(false);
    f.wb.setCellValue(undefined, 0, 2, 100);
    painter.begin();
    expect(isBold(painter.resolve(0, 0))).toBe(true);
  });

  it('a change that is not of a cell (a name, a sheet) keeps the walks: nothing is read again', () => {
    const f = many(40);
    f.add({ kind: 'top10', rank: 1 }, { format: BOLD, ranges: [[0, 0, 39, 0]] }).apply();
    const painter = f.paint();
    const gets = countGets(f.sheet);
    const ask = (): void => {
      painter.begin();
      painter.resolve(39, 0, { value: 39 });
    };
    expect(gets.during(ask)).toBe(40);
    f.wb.addSheet('Other');
    f.wb.addDefinedName({ name: 'Anything', refersTo: 'Sheet1!$A$1' });
    expect(gets.during(ask)).toBe(0);
  });

  it('a change of the rules or of the lines drops the walks, and a sheet that cannot tell which cells changed (no log) drops them for any change', () => {
    const f = many(50);
    f.add({ kind: 'top10', rank: 1 }, { format: BOLD, ranges: [[0, 0, 49, 0]] }).apply();
    const painter = f.paint();
    const gets = countGets(f.sheet);
    const ask = (): void => {
      painter.begin();
      painter.resolve(0, 0, { value: 0 });
    };
    expect(gets.during(ask)).toBe(50);
    f.sheet.insertRows(60, 1);
    expect(gets.during(ask)).toBe(50);
    // (a sheet with no log of its cells: the painter cannot tell)
    const bare = f.sheet as unknown as { getCellsVersion?: unknown; getCellChangesSince?: unknown };
    bare.getCellsVersion = undefined;
    bare.getCellChangesSince = undefined;
    f.wb.setCellValue(undefined, 100, 5, 1);
    expect(gets.during(ask)).toBe(50);
    f.wb.setCellValue(undefined, 100, 5, 2);
    expect(gets.during(ask)).toBe(50);
  });

  it('thresholds that are formulas are made again when anything changed (not the walk), also for a cell the formula reads outside the ranges', () => {
    const f = many(10);
    f.put(2, [3]);
    f.add((m) => ({ kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'formula', formula: m('$C$1') }, color: '#ffffff' }] }), { ranges: [[0, 0, 9, 0]] }).apply();
    const painter = f.paint();
    const gets = countGets(f.sheet);
    let before: string | undefined;
    let after: string | undefined;
    expect(gets.during(() => (painter.begin(), (before = painter.resolve(2, 0, { value: 2 })?.fill)))).toBe(10 + 1);
    f.wb.setCellValue(undefined, 0, 2, 9);
    // (the walk was not made again, the formula was read again: the cell it reads is outside the ranges)
    expect(gets.during(() => (painter.begin(), (after = painter.resolve(2, 0, { value: 2 })?.fill)))).toBe(1);
    expect(after).not.toBe(before);
  });

  it('a walk that would take the painter over what it may hold is treated as over the bound: its rules are not applied and it is counted, once for each rule', () => {
    expect(MAX_CF_STATS_RETAINED).toBe(4_000_000);
    const f = many(40);
    f.add({ kind: 'top10', rank: 1 }, { format: BOLD, id: 'a', ranges: [[0, 0, 19, 0]] });
    f.add({ kind: 'top10', rank: 1 }, { format: BOLD, id: 'b', ranges: [[20, 0, 39, 0]] }).apply();
    const painter = f.paint({ limits: { statsRetained: 25 } });
    painter.begin();
    expect(isBold(painter.resolve(19, 0, { value: 19 }))).toBe(true);
    expect(isBold(painter.resolve(39, 0, { value: 39 }))).toBe(false);
    expect(painter.status.overScan).toBe(1);
    painter.resolve(38, 0, { value: 38 });
    expect(painter.status.overScan).toBe(1);
  });
});

describe('volatile thresholds', () => {
  it('a threshold with a volatile function is made again for each frame (and not within one), and one without keeps its number', () => {
    const f = many(10);
    const bar = (m: (t: string) => ReturnType<CfFixture['f']>, text: string): CfKind => ({ kind: 'dataBar', min: { type: 'num', value: 0 }, max: { type: 'formula', formula: m(text) }, color: '#638ec6', minLength: 0, maxLength: 100 });
    f.add((m) => bar(m, 'RAND()*100'), { ranges: [[0, 0, 4, 0]] });
    f.add((m) => bar(m, '50'), { ranges: [[5, 0, 9, 0]] }).apply();
    const random = jest.spyOn(Math, 'random');
    try {
      const painter = f.paint();
      const lengths: number[][] = [];
      for (const r of [0.2, 0.9]) {
        random.mockReturnValue(r);
        painter.begin();
        lengths.push([painter.resolve(2, 0, { value: 20 })?.bar?.length ?? -1, painter.resolve(7, 0, { value: 20 })?.bar?.length ?? -1]);
        // (within the frame the cells have the same threshold)
        expect(painter.resolve(3, 0, { value: 20 })?.bar?.length).toBe(lengths[lengths.length - 1][0]);
      }
      // (RAND()*100 is 20 then 90: the bar of 20 is 1 and then 20/90)
      expect(lengths[0][0]).toBeCloseTo(1, 5);
      expect(lengths[1][0]).toBeCloseTo(20 / 90, 5);
      expect(lengths[0][1]).toBe(lengths[1][1]);
    } finally {
      random.mockRestore();
    }
  });

  it('a threshold made from the day is made again when the day changes (a painter that goes on running past midnight)', () => {
    const f = many(4);
    f.add((m) => ({ kind: 'dataBar', min: { type: 'num', value: 0 }, max: { type: 'formula', formula: m('TODAY()-TODAY()+10') }, color: '#638ec6', minLength: 0, maxLength: 100 }), { ranges: [[0, 0, 3, 0]] }).apply();
    f.add({ kind: 'timePeriod', period: 'today' }, { format: BOLD, ranges: [[0, 0, 3, 0]] }).apply();
    let day = new Date(2024, 0, 10);
    const painter = f.paint({ now: () => day });
    painter.begin();
    expect(painter.resolve(1, 0, { value: 5 })?.bar?.length).toBeCloseTo(0.5, 5);
    // (a new day with no new frame's volatile epoch: the day moved it)
    day = new Date(2024, 0, 11);
    painter.begin();
    expect(painter.resolve(1, 0, { value: 5 })?.bar?.length).toBeCloseTo(0.5, 5);
  });
});

describe('what a formula costs', () => {
  it('a rule with a formula that reads too much is not applied (counted once, nothing thrown), the other rules are, and the rule is applied again when the sheet shrinks (the cost is made again when its size halves)', () => {
    const f = many(3000);
    f.put(1, Array.from({ length: 3000 }, (_, i) => i));
    f.add((m) => ({ kind: 'expression', formula: m('SUM(B:B)>0') }), { format: BOLD, id: 'a', ranges: [[0, 0, 9, 0]] });
    f.add((m) => ({ kind: 'expression', formula: m('A1>=0') }), { format: { italic: true }, id: 'b', ranges: [[0, 0, 9, 0]] }).apply();
    const painter = f.paint();
    painter.begin();
    expect(painter.resolve(2, 0, { value: 2 })).toEqual({ style: { italic: true } });
    expect(painter.status.tooExpensive).toBe(1);
    expect(painter.status.errors).toBe(0);
    painter.begin();
    painter.resolve(3, 0, { value: 3 });
    expect(painter.status.tooExpensive).toBe(1);
    // (a column that holds little costs little: delete the cells, and the rule is applied)
    for (let r = 20; r < 3000; r++) {
      f.wb.setCellValue(undefined, r, 0, null);
      f.wb.setCellValue(undefined, r, 1, null);
    }
    f.sheet.cells.clear();
    f.put(0, [1, 2, 3]).put(1, [1, 2, 3]);
    painter.begin();
    expect(painter.resolve(2, 0, { value: 2 })?.style).toEqual({ bold: true, italic: true });
  });

  it('a rule that becomes too expensive when the sheet grows is not applied from then on and counted once', () => {
    const f = new CfFixture();
    f.put(0, [1, 2, 3]).put(1, [1, 2, 3]);
    f.add((m) => ({ kind: 'expression', formula: m('SUM(B:B)>0') }), { format: BOLD, ranges: [[0, 0, 9, 0]] }).apply();
    const painter = f.paint();
    painter.begin();
    expect(isBold(painter.resolve(1, 0, { value: 2 }))).toBe(true);
    for (let r = 0; r < 4000; r++) f.wb.setCellValue(undefined, r, 3, r);
    painter.begin();
    expect(isBold(painter.resolve(1, 0, { value: 2 }))).toBe(false);
    expect(painter.status.tooExpensive).toBe(1);
    painter.begin();
    painter.resolve(1, 0, { value: 2 });
    expect(painter.status.tooExpensive).toBe(1);
  });

  it('a threshold formula that is too expensive blocks its rule as well', () => {
    const f = many(3000);
    f.add((m) => ({ kind: 'colorScale', stops: [{ value: { type: 'formula', formula: m('SUM(A:A)') }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }), { ranges: [[0, 0, 9, 0]] }).apply();
    const painter = f.paint();
    painter.begin();
    expect(painter.resolve(1, 0, { value: 1 })).toBeUndefined();
    expect(painter.status.tooExpensive).toBe(1);
  });

  it('cheaper formulas are charged by what they read: a frame with room for one run of a range of 100 cells and not two gives the second cell nothing', () => {
    const f = many(100);
    f.add((m) => ({ kind: 'expression', formula: m('SUM($A$1:$A$100)>0') }), { format: BOLD, ranges: [[0, 0, 99, 0]] }).apply();
    // (the cost of a run: 10 + 5 + 100 cells of 2 = 215 units)
    const painter = f.paint({ limits: { workPerFrame: 300 } });
    painter.begin();
    expect(isBold(painter.resolve(0, 0, { value: 0 }))).toBe(true);
    expect(isBold(painter.resolve(1, 0, { value: 1 }))).toBe(false);
    expect(painter.status.overBudget).toBeGreaterThan(0);
    expect(MAX_CF_FORMULA_COST).toBe(5000);
  });

  it('a formula that is not costed because a name it uses reaches a whole column is costed as the column (names are replaced before the cost is worked out)', () => {
    const f = many(3000);
    f.wb.addDefinedName({ name: 'Everything', refersTo: 'Sheet1!$A:$A' });
    f.add((m) => ({ kind: 'expression', formula: m('SUM(Everything)>0') }), { format: BOLD, ranges: [[0, 0, 9, 0]] }).apply();
    const painter = f.paint();
    painter.begin();
    expect(painter.resolve(1, 0, { value: 1 })).toBeUndefined();
    expect(painter.status.tooExpensive).toBe(1);
  });
});

describe('what a formula costs: the used extent, the functions that make arrays, and a run that was measured', () => {
  it('a whole column of a sheet that stores few cells but has one far down costs the grid of its used extent: the rule is not applied, and it is when the sheet grows to have one (the cost is made again when the extent doubles)', () => {
    const f = many(100);
    f.add((m) => ({ kind: 'expression', formula: m('SUM(A:A)>0') }), { format: BOLD, ranges: [[0, 0, 9, 0]] }).apply();
    const painter = f.paint();
    painter.begin();
    expect(isBold(painter.resolve(1, 0, { value: 1 }))).toBe(true);
    // (one more cell, at row 1,000,000: 101 stored cells, a million rows of grid)
    f.wb.setCellValue(undefined, 1_000_000, 3, 1);
    painter.begin();
    expect(isBold(painter.resolve(1, 0, { value: 1 }))).toBe(false);
    expect(painter.status.tooExpensive).toBe(1);
    // (a cell that holds nothing, with or without a formula, is not where the extent ends: a stored cell with no value, and a formula with no value yet, count by their content)
    f.wb.setCellValue(undefined, 1_000_000, 3, null);
    f.wb.setCell(undefined, 2_000_000, 4, { value: null, formulaAst: f.f('1').ast });
    f.wb.setCellValue(undefined, 50, 60, null);
    f.wb.setCellValue(undefined, 5, 70, 1);
    painter.begin();
    painter.resolve(1, 0, { value: 1 });
    // (and a sheet that was far and is not any more: made again when the rules are)
    f.sheet.cells.clear();
    f.put(0, [1, 2, 3]);
    painter.begin();
    expect(isBold(painter.resolve(1, 0, { value: 1 }))).toBe(true);
  });

  it('a whole column over formula cells reads the stored values of the cells (nothing is calculated or written by the rule), and a whole row the same', () => {
    const f = many(3);
    f.wb.setFormula(undefined, 0, 1, '=A1+10');
    f.wb.setFormula(undefined, 1, 1, '=A2+10');
    const before = f.sheet.getCell(0, 1);
    f.add((m) => ({ kind: 'expression', formula: m('SUM(B:B)>20') }), { format: BOLD, ranges: [[0, 0, 2, 0]] }).apply();
    const painter = f.paint();
    painter.begin();
    expect(isBold(painter.resolve(0, 0, { value: 0 }))).toBe(true);
    expect(f.sheet.getCell(0, 1)).toBe(before);
    const g = many(3);
    g.wb.setFormula(undefined, 0, 1, '=A1+10');
    g.add((m) => ({ kind: 'expression', formula: m('SUM(1:1)>5') }), { format: BOLD, ranges: [[0, 0, 2, 0]] }).apply();
    const painter2 = g.paint();
    painter2.begin();
    expect(isBold(painter2.resolve(0, 0, { value: 0 }))).toBe(true);
  });

  it('a formula that makes an array of a size it is told, or works on one, is costed by that size, and is not applied when it is over a run: SEQUENCE, UNIQUE and REPT', () => {
    for (const formula of ['SUM(SEQUENCE(1000000))>0', 'COUNTA(UNIQUE(SEQUENCE(1000000)))>0', 'LEN(REPT("x",30000000))>0']) {
      const f = many(3);
      f.add((m) => ({ kind: 'expression', formula: m(formula) }), { format: BOLD, ranges: [[0, 0, 9, 0]] }).apply();
      const painter = f.paint();
      painter.begin();
      expect(isBold(painter.resolve(1, 0, { value: 1 }))).toBe(false);
      expect(painter.status.tooExpensive).toBe(1);
    }
    const small = many(3);
    small.add((m) => ({ kind: 'expression', formula: m('SUM(SEQUENCE(10))>0') }), { format: BOLD, ranges: [[0, 0, 9, 0]] }).apply();
    const painter = small.paint();
    painter.begin();
    expect(isBold(painter.resolve(1, 0, { value: 1 }))).toBe(true);
  });

  it('a run that takes longer than a frame may, whatever the estimate said, blocks its rule: it is not run for another cell, and it is counted once', () => {
    const f = many(5);
    f.add((m) => ({ kind: 'expression', formula: m('A1>=0') }), { format: BOLD, ranges: [[0, 0, 4, 0]] }).apply();
    f.add((m) => ({ kind: 'expression', formula: m('1=1') }), { format: { italic: true }, ranges: [[0, 0, 4, 0]] }).apply();
    let now = 0;
    // (reading a cell takes a hundred milliseconds of the test's clock)
    const real = f.sheet.getCell.bind(f.sheet);
    f.sheet.getCell = (row: number, col: number) => ((now += 100), real(row, col));
    const painter = f.paint({ clock: () => now, limits: { frameMs: 1000 } });
    painter.begin();
    // (the run of the first rule read one cell: 100 ms of 1000, in time)
    expect(painter.resolve(0, 0, { value: 0 })?.style).toEqual({ bold: true, italic: true });
    expect(painter.status.tooExpensive).toBe(0);
    now = 0;
    f.sheet.getCell = (row: number, col: number) => ((now += 5000), real(row, col));
    painter.begin();
    // (the run took 5 s of 1 s: the frame is out for the cell, and the rule that took it is blocked)
    expect(painter.resolve(1, 0, { value: 1 })).toBeUndefined();
    expect(painter.status.tooExpensive).toBe(1);
    // (the rule that took long is not run again, and the other one still is)
    painter.begin();
    expect(painter.resolve(2, 0, { value: 2 })?.style).toEqual({ italic: true });
    expect(painter.status.tooExpensive).toBe(1);
  });
});


describe('what a formula makes is bounded inside the run, whatever size it reads from a cell', () => {
  /** A rule `formula` over A1:A10 that reads its sizes from B1 (the cost model prices a size read from a cell as an unknown one). */
  const sized = (formula: string, size: number): { f: CfFixture; paint: ReturnType<CfFixture['paint']> } => {
    const f = many(3);
    f.put(1, [size]);
    f.add((m) => ({ kind: 'expression', formula: m(formula) }), { format: BOLD, ranges: [[0, 0, 9, 0]] }).apply();
    return { f, paint: f.paint() };
  };

  it('a REPT that asks for more than a run may fails as #NUM! before it allocates: nothing is repeated, the rule is false, and it is blocked and counted as too expensive', () => {
    const repeat = jest.spyOn(String.prototype, 'repeat');
    try {
      const { paint } = sized('LEN(REPT("ab",$B$1))>0', 2.5e8);
      paint.begin();
      expect(isBold(paint.resolve(0, 0, { value: 0 }))).toBe(false);
      expect(repeat).not.toHaveBeenCalled();
      expect(paint.status.errors).toBe(1);
      expect(paint.status.tooExpensive).toBe(1);
      // (blocked: the next cell is not run at all)
      expect(isBold(paint.resolve(1, 0, { value: 1 }))).toBe(false);
      expect(paint.status.errors).toBe(1);
    } finally {
      repeat.mockRestore();
    }
  });

  it('two REPTs that together ask for more than a run may (a CONCAT of two of 1e8) fail on the first, and a run that stays inside the bound works, at the bound and for every cell', () => {
    const big = sized('LEN(CONCAT(REPT("ab",$B$1),REPT("ab",$B$1)))>0', 1e8);
    big.paint.begin();
    expect(isBold(big.paint.resolve(0, 0, { value: 0 }))).toBe(false);
    expect(big.paint.status.errors).toBe(1);
    // (two of 150,000 characters: the second is over the room the first left)
    const shared = sized('LEN(CONCAT(REPT("a",$B$1),REPT("a",$B$1)))>0', MAX_CF_RUN_OUTPUT * 0.75);
    shared.paint.begin();
    expect(isBold(shared.paint.resolve(0, 0, { value: 0 }))).toBe(false);
    // (the room is for what each call makes beyond its largest argument: the two REPTs of s and the CONCAT of 2s make 3s - 2; the whole room is given again for each cell)
    const over = sized('LEN(CONCAT(REPT("a",$B$1),REPT("a",$B$1)))>0', 66_668);
    over.paint.begin();
    expect(isBold(over.paint.resolve(0, 0, { value: 0 }))).toBe(false);
    const fits = sized('LEN(CONCAT(REPT("a",$B$1),REPT("a",$B$1)))>0', 66_667);
    fits.paint.begin();
    expect(isBold(fits.paint.resolve(0, 0, { value: 0 }))).toBe(true);
    expect(isBold(fits.paint.resolve(1, 0, { value: 1 }))).toBe(true);
    expect(fits.paint.status.errors).toBe(0);
    // (an empty text repeated any number of times is empty, as it is in a cell)
    const empty = sized('LEN(REPT("",$B$1))=0', 1e12);
    empty.paint.begin();
    expect(isBold(empty.paint.resolve(0, 0, { value: 0 }))).toBe(true);
  });

  it('SEQUENCE of a size read from a cell is bounded the same way', () => {
    const big = sized('SUM(SEQUENCE($B$1))>0', 500_000);
    big.paint.begin();
    expect(isBold(big.paint.resolve(0, 0, { value: 0 }))).toBe(false);
    expect(big.paint.status.errors).toBe(1);
    const small = sized('SUM(SEQUENCE($B$1))>0', 100);
    small.paint.begin();
    expect(isBold(small.paint.resolve(0, 0, { value: 0 }))).toBe(true);
  });
});

describe('a formula measured slow stays blocked when the rules are made again', () => {
  /** A rule that takes 5 s of the test's clock for a cell read, so that its first run is measured slow. */
  const slowRules = (count: number): { f: CfFixture; paint: ReturnType<CfFixture['paint']>; reads: () => number } => {
    const f = many(3);
    for (let i = 0; i < count; i++) f.add((m) => ({ kind: 'expression', formula: m(`A1>=${i}`) }), { format: BOLD, id: `r${i}`, ranges: [[0, 0, 2, 0]] });
    f.apply();
    let now = 0;
    let reads = 0;
    const real = f.sheet.getCell.bind(f.sheet);
    f.sheet.getCell = (row: number, col: number) => ((now += 5000), reads++, real(row, col));
    return { f, paint: f.paint({ clock: () => now, limits: { frameMs: 1000 } }), reads: () => reads };
  };

  it('a rebuild (the same rule set again: a host sets its rules, a file is opened into the sheet) does not give the formula another run; a rule with another formula is another one', () => {
    const { f, paint, reads } = slowRules(1);
    paint.begin();
    paint.resolve(0, 0, { value: 0 });
    expect(paint.status.tooExpensive).toBe(1);
    expect(reads()).toBe(1);
    // (the rules are made again from the same text)
    f.apply();
    paint.begin();
    expect(paint.resolve(0, 0, { value: 0 })).toBeUndefined();
    expect(reads()).toBe(1);
    // (the same id with another formula has not been measured)
    f.rules = [];
    f.add((m) => ({ kind: 'expression', formula: m('A1>=-1') }), { format: BOLD, id: 'r0', ranges: [[0, 0, 2, 0]] }).apply();
    paint.begin();
    paint.resolve(0, 0, { value: 0 });
    expect(reads()).toBe(2);
  });

  it('the memory of them is bounded: past the most remembered the oldest is run again after a rebuild', () => {
    const count = MAX_CF_SLOW_REMEMBERED + 1;
    const { f, paint, reads } = slowRules(count);
    // (each frame runs one slow rule before it is out of time: one begin for each)
    for (let i = 0; i < count; i++) {
      paint.begin();
      paint.resolve(0, 0, { value: 0 });
    }
    expect(reads()).toBe(count);
    f.apply();
    paint.begin();
    paint.resolve(0, 0, { value: 0 });
    // (the first rule was forgotten and runs again; the rest are blocked)
    expect(reads()).toBe(count + 1);
    paint.begin();
    paint.resolve(0, 0, { value: 0 });
    expect(reads()).toBe(count + 1);
  });
});
