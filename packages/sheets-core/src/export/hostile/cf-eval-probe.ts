import { WorkbookImpl } from '../../workbook';
import type { SheetImpl } from '../../sheet';
import type { CfKind, CfRule } from '../../conditional-format';
import { formula, region } from '../../test-support/cf-fixtures';
import { GROWN_FORMULAS } from './cf-grown-formulas';

// Run by `cf-eval-hostile.test.ts` in a child process with a small heap and a time limit: the conditional format painter over the shapes a hostile file or peer can make (thousands of rules, rules over the whole sheet,
// expensive formulas, volatile functions, other sheets and names), asked for a screenful of cells in many frames. It prints what the painter counted as one JSON line; memory and time are proved by the child
// surviving, never read in the test's own process. `<scenario>` is the first argument.

const started = Date.now();

interface Setup {
  wb: WorkbookImpl;
  sheet: SheetImpl;
}

function book(cells: number): Setup {
  const wb = new WorkbookImpl('w', 'W');
  const sheet = wb.getSheet() as SheetImpl;
  for (let i = 0; i < cells; i++) wb.setCellValue(undefined, i % 1000, Math.floor(i / 1000), (i * 7919) % 1000);
  return { wb, sheet };
}

function rule(wb: WorkbookImpl, sheet: SheetImpl, i: number, kind: (f: (t: string) => ReturnType<typeof formula>) => CfKind, ranges: Array<[number, number, number, number]>, priority = i + 1): CfRule {
  const f = (text: string) => formula(wb, sheet, text, ranges[0][0], ranges[0][1]);
  return { ...kind(f), id: `r${String(i).padStart(5, '0')}`, ranges: ranges.map(([a, b, c, d]) => region(sheet, a, b, c, d)), priority, format: { bold: true } } as CfRule;
}

/** Ask for a screen (rows x cols from the top left) for `frames` frames, editing a cell between frames when `edit`. */
function screen(s: Setup, rules: CfRule[], rows: number, cols: number, frames: number, edit = false): Record<string, unknown> {
  s.wb.setConditionalFormats(s.sheet.id, rules);
  const painter = s.wb.getCfPainter(s.sheet.id);
  let painted = 0;
  for (let n = 0; n < frames; n++) {
    if (edit) s.wb.setCellValue(undefined, n % 50, 0, n);
    painter.begin();
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) if (painter.resolve(r, c) !== undefined) painted++;
  }
  // (a host paints again when a frame ran out: how many more frames until one has room for every cell, at most 2,000; -1 for none)
  let settled = -1;
  for (let n = 0; n < 2000 && settled < 0; n++) {
    const before = painter.status.overBudget;
    painter.begin();
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) painter.resolve(r, c);
    if (painter.status.overBudget === before) settled = n;
  }
  return { rules: s.sheet.getConditionalFormats().length, painted, ...painter.status, settled, version: painter.version.length > 0 };
}

const SCENARIOS: Record<string, () => Record<string, unknown>> = {
  // 5,000 rules of every cheap kind, all over the same cells
  'many-rules': () => {
    const s = book(2000);
    const kinds: Array<(f: (t: string) => ReturnType<typeof formula>) => CfKind> = [
      (f) => ({ kind: 'expression', formula: f('A1>500') }),
      () => ({ kind: 'top10', rank: 3 }),
      () => ({ kind: 'aboveAverage' }),
      () => ({ kind: 'duplicateValues' }),
      (f) => ({ kind: 'cellIs', operator: 'between', formulas: [f('100'), f('900')] }),
    ];
    const rules = Array.from({ length: 5000 }, (_, i) => rule(s.wb, s.sheet, i, kinds[i % kinds.length], [[0, 0, 49, 25]]));
    return screen(s, rules, 50, 26, 3);
  },
  // 48 rules of 1,024 ranges each over the whole sheet (the most a sheet holds), on a sheet with few cells and one with many
  'huge-ranges': () => {
    const s = book(30_000);
    const whole: Array<[number, number, number, number]> = Array.from({ length: 1024 }, () => [0, 0, 1_048_575, 16_383]);
    const kinds: Array<() => CfKind> = [() => ({ kind: 'top10', rank: 5 }), () => ({ kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }), () => ({ kind: 'duplicateValues' })];
    const rules = Array.from({ length: 48 }, (_, i) => rule(s.wb, s.sheet, i, kinds[i % 3], whole));
    return screen(s, rules, 50, 26, 3);
  },
  // an expression that reads a whole column and a big range for every cell: the work of a frame is cut, and the frames go on
  expensive: () => {
    const s = book(100_000);
    const rules = [rule(s.wb, s.sheet, 0, (f) => ({ kind: 'expression', formula: f('SUM(A:A)+SUM($A$1:$J$1000)>COUNTIF($A$1:$A$1000,A1)') }), [[0, 0, 49, 25]])];
    // (each cell reads a hundred thousand: a hundred of them, so the frames that go on where the one before stopped have an end)
    return screen(s, rules, 10, 10, 5);
  },
  // a tree about as deep as a rule may have (32 levels)
  deep: () => {
    const s = book(1000);
    let text = 'A1';
    for (let i = 0; i < 28; i++) text = `ABS(${text})`;
    return screen(s, [rule(s.wb, s.sheet, 0, (f) => ({ kind: 'expression', formula: f(`${text}>0`) }), [[0, 0, 49, 25]])], 50, 26, 3);
  },
  // volatile functions: a new result for every frame, never in a loop
  volatile: () => {
    const s = book(1000);
    const rules = [rule(s.wb, s.sheet, 0, (f) => ({ kind: 'expression', formula: f('RAND()>0.5') }), [[0, 0, 49, 25]]), rule(s.wb, s.sheet, 1, (f) => ({ kind: 'expression', formula: f('NOW()>A1') }), [[0, 0, 49, 25]])];
    return screen(s, rules, 50, 26, 200);
  },
  // rules that read 100 other sheets and a chain of names
  'cross-sheet': () => {
    const s = book(1000);
    for (let i = 1; i <= 100; i++) s.wb.setCellValue(s.wb.addSheet(`T${i}`).id, 0, 0, i);
    for (let i = 0; i < 20; i++) s.wb.addDefinedName({ name: `Chain${i}`, refersTo: i === 0 ? 'Sheet1!$A$1' : `Chain${i - 1}+1` });
    const rules = Array.from({ length: 100 }, (_, i) => rule(s.wb, s.sheet, i, (f) => ({ kind: 'expression', formula: f(`T${i + 1}!$A$1+Chain19>A1`) }), [[0, 0, 49, 25]]));
    return screen(s, rules, 50, 26, 3);
  },
  // 20 rules over A1:A200000 on a sheet that stores 200,000 cells: the statistics are walked once for all of them, over many frames (the walk is charged to the frame and resumable), and an edit outside the ranges
  // does not walk again; an edit inside does, over frames again. `frames` is how many frames the first walk took, `again` those of the walk after an edit inside the ranges, `outside` the cells read after an edit outside
  'stats-200k': () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet() as SheetImpl;
    for (let i = 0; i < 200_000; i++) wb.setCellValue(undefined, i, 0, (i * 7919) % 1000);
    const kinds: CfKind[] = [{ kind: 'top10', rank: 3 }, { kind: 'aboveAverage' }, { kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }, { kind: 'duplicateValues' }];
    const rules = Array.from({ length: 20 }, (_, i) => rule(wb, sheet, i, () => kinds[i % 4], [[0, 0, 199_999, 0]]));
    wb.setConditionalFormats(sheet.id, rules);
    const painter = wb.getCfPainter(sheet.id);
    const settle = (): number => {
      let frames = 0;
      for (;;) {
        painter.begin();
        const before = painter.status.overBudget;
        for (let r = 0; r < 50; r++) painter.resolve(r, 0);
        frames++;
        if (painter.status.overBudget === before || frames >= 2000) return frames;
      }
    };
    const frames = settle();
    let reads = 0;
    const real = sheet.getCell.bind(sheet);
    sheet.getCell = (row: number, col: number) => (reads++, real(row, col));
    wb.setCellValue(undefined, 300_000, 3, 5);
    reads = 0;
    const outsideFrames = settle();
    const outside = reads;
    wb.setCellValue(undefined, 5, 0, 12_345);
    const again = settle();
    return { rules: sheet.getConditionalFormats().length, frames, outside, outsideFrames, again, ...painter.status };
  },
  // formulas that read whole columns or a hundred thousand cells for every cell they format: not run (counted), and a cheap rule beside them is
  'costly-formulas': () => {
    const s = book(100_000);
    const texts = ['SUM(B:B)>0', 'COUNTIF($A:$A,A1)>1', 'SUM($A$1:$A$100000)>0', 'SUM(Everything)>0'];
    s.wb.addDefinedName({ name: 'Everything', refersTo: 'Sheet1!$A:$A' });
    const rules = [...texts.map((t, i) => rule(s.wb, s.sheet, i, (f) => ({ kind: 'expression', formula: f(t) }), [[0, 0, 49, 25]])), rule(s.wb, s.sheet, 9, (f) => ({ kind: 'expression', formula: f('A1>500') }), [[0, 0, 49, 25]])];
    return screen(s, rules, 50, 26, 3);
  },
  // a sheet that stores a hundred cells and one at row 1,000,000 (a whole column is a grid of a million rows), and formulas that make arrays of a million elements or a text of thirty million characters: not run (a run
  // of each takes tens of milliseconds, and the grid is painted for a screen of cells); the rule beside them is applied
  'sparse-and-arrays': () => {
    const s = book(100);
    s.wb.setCellValue(undefined, 1_000_000, 3, 1);
    const texts = ['SUM(A:A)>0', 'SUMPRODUCT((A:A>0)*1)>0', 'SUM(SEQUENCE(1000000))>0', 'COUNTA(UNIQUE(SEQUENCE(1000000)))>0', 'LEN(REPT("x",30000000))>0'];
    const rules = [...texts.map((t, i) => rule(s.wb, s.sheet, i, (f) => ({ kind: 'expression', formula: f(t) }), [[0, 0, 49, 25]])), rule(s.wb, s.sheet, 9, (f) => ({ kind: 'expression', formula: f('A1>500') }), [[0, 0, 49, 25]])];
    return screen(s, rules, 50, 26, 3);
  },
  // a text of 32,767 characters in B1 and one rule over A1:A100 (the formula is `GROWN_FORMULAS[argv[3]]`) that asks for a result far larger than a run may make: the first run, the memory it took, and what the painter counted
  'grown-text': () => {
    const s = book(100);
    s.wb.setCellValue(undefined, 0, 1, 'a'.repeat(32_767));
    s.wb.setCellValue(undefined, 0, 2, 100_000);
    const rules = [rule(s.wb, s.sheet, 0, (f) => ({ kind: 'expression', formula: f(GROWN_FORMULAS[process.argv[3]]) }), [[0, 0, 99, 0]])];
    s.wb.setConditionalFormats(s.sheet.id, rules);
    const painter = s.wb.getCfPainter(s.sheet.id);
    const rssBefore = process.memoryUsage().rss;
    const began = Date.now();
    painter.begin();
    painter.resolve(0, 0);
    const firstRunMs = Date.now() - began;
    for (let r = 0; r < 100; r++) painter.resolve(r, 0);
    return { ...painter.status, firstRunMs, rssGrowthMb: Math.round((process.memoryUsage().rss - rssBefore) / 1048576) };
  },
  // a frame after an edit, 300 times: every edit moves the generation and the statistics are made again
  edits: () => {
    const s = book(20_000);
    const rules = [rule(s.wb, s.sheet, 0, () => ({ kind: 'top10', rank: 10 }), [[0, 0, 999, 19]]), rule(s.wb, s.sheet, 1, () => ({ kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] }), [[0, 0, 999, 19]])];
    return screen(s, rules, 50, 20, 300, true);
  },
};

try {
  const name = process.argv[2];
  const run = SCENARIOS[name];
  const out = run === undefined ? { error: `no scenario ${name}` } : run();
  console.log(JSON.stringify({ scenario: name, ms: Date.now() - started, ...out }));
} catch (e) {
  console.log(JSON.stringify({ error: String(e) }));
  process.exitCode = 1;
}
