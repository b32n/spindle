import { DvFixture } from '../../test-support/dv-fixtures';
import { GROWN_FORMULAS } from './cf-grown-formulas';

// Run by `dv-hostile.test.ts` in a child process with a small heap and a time limit: the data validation checker over the shapes a hostile file or peer can make (a list over two hundred thousand cells, a thousand
// rules over the cells of a paste, formulas that are expensive or grow, lists that read other lists), asked what it is asked on an edit and on a paste. It prints what the checker counted as one JSON line; memory and
// time are proved by the child surviving, never read in the test's own process. `<scenario>` is the first argument.

const started = Date.now();

const SCENARIOS: Record<string, () => Record<string, unknown>> = {
  // a list over 90,000 cells of one column (under the bound of an ordinary range): the dropdown has the first 1,000, the list is read up to 32,768 items, an entry past them is not in it
  'big-list': () => {
    const fx = new DvFixture();
    for (let i = 0; i < 90_000; i++) fx.wb.setCellValue(undefined, i, 2, `item ${i}`);
    fx.add('list', { f1: '$C$1:$C$90000', flags: { showErrorMessage: true } });
    const c = fx.checker();
    const options = c.options(0, 0);
    return { options: options?.options.length, total: options?.total, over: options?.over, inRead: c.check(0, 0, 'item 100').ok, past: c.check(0, 0, 'item 50000').ok, ...c.status };
  },
  // a list over 200,000 cells: over the bound of a run (a range of more than 100,000 cells is read with a pass over the stored cells), so it is not read: no list, and an entry is allowed and counted
  'oversized-list': () => {
    const fx = new DvFixture();
    for (let i = 0; i < 200_000; i++) fx.wb.setCellValue(undefined, i, 2, `item ${i}`);
    fx.add('list', { f1: '$C$1:$C$200000', flags: { showErrorMessage: true } });
    const c = fx.checker();
    return { options: c.options(0, 0)?.options.length ?? null, entry: c.check(0, 0, 'anything').ok, ...c.status };
  },
  // formulas whose estimated cost is over a run: a whole column of a sheet that stores 150,000 cells, INDIRECT, an array of two million elements; no entry is stopped for them, they are counted
  expensive: () => {
    const fx = new DvFixture();
    for (let i = 0; i < 150_000; i++) fx.wb.setCellValue(undefined, i, 1, i);
    const formulas = ['SUM(B:B)>0', 'COUNTIF(B:B,A1)=0', 'SUM(INDIRECT("B1:B100000"))>0', 'SUM(SEQUENCE(2000000))>0', 'LEN(REPT("x",30000))>0'];
    formulas.forEach((f1, i) => fx.add('custom', { f1, ranges: [[i, 0, i, 0]], flags: { showErrorMessage: true } }));
    const c = fx.checker();
    const verdicts = formulas.map((_, i) => c.check(i, 0, 'x'));
    return { allowed: verdicts.filter((v) => v.ok).length, notes: verdicts.map((v) => (v.ok ? v.note ?? 'judged' : 'stopped')), ...c.status };
  },
  // a rule over A1:A100 that asks for a result far larger than a run may make (the formulas of `cf-grown-formulas.ts`): blocked at its first run, nothing like it is allocated
  'grown-text': () => {
    const fx = new DvFixture();
    fx.wb.setCellValue(undefined, 0, 1, 'a'.repeat(32_767));
    fx.wb.setCellValue(undefined, 0, 2, 100_000);
    fx.add('custom', { f1: GROWN_FORMULAS[process.argv[3]], ranges: [[0, 0, 99, 0]], flags: { showErrorMessage: true } });
    const c = fx.checker();
    const rssBefore = process.memoryUsage().rss;
    const began = Date.now();
    const verdict = c.check(0, 0, 'x');
    const firstRunMs = Date.now() - began;
    const rssGrowthMb = Math.round((process.memoryUsage().rss - rssBefore) / 1048576);
    for (let r = 0; r < 100; r++) c.check(r, 0, 'x');
    return { ok: verdict.ok, note: verdict.ok ? verdict.note : undefined, ...c.status, firstRunMs, rssGrowthMb };
  },
  // 5,000 rules (each over its own row) and a paste of 20,000 cells: the looks at the rules of an operation are bounded, the cells past them are allowed and counted
  'paste-many-rules': () => {
    const fx = new DvFixture();
    for (let i = 0; i < 5000; i++) fx.add('whole', { f1: '1', f2: '9', ranges: [[i, 5, i, 5]], flags: { showErrorMessage: true } });
    const c = fx.checker();
    c.begin();
    let stopped = 0;
    let allowed = 0;
    for (let i = 0; i < 20_000; i++) {
      const v = c.check(i % 5000, 5, i % 2 === 0 ? '5' : '50');
      if (v.ok) allowed++;
      else stopped++;
    }
    return { stopped, allowed, ...c.status };
  },
  // a paste of 3,000 cells under a rule whose list is relative to the cell and reads 2,000 cells: the work of the operation is bounded, the rest are allowed and counted
  'paste-relative-lists': () => {
    const fx = new DvFixture();
    for (let i = 0; i < 4000; i++) fx.wb.setCellValue(undefined, i, 3, `v${i}`);
    fx.add('list', { f1: 'D1:D2000', ranges: [[0, 0, 2999, 0]], flags: { showErrorMessage: true } });
    const c = fx.checker();
    c.begin();
    let judged = 0;
    for (let r = 0; r < 3000; r++) {
      const v = c.check(r, 0, 'v5');
      if (v.ok && v.note === undefined) judged++;
    }
    return { judged, ...c.status };
  },
  // rules with the most ranges a rule may have, all over the whole sheet: resolved, searched for a cell and judged
  'huge-ranges': () => {
    const fx = new DvFixture();
    const whole: Array<[number, number, number, number]> = Array.from({ length: 1024 }, () => [0, 0, 1_048_575, 16_383]);
    for (let i = 0; i < 48; i++) fx.add('whole', { f1: '1', f2: '9', ranges: whole, flags: { showErrorMessage: true } });
    const c = fx.checker();
    const verdicts = [c.check(10, 10, '5'), c.check(10, 10, '50'), c.check(1_000_000, 16_000, '50')];
    return { resolved: fx.sheet.getDataValidations().length, ok: verdicts.map((v) => v.ok), ...c.status };
  },
  // a list whose source is a cell that holds the text of a very long list, and one whose source is another sheet that does not exist
  'odd-sources': () => {
    const fx = new DvFixture();
    fx.wb.setCellValue(undefined, 0, 1, Array.from({ length: 20_000 }, (_, i) => `x${i}`).join(','));
    fx.add('list', { f1: '$B$1', ranges: [[0, 0, 0, 0]], flags: { showErrorMessage: true } });
    fx.add('list', { f1: 'Missing!$A$1:$A$9', ranges: [[1, 0, 1, 0]], flags: { showErrorMessage: true } });
    fx.add('list', { f1: '#REF!', ranges: [[2, 0, 2, 0]], flags: { showErrorMessage: true } });
    const c = fx.checker();
    return { one: c.options(0, 0)?.total, missing: c.check(1, 0, 'q').ok, ref: c.check(2, 0, 'q').ok, ...c.status };
  },
  // a book of 100 other sheets and a chain of lists that read each other through names: nothing loops
  'name-chain': () => {
    const fx = new DvFixture();
    for (let i = 0; i < 100; i++) fx.wb.addSheet(`S${i}`);
    for (let i = 0; i < 50; i++) fx.wb.addDefinedName({ name: `Chain_${i}`, refersTo: i === 0 ? 'Sheet1!$A$1:$A$3' : `Chain_${i - 1}` });
    fx.wb.setCellValue(undefined, 0, 0, 'a');
    fx.add('list', { f1: 'Chain_49', ranges: [[0, 3, 0, 3]], flags: { showErrorMessage: true } });
    const c = fx.checker();
    return { options: c.options(0, 3)?.options.length ?? null, ...c.status };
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
