import { readFileSync } from 'node:fs';
import * as Y from 'yjs';
import { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { MAX_CF_RANGES_PER_RULE } from '../conditional-format';
import { getSheetYTypes, getWorkbookYTypes, hydrateYDocFromData, readSheetCf, serializeYDocToData } from '../collab/y-schema';

// Run by `cf-hostile.test.ts` in a child process with a small heap. `file <path>`: opens the package, resolves the rules, edits rows and columns, writes the file again, and prints what it gave as one JSON line.
// `peer <kind>`: a shared document in which a peer wrote rules that are as hostile as it can make them (huge trees, thousands of ranges, thousands of rules), read back through the room's own reader.
// (Memory and time are proved by the child surviving, not read in the test's own process.)
const started = Date.now();

async function file(path: string): Promise<Record<string, unknown>> {
  const wb = new WorkbookImpl('w', 'W');
  const { loss } = await importFromXlsx(new Uint8Array(readFileSync(path)), wb);
  const sheets = [...wb.sheets.values()] as SheetImpl[];
  const resolved = sheets.map((s) => s.getConditionalFormats().length);
  const ranges = sheets.reduce((n, s) => n + s.getConditionalFormats().reduce((m, r) => m + r.ranges.length, 0), 0);
  for (const sheet of sheets) {
    sheet.insertRows(0, 1);
    sheet.deleteCols(0, 1);
    sheet.deleteRows(2, 3);
  }
  const warnings: string[] = [];
  const out = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  return { rules: sheets.map((s) => s.getCfRules().length), resolved, ranges, loss: loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit' || i.id === 'xlsx.conditionalFormatting').map((i) => [i.id, i.count]), warnings: warnings.length, written: out.length };
}

/** A rule of a peer with `tree` as its formula. */
const rule = (id: string, tree: unknown, ranges: unknown[]): Record<string, unknown> => ({ kind: 'expression', id, priority: 1, ranges, formula: { text: '1', ast: tree } });

function peer(kind: string): Record<string, unknown> {
  const wb = new WorkbookImpl('w', 'W');
  const sheet = wb.getSheet() as SheetImpl;
  const one = { startRowId: sheet.ensureRowId(0), startColId: sheet.ensureColId(0), endRowId: sheet.ensureRowId(9), endColId: sheet.ensureColId(9) };
  const ydoc = new Y.Doc();
  hydrateYDocFromData(ydoc, wb.getData());
  const meta = getSheetYTypes([...getWorkbookYTypes(ydoc).sheets.values()][0]).meta;
  const num = { type: 'number', value: 1 };
  ydoc.transact(() => {
    if (kind === 'trees') {
      // 2,000 rules whose formula is a chain 500 levels deep, and 50 whose function has 100,000 arguments: every one is refused, none is read, and the room still has its other rules
      for (let i = 0; i < 2000; i++) {
        let node: Record<string, unknown> = num;
        for (let d = 0; d < 500; d++) node = { type: 'percent', left: node };
        meta.set(`cf:deep${i}`, rule(`deep${i}`, node, [one]));
      }
      for (let i = 0; i < 50; i++) meta.set(`cf:wide${i}`, rule(`wide${i}`, { type: 'function', functionName: 'SUM', args: Array.from({ length: 100_000 }, () => num) }, [one]));
      meta.set('cf:fine', rule('fine', { type: 'function', functionName: 'SUM', args: [num, num] }, [one]));
    } else if (kind === 'ranges') {
      // 5,000 rules with the most ranges a rule may have, all the same overlapping range of the whole sheet (5 million ranges): the sheet reads up to its caps in ranges, in order
      const whole = { startRowId: one.startRowId, startColId: one.startColId, endRowId: one.endRowId, endColId: one.endColId };
      const many = Array.from({ length: MAX_CF_RANGES_PER_RULE }, () => whole);
      for (let i = 0; i < 5000; i++) meta.set(`cf:m${String(i).padStart(5, '0')}`, rule(`m${String(i).padStart(5, '0')}`, num, many));
    } else {
      // 100,000 keys, most of them junk: the read is bounded by the keys it looks at in order
      for (let i = 0; i < 100_000; i++) meta.set(`cf:j${String(i).padStart(6, '0')}`, i % 2 === 0 ? 'junk' : { id: `j${i}` });
    }
  });
  const rules = readSheetCf(meta) ?? [];
  const back = serializeYDocToData(ydoc);
  const resolved = (() => {
    const impl = new WorkbookImpl('r', 'R');
    impl.setData(back);
    return (impl.getSheet() as SheetImpl).getConditionalFormats().length;
  })();
  return { kind, read: rules.length, ranges: rules.reduce((n, r) => n + r.ranges.length, 0), roomRules: back.sheets[0].config.cfRules?.length ?? 0, resolved };
}

(async () => {
  const [mode, arg] = [process.argv[2], process.argv[3]];
  const out = mode === 'file' ? await file(arg) : peer(arg);
  console.log(JSON.stringify({ ms: Date.now() - started, ...out }));
})().catch((e: unknown) => {
  console.log(JSON.stringify({ error: String(e) }));
  process.exitCode = 1;
});
