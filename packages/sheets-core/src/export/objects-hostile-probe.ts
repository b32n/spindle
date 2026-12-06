import { readFileSync } from 'node:fs';
import { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';
import { exportToXlsx, importFromXlsx } from './xlsx';

// Run by `objects-hostile.test.ts` in a child process with a small heap: opens the package at argv[2] into a workbook, resolves and writes its objects, and prints what it gave as one JSON
// line. (Memory and time are proved by the child surviving, not read in the test's own process.)
const bytes = new Uint8Array(readFileSync(process.argv[2]));
const started = Date.now();

(async () => {
  const wb = new WorkbookImpl('w', 'W');
  const { loss } = await importFromXlsx(bytes, wb);
  const sheet = wb.getSheet() as SheetImpl;
  // (`overlap`: every object's corner span points at the first object's corner, as a hostile peer's would; the export must leave them all where the file had them, and tell)
  if (process.argv[3] === 'overlap') {
    const [first] = sheet.getObjects();
    sheet.setObjects(sheet.getObjects().map((o) => ({ ...o, spans: { ...o.spans, from: first.spans.from } })), sheet.config.objectsRest);
  }
  const resolved = sheet.getResolvedObjects();
  sheet.insertRows(0, 1);
  sheet.deleteCols(0, 1);
  // sizes above and before the objects (they have editAs oneCell and absolute: the corners are worked out again from the sizes)
  sheet.setRowHeight(0, 50);
  sheet.setColWidth(0, 30);
  sheet.hideRow(1);
  const warnings: string[] = [];
  const out = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  console.log(JSON.stringify({ ms: Date.now() - started, objects: sheet.getObjects().length, rest: sheet.config.objectsRest ?? 0, resolved: resolved.length, stays: sheet.getResolvedObjects().filter((r) => r.stays !== undefined).length, loss: loss.items.map((i) => i.id), warnings: warnings.length, written: out.length }));
})().catch((e: unknown) => {
  console.log(JSON.stringify({ error: String(e) }));
  process.exitCode = 1;
});
