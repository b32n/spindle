import { withImplicitIntersection, withoutImplicitIntersection } from '../xlsx-formulas';

// Run by `implicit-intersection-cost.test.ts` in a child process. `formulas <count>` (argv[2], argv[3]): `count` formulas of eight common shapes, put through the import rewrite
// (`withImplicitIntersection`) and the export one (`withoutImplicitIntersection`), as a workbook of that many legacy formulas would be. `long <operands>`: one formula of that many range operands
// (far over the parser's limit: a hostile file's, or a collab peer's), put through both. Prints what each pass cost and what changed as one JSON line.
const mode = process.argv[2];
const count = Number(process.argv[3]);
if (mode === 'long') {
  const imported = Array.from({ length: count }, () => 'A1:A3').join('+');
  const exported = Array.from({ length: count }, () => '@A1:A3').join('+');
  const t0 = performance.now();
  const i = withImplicitIntersection(imported);
  const importMs = performance.now() - t0;
  const t1 = performance.now();
  const e = withoutImplicitIntersection(exported);
  const exportMs = performance.now() - t1;
  console.log(JSON.stringify({ length: imported.length, importMs: Math.round(importMs), exportMs: Math.round(exportMs), importUnchanged: i === imported, exportUnchanged: e === exported }));
} else {
  const shapes = [
    'LEN(A1:A3)', 'SUM(A1:A3*2)+B1', 'IF(A1:A3>1,1,0)', 'SUMPRODUCT(A1:A3*B1:B3)', 'VLOOKUP(A1,B1:C9,2,FALSE)', 'A1+B1*C1', 'ROUND(A1:A3,0)*2', 'SUM(A1:A9)/COUNT(B1:B9)',
  ];
  const formulas: string[] = [];
  for (let i = 0; i < count; i++) formulas.push(shapes[i % shapes.length].replace('B1', `B${(i % 500) + 1}`));
  const t0 = performance.now();
  const imported = formulas.map((f) => withImplicitIntersection(f));
  const importMs = performance.now() - t0;
  const t1 = performance.now();
  const exported = imported.map((f) => withoutImplicitIntersection(f));
  const exportMs = performance.now() - t1;
  let changed = 0;
  let restored = 0;
  for (let i = 0; i < count; i++) {
    if (imported[i] !== formulas[i]) changed++;
    if (exported[i] === formulas[i]) restored++;
  }
  console.log(JSON.stringify({ count, importMs: Math.round(importMs), exportMs: Math.round(exportMs), changed, restored }));
}
