import { createHash } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { WorkbookImpl } from '../workbook';

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));
const sha = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

async function roundTrip(name: string): Promise<{ before: JSZip; after: JSZip; wb: WorkbookImpl; warnings: string[] }> {
  const bytes = load(name);
  const wb = new WorkbookImpl('wb', 'WB');
  await importFromXlsx(bytes, wb);
  const warnings: string[] = [];
  const out = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  return { before: await JSZip.loadAsync(bytes), after: await JSZip.loadAsync(out), wb, warnings };
}

describe('kept parts survive open, save and open again byte for byte', () => {
  it.each(['charts.xlsx', 'pivots-slicers.xlsx', 'images.xlsx', 'tables.xlsx'])('%s', async (name) => {
    const { before, after, wb, warnings } = await roundTrip(name);
    expect(warnings).toEqual([]);
    const kept = wb.opaque?.parts ?? [];
    expect(kept.length).toBeGreaterThan(0);
    for (const part of kept) {
      const a = await before.file(part.name)!.async('uint8array');
      const b = after.file(part.name);
      expect(b).not.toBeNull();
      expect(sha(await (b as JSZip.JSZipObject).async('uint8array'))).toBe(sha(a));
      expect(part.hash).toBe(sha(a));
    }
  });
});

// ---------------------------------------------------------------------------
// Over every file of the corpus and of the e2e fixtures: nothing kept changes in a save, and what is saved passes the structural check
// ---------------------------------------------------------------------------

import { validateXlsxPackage } from '../../../io/src/xlsx/validate-package';
import type { SheetImpl } from '../sheet';
import type { WorkbookOpaqueData } from '../opaque';
import type { OpaqueAnchorData } from '../opaque-refs';

const ROOT = path.resolve(__dirname, '../../../../');
const corpusFiles = (): string[] => [
  ...fs.readdirSync(path.join(ROOT, 'fixtures/xlsx')).filter((n) => /\.xls[xm]$/.test(n)).map((n) => path.join(ROOT, 'fixtures/xlsx', n)),
  ...fs.readdirSync(path.join(ROOT, 'e2e/fixtures')).filter((n) => /\.xlsx$/.test(n)).map((n) => path.join(ROOT, 'e2e/fixtures', n)),
];

/** What a workbook keeps, with the ids of the rows and columns replaced by where they are (they are made at random for each import). */
function anchorsDump(wb: WorkbookImpl, own: string | undefined, anchors: OpaqueAnchorData[] | undefined): unknown {
  return anchors?.map((a) => ({
    start: a.start,
    end: a.end,
    fixed: a.fixed,
    sheet: a.sheet === undefined ? undefined : wb.sheets.get(a.sheet)?.name,
    refs: a.refs?.map((r) => {
      const sheet = (wb.sheets.get(r.sheet ?? own ?? '') ?? undefined) as SheetImpl | undefined;
      const row = (id?: string) => (id === undefined ? undefined : sheet?.getRowIndex(id));
      const col = (id?: string) => (id === undefined ? undefined : sheet?.getColIndex(id));
      return { text: r.text, form: r.form, at: r.at, abs: r.abs, pre: r.pre, sheet: r.sheet === undefined ? undefined : sheet?.name, now: [row(r.r1), col(r.c1), row(r.r2), col(r.c2)] };
    }),
  }));
}

function keptDump(wb: WorkbookImpl): unknown {
  return {
    workbook: wb.opaque && { ...wb.opaque, partAnchors: wb.opaque.partAnchors?.map((p) => ({ name: p.name, scope: p.scope, sheet: p.sheet === undefined ? undefined : wb.sheets.get(p.sheet)?.name, anchors: anchorsDump(wb, p.sheet, p.anchors) })), drawingSpans: wb.opaque.drawingSpans?.map((d) => ({ ...d, sheet: wb.sheets.get(d.sheet)?.name })) },
    sheets: [...wb.sheets.values()].map((s) => {
      const sheet = s as SheetImpl;
      const o = sheet.config.opaque;
      if (o === undefined) return null;
      const row = (id: string) => sheet.getRowIndex(id);
      const col = (id: string) => sheet.getColIndex(id);
      return {
        edits: o.edits,
        fragments: o.fragments.map((f) => ({ ...f, anchors: anchorsDump(wb, sheet.id, f.anchors) })),
        rels: o.rels,
        rowBreaks: o.rowBreaks?.map(({ id, ...rest }) => ({ at: row(id), ...rest })),
        colBreaks: o.colBreaks?.map(({ id, ...rest }) => ({ at: col(id), ...rest })),
        ignoredErrors: o.ignoredErrors?.map((e) => ({ ranges: e.regions.map((r) => [row(r.startRowId), col(r.startColId), row(r.endRowId), col(r.endColId)]), flags: e.flags })),
      };
    }),
  };
}

describe('every file of the corpus and of the e2e fixtures', () => {
  it.each(corpusFiles().map((f) => [path.relative(ROOT, f), f]))('%s: what is kept is saved as it was and read back the same', async (_name, file) => {
    const bytes = new Uint8Array(fs.readFileSync(file));
    const wb = new WorkbookImpl('wb', 'WB');
    try {
      await importFromXlsx(bytes, wb);
    } catch {
      return; // a file the importer refuses (the edge files): nothing is kept
    }
    const warnings: string[] = [];
    const out = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(await validateXlsxPackage(out)).toEqual([]);
    // (a warning about kept content is a finding: none of the corpus is meant to lose any)
    expect(warnings.filter((m) => /xlsx\.package\.invalidParts|xlsx\.tables/.test(m))).toEqual([]);
    const before = await JSZip.loadAsync(bytes);
    const after = await JSZip.loadAsync(out);
    // (a part is written under its name unless that is one the writer makes, as the legacy drawings of controls are: then the bytes are the same under another name)
    const written = new Map<string, string>();
    for (const [name, file] of Object.entries(after.files)) if (!file.dir) written.set(name.toLowerCase(), sha(await file.async('uint8array')));
    for (const part of (wb.opaque as WorkbookOpaqueData | undefined)?.parts ?? []) {
      const a = await (before.file(part.name) as JSZip.JSZipObject).async('uint8array');
      expect(part.hash).toBe(sha(a));
      const same = written.get(part.name.toLowerCase());
      if (same !== undefined) expect(same).toBe(part.hash);
      else expect([...written.values()]).toContain(part.hash);
    }
    const again = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(out, again);
    expect(keptDump(again)).toEqual(keptDump(wb));
  });
});

// ---------------------------------------------------------------------------
// Editing a workbook that keeps content
// ---------------------------------------------------------------------------

async function opened(name: string): Promise<WorkbookImpl> {
  const wb = new WorkbookImpl('wb', 'WB');
  await importFromXlsx(load(name), wb);
  return wb;
}
/** An exported workbook whose first sheet has `tail` after its data (the elements a sheet may keep). */
async function withTail(wb: WorkbookImpl, tail: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await exportToXlsx(wb));
  const xml = (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace('</sheetData>', `</sheetData>${tail}`);
  zip.file('xl/worksheets/sheet1.xml', xml);
  return zip.generateAsync({ type: 'uint8array' });
}

describe('rows and columns inserted and deleted on a sheet that keeps content', () => {
  it('moves the page breaks and the ranges whose errors are ignored with the rows and columns, and leaves out what its rows lose', async () => {
    const base = new WorkbookImpl('wb', 'WB');
    for (let r = 0; r < 12; r++) base.setCellValue(undefined, r, 0, r);
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(
      await withTail(base, '<rowBreaks count="1" manualBreakCount="1"><brk id="9" max="16383" man="1"/></rowBreaks><colBreaks count="1"><brk id="3" man="1"/></colBreaks><ignoredErrors><ignoredError sqref="A3:B6" numberStoredAsText="1"/></ignoredErrors>'),
      wb
    );
    const sheet = wb.getSheet() as SheetImpl;
    const kept = () => ((wb.getPreservedContent().sheets[0] ?? {}) as { items: unknown[] }).items;
    expect(kept()).toEqual([{ label: 'page breaks', count: 2 }, { label: 'ignored errors', count: 1 }]);
    const saved = async () => {
      const zip = await JSZip.loadAsync(await exportToXlsx(wb));
      const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
      return { rows: /<rowBreaks[^>]*>(.*?)<\/rowBreaks>/.exec(xml)?.[1], cols: /<colBreaks[^>]*>(.*?)<\/colBreaks>/.exec(xml)?.[1], ignored: /sqref="([^"]*)"/.exec(xml)?.[1] };
    };
    expect(await saved()).toEqual({ rows: '<brk id="9" max="16383" man="1"/>', cols: '<brk id="3" man="1"/>', ignored: 'A3:B6' });
    sheet.insertRows(0, 2);
    sheet.insertCols(0, 1);
    expect(await saved()).toEqual({ rows: '<brk id="11" max="16383" man="1"/>', cols: '<brk id="4" man="1"/>', ignored: 'B5:C8' });
    // nothing drawn or anchored in text is here, so nothing is said to be left in place
    expect(wb.getPreservedContent().sheets[0].keptInPlace).toBe(false);
    // a row between the corners goes: the range is one row shorter; the row the break is above goes: the break goes with it
    sheet.deleteRows(5, 1);
    expect((await saved()).ignored).toBe('B5:C7');
    sheet.deleteRows(10, 1);
    expect((await saved()).rows).toBeUndefined();
    // deleting a corner of the range shrinks it, as a range of the sheet; deleting what is left of it takes the range
    sheet.deleteRows(4, 1);
    expect((await saved()).ignored).toBe('B5:C6');
    sheet.deleteRows(4, 2);
    expect((await saved()).ignored).toBeUndefined();
    sheet.deleteCols(4, 1);
    expect((await saved()).cols).toBeUndefined();
  });

  it('says that what stays where the file put it did, once rows or columns are inserted or deleted (and only then, and only for a sheet that has such content)', async () => {
    const wb = await opened('charts.xlsx');
    const sheet = wb.getSheet() as SheetImpl;
    expect(wb.getPreservedContent().sheets).toEqual([{ sheetId: sheet.id, name: sheet.name, items: [{ label: 'charts (kept, not editable)', count: 5 }], keptInPlace: false, told: [] }]);
    sheet.setRowHeight(0, 40);
    expect(wb.getPreservedContent().sheets[0].keptInPlace).toBe(false);
    // the charts are objects the editor moves with their cells: nothing of them stays
    sheet.insertRows(0, 1);
    expect(wb.getPreservedContent().sheets[0].keptInPlace).toBe(false);
    // the anchors of a drawing that are not objects stay where the file had them (the legacy form controls and the like are in their own test)
    const unmodelled = await opened('charts.xlsx');
    (unmodelled.getSheet() as SheetImpl).setObjects(undefined, 2);
    (unmodelled.getSheet() as SheetImpl).insertRows(0, 1);
    expect(unmodelled.getPreservedContent().sheets[0].keptInPlace).toBe(true);
    expect(unmodelled.getPreservedContent().sheets[0].told).toEqual([expect.stringMatching(/^xlsx\.package\.keptAnchor: sheet "Charts", drawing objects that are not modelled: its anchors are inside a drawing/)]);
    for (const edit of ['insertCols', 'deleteRows', 'deleteCols'] as const) {
      const w = await opened('charts.xlsx');
      (w.getSheet() as SheetImpl).setObjects(undefined, 1);
      (w.getSheet() as SheetImpl)[edit](0, 1);
      expect(w.getPreservedContent().sheets[0].keptInPlace).toBe(true);
    }
    const plain = await opened('print-setup.xlsx');
    (plain.getSheet() as SheetImpl).insertRows(0, 1);
    expect(plain.getPreservedContent().sheets[0].keptInPlace).toBe(false);
    // a sheet that keeps nothing is not in the list, and opening a file again clears the mark
    const none = new WorkbookImpl('n', 'N');
    expect(none.getPreservedContent()).toEqual({ workbook: [], sheets: [], parts: 0, bytes: 0, told: [] });
    await importFromXlsx(load('charts.xlsx'), wb);
    expect(wb.getPreservedContent().sheets[0].keptInPlace).toBe(false);
  });

  it('gives the same answer while nothing it is made of changed, and a new one after an edit, a rename or a new file', async () => {
    const wb = await opened('sparklines.xlsx');
    const first = wb.getPreservedContent();
    expect(wb.getPreservedContent()).toBe(first);
    (wb.getSheet() as SheetImpl).insertRows(0, 1);
    const second = wb.getPreservedContent();
    expect(second).not.toBe(first);
    expect(wb.getPreservedContent()).toBe(second);
    wb.renameSheet(wb.getSheet().id, 'Renamed');
    expect(wb.getPreservedContent().sheets[0].name).toBe('Renamed');
    await importFromXlsx(load('charts.xlsx'), wb);
    expect(wb.getPreservedContent().sheets[0].items[0].label).toBe('charts (kept, not editable)');
  });

  it('describes what the workbook keeps: its own elements, the number of parts and their size', async () => {
    const wb = await opened('pivots-slicers.xlsx');
    const content = wb.getPreservedContent();
    expect(content.workbook).toEqual([{ label: 'pivot caches', count: 1 }, { label: 'extensions (sparklines, slicers, conditional formats)', count: 1 }]);
    expect(content.parts).toBe(5);
    expect(content.bytes).toBeGreaterThan(0);
    expect(content.sheets.map((s) => s.items.map((i) => i.label))).toEqual([['extensions (sparklines, slicers, conditional formats)', 'pivot tables']]);
  });
});

describe('what the editor does to the kept content', () => {
  it('keeps it through undo and redo of an edit, and brings a deleted sheet\'s back with the sheet', async () => {
    const wb = await opened('charts.xlsx');
    const before = JSON.stringify(wb.getData().sheets[0].config.opaque);
    wb.setCellValue(undefined, 0, 0, 'x');
    wb.undo();
    wb.redo();
    expect(JSON.stringify(wb.getData().sheets[0].config.opaque)).toBe(before);
    const second = wb.addSheet('Two');
    wb.deleteSheet(wb.getData().sheets[0].id);
    expect(wb.getData().sheets.map((s) => s.name)).toEqual(['Two']);
    wb.undo();
    expect(JSON.stringify(wb.getData().sheets.find((s) => s.name !== second.name)?.config.opaque)).toBe(before);
  });

  it('is replaced whole by setData, taking only what is valid, and parts are only taken by their hash', async () => {
    const wb = await opened('charts.xlsx');
    const data = wb.getData();
    expect(data.opaque?.parts.length).toBeGreaterThan(0);
    expect(data.opaqueParts?.length).toBe(data.opaque?.parts.length);
    const other = new WorkbookImpl('o', 'O');
    other.setData({ ...data, opaque: { parts: [{ name: 'x', hash: 'bad', contentType: 'c' }, { name: 'y', hash: 'b'.repeat(64), contentType: 'c' }], fragments: [], rels: [] } as unknown as WorkbookOpaqueData, opaqueParts: [null, { hash: 'bad', contentType: 'c', bytes: new Uint8Array(1) }, { hash: 'b'.repeat(64), contentType: 'c', bytes: new Uint8Array(2) }, { hash: 'c'.repeat(64), contentType: 'c', bytes: 'x' }] as never });
    expect(other.getData().opaque?.parts.map((p) => p.name)).toEqual(['y']);
    expect(other.getData().opaqueParts?.map((p) => p.hash)).toEqual(['b'.repeat(64)]);
    // a workbook that keeps nothing gives no keys for it
    const plain = new WorkbookImpl('p', 'P');
    expect(plain.getData().opaque).toBeUndefined();
    expect(plain.getData().opaqueParts).toBeUndefined();
    plain.setData({ ...data, opaque: undefined, opaqueParts: undefined });
    expect(plain.opaqueParts.size).toBe(0);
    // parts with no graph (a peer's parts arrive before its graph does) are held and, with none, not written
    plain._applyRemoteOpaqueParts([{ hash: 'e'.repeat(64), contentType: 'c', bytes: new Uint8Array(1) }]);
    expect((await JSZip.loadAsync(await exportToXlsx(plain))).file('xl/workbook.xml')).not.toBeNull();
    // parts a peer added are taken once, whoever sends them again
    plain._applyRemoteOpaqueParts([{ hash: 'd'.repeat(64), contentType: 'c', bytes: new Uint8Array(3) }, null as never]);
    plain._applyRemoteOpaqueParts([{ hash: 'd'.repeat(64), contentType: 'c', bytes: new Uint8Array(9) }]);
    expect([...plain.opaqueParts.values()].map((p) => p.bytes.length)).toEqual([1, 3]);
  });

  it('keeps the parts it holds when a document is read back from a shared room (which brings none), and replaces them when a document brings its own', async () => {
    const wb = await opened('charts.xlsx');
    const held = wb.opaqueParts.size;
    const data = wb.getData();
    wb._reloadFromCollab({ ...data, opaqueParts: undefined });
    expect(wb.opaqueParts.size).toBe(held);
    wb._reloadFromCollab({ ...data, opaqueParts: [] });
    expect(wb.opaqueParts.size).toBe(0);
    wb.setData({ ...data, opaqueParts: undefined });
    expect(wb.opaqueParts.size).toBe(0);
  });
});

describe('what the export leaves out of kept content, and says', () => {
  it('a table whose header cells were edited, as xlsx.tables, and the file still passes the check; one that holds is written', async () => {
    const wb = await opened('tables.xlsx');
    const clean: string[] = [];
    expect(await validateXlsxPackage(await exportToXlsx(wb, { onWarning: (m) => clean.push(m) }))).toEqual([]);
    expect(clean).toEqual([]);
    wb.setCellValue(undefined, 0, 1, 'Renamed');
    const warnings: string[] = [];
    const out = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(warnings).toEqual([expect.stringMatching(/^xlsx\.tables: the table "Sales" of the sheet "[^"]*" was not written: its header cells no longer hold/)]);
    expect(await validateXlsxPackage(out)).toEqual([]);
    expect(Object.keys((await JSZip.loadAsync(out)).files).some((n) => n.startsWith('xl/tables/table'))).toBe(false);
  });

  it('the form controls and the legacy drawing of a sheet that was given a note: said, and the notes are written', async () => {
    const base = new WorkbookImpl('wb', 'WB');
    base.setCellValue(undefined, 0, 0, 1);
    const zip = await JSZip.loadAsync(await exportToXlsx(base));
    const sheetXml = (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace(/<worksheet [^>]*>/, (m) => (m.includes('xmlns:r=') ? m : m.replace('>', ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'))).replace('</sheetData>', '</sheetData><legacyDrawing r:id="rId1"/><controls><control shapeId="1" r:id="rId2"/></controls>');
    zip.file('xl/worksheets/sheet1.xml', sheetXml);
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing9.vml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/></Relationships>');
    zip.file('xl/drawings/vmlDrawing9.vml', '<xml><x:ClientData ObjectType="Button"/></xml>');
    zip.file('xl/ctrlProps/ctrlProp1.xml', '<formControlPr/>');
    const wb = new WorkbookImpl('wb', 'WB');
    const imported = await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), wb);
    expect(imported.loss.items.filter((i) => i.id === 'xlsx.package.invalidParts')).toEqual([]);
    expect(wb.getPreservedContent().sheets[0].items.map((i) => i.label)).toEqual(['form controls']);
    const s = wb.getSheet() as SheetImpl;
    s.comments.addThread({ rowId: s.ensureRowId(0), colId: s.ensureColId(0) }, 'a note', { id: 'u', name: 'U' });
    const warnings: string[] = [];
    const out = await JSZip.loadAsync(await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) }));
    expect(warnings.some((m) => /legacy drawing of the sheet .* the sheet has notes/.test(m))).toBe(true);
    expect(Object.keys(out.files).some((n) => n.startsWith('xl/comments'))).toBe(true);
    expect(Object.keys(out.files)).not.toContain('xl/ctrlProps/ctrlProp1.xml');
  });
});

describe('what opening a file reports about kept content', () => {
  it('a sheet with notes and form controls reports the controls it cannot keep, as xlsx.package.invalidParts, counted and with where', async () => {
    const base = new WorkbookImpl('wb', 'WB');
    const s = base.getSheet() as SheetImpl;
    base.setCellValue(undefined, 0, 0, 1);
    s.comments.addThread({ rowId: s.ensureRowId(0), colId: s.ensureColId(0) }, 'note', { id: 'u', name: 'U' });
    const zip = await JSZip.loadAsync(await exportToXlsx(base));
    const sheetRels = await zip.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('string');
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', sheetRels.replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp" Target="../ctrlProps/c1.xml"/></Relationships>'));
    zip.file('xl/ctrlProps/c1.xml', '<formControlPr/>');
    zip.file('xl/worksheets/sheet1.xml', (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace('</worksheet>', '<controls><control shapeId="1" r:id="rId99"/></controls></worksheet>'));
    const wb = new WorkbookImpl('wb', 'WB');
    const { loss } = await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), wb);
    const item = loss.items.find((i) => i.id === 'xlsx.package.invalidParts');
    expect(item).toMatchObject({ count: 1, state: 'lost', label: expect.stringContaining('form controls and embedded objects'), where: [expect.stringContaining('controls of sheet')] });
    expect(wb.getPreservedContent().sheets).toEqual([]);
  });

  it('what the reader did not keep for other reasons gets an item of its own for each reason, with counts', async () => {
    const { opaqueDroppedItems } = await import('./xlsx-opaque');
    const items = opaqueDroppedItems([
      { what: 'drawing', where: 'sheet "A"', reason: 'invalid', detail: 'x' },
      { what: 'table', where: 'sheet "B"', reason: 'never-kept', detail: 'y' },
      { what: 'more elements', where: 'the workbook', reason: 'invalid', detail: 'z', count: 7 },
    ]);
    expect(items.map((i) => [i.id, i.count, i.where])).toEqual([['xlsx.package.invalidParts', 8, ['drawing of sheet "A"', 'more elements of the workbook']], ['xlsx.package.invalidParts', 1, ['table of sheet "B"']]]);
    expect(opaqueDroppedItems(undefined)).toEqual([]);
    expect(opaqueDroppedItems(Array.from({ length: 9 }, (_, i) => ({ what: `w${i}`, where: 'x', reason: 'conflict' as const, detail: '' })))[0].where).toHaveLength(5);
  });
});

describe('the sheetId of a sheet whose workbook keeps content that names sheets by it', () => {
  it('stays what the file gave it through open, save and open, and the sheets that need none stay their place', async () => {
    const base = new WorkbookImpl('wb', 'WB');
    base.setCellValue(undefined, 0, 0, 1);
    base.addSheet('Two');
    base.addSheet('Three');
    const zip = await JSZip.loadAsync(await exportToXlsx(base));
    const sheetXml = (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace(/<worksheet [^>]*>/, (m) => (m.includes('xmlns:r=') ? m : m.replace('>', ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'))).replace('</sheetData>', '</sheetData><drawing r:id="rId1"/>');
    zip.file('xl/worksheets/sheet1.xml', sheetXml);
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>');
    zip.file('xl/drawings/drawing1.xml', '<d/>');
    zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml')!.async('string')).replace('sheetId="1"', 'sheetId="9"').replace('sheetId="3"', 'sheetId="4"'));
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), wb);
    expect(wb.getData().sheets.map((s) => s.config.opaque?.sheetId)).toEqual([9, undefined, 4]);
    const ids = async (bytes: Uint8Array) => [...(await (await JSZip.loadAsync(bytes)).file('xl/workbook.xml')!.async('string')).matchAll(/<sheet [^>]*sheetId="(\d+)"/g)].map((m) => m[1]);
    const out = await exportToXlsx(wb);
    expect(await ids(out)).toEqual(['9', '2', '4']);
    expect(await validateXlsxPackage(out)).toEqual([]);
    // the sheet that only remembers its id keeps nothing to list
    expect(wb.getPreservedContent().sheets.map((s) => s.name)).toEqual([wb.getData().sheets[0].name]);
    const again = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(out, again);
    expect(again.getData().sheets.map((s) => s.config.opaque?.sheetId)).toEqual([9, undefined, 4]);
  });
});

describe('anchoring the ranges of what a file keeps', () => {
  it('reads a result that brings no bytes for its parts (a host that did not keep them): the sheets are anchored, the parts have no places', async () => {
    const { anchorSheets } = await import('./xlsx-opaque');
    const wb = new WorkbookImpl('wb', 'WB');
    const id = (wb.getSheet() as SheetImpl).id;
    wb.setData({ ...wb.getData(), opaque: { parts: [{ name: 'xl/tables/t1.xml', hash: 'a'.repeat(64), contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml' }], fragments: [], rels: [] } });
    anchorSheets(wb, [(wb.getSheet() as SheetImpl).id], { sheets: [{ name: 'Sheet1', cells: [], opaque: { fragments: [{ element: 'extLst', xml: '<extLst/>' }] } }] } as never);
    expect(wb.opaque?.partAnchors).toBeUndefined();
    expect(((wb.getSheet(id) as SheetImpl).config.opaque as { fragments: unknown[] }).fragments).toHaveLength(1);
  });
});
