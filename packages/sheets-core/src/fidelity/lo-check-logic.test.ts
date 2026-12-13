import { readFileSync } from 'node:fs';
import path from 'node:path';
import { artifactName, EDGE_REEXPORTS, edgeArtifactName, chooseFiles, D8, D8_AFTER, D8_EDITED, editedArtifactName, EXPECTED, fileLine, fillBigWorkbook, judge, outputDirName, parseOptions, sheetsOf, summaryLine } from './lo-check-logic';
import JSZip from 'jszip';
import { exportToXlsx } from '../export/xlsx';
import { WorkbookImpl } from '../workbook';

// The logic of scripts/xlsx-fidelity/lo-check.mts (`lo-check-logic.ts` here) (the local LibreOffice check of what the package writer writes), which has no LibreOffice in it: what is
// chosen, how the two sets of CSV are compared and what the verdict says. The script is the glue that starts `soffice`.

const csv = (entries: Array<[string, string]>): Map<string, string> => new Map(entries);

describe('parseOptions', () => {
  it('reads --out, --only (a list) and --artifacts, wherever they are', () => {
    expect(parseOptions(['--only', 'a,b', '--out', '/tmp/o', '--artifacts', '/tmp/a'])).toEqual({ out: '/tmp/o', only: ['a', 'b'], artifacts: '/tmp/a', edge: false });
    expect(parseOptions(['--artifacts', 'x'])).toEqual({ out: undefined, only: undefined, artifacts: 'x', edge: false });
  });
  it('reads --edge as a flag, wherever it is, and not as an option with a value', () => {
    expect(parseOptions(['--edge', '--artifacts', 'x'])).toEqual({ out: undefined, only: undefined, artifacts: 'x', edge: true });
    expect(parseOptions(['--artifacts', 'x', '--edge']).edge).toBe(true);
  });
  it('gives nothing for what is not there, and does not change its argument', () => {
    const argv = ['--out', 'o'];
    expect(parseOptions([])).toEqual({ out: undefined, only: undefined, artifacts: undefined, edge: false });
    parseOptions(argv);
    expect(argv).toEqual(['--out', 'o']);
  });
});

describe('chooseFiles', () => {
  const manifest = [
    { id: 'cell-types', filename: 'cell-types.xlsx' },
    { id: 'edge-bad-rels', filename: 'edge-bad-rels.xlsx' },
    { id: 'edge-zip-bomb', filename: 'edge-zip-bomb.xlsx', generatedAtRuntime: true },
    { id: 'perf', filename: 'perf.xlsx', generatedAtRuntime: true },
    { id: 'refuses', filename: 'refuses.xlsx', expectImportError: true },
    { id: 'macro', filename: 'macro.xlsm' },
  ];
  it('takes the fixtures a person can open, then the .xlsx files of the e2e fixtures (any case), and no other e2e file', () => {
    expect(chooseFiles(manifest, ['a.xlsx', 'b.csv', 'C.XLSX', 'notes.txt'], '/r', undefined)).toEqual([
      { id: 'cell-types', file: path.join('/r', 'fixtures/xlsx', 'cell-types.xlsx') },
      { id: 'macro', file: path.join('/r', 'fixtures/xlsx', 'macro.xlsm') },
      { id: 'e2e:a', file: path.join('/r', 'e2e/fixtures', 'a.xlsx') },
      { id: 'e2e:C', file: path.join('/r', 'e2e/fixtures', 'C.XLSX') },
    ]);
  });
  it('narrows by id', () => {
    expect(chooseFiles(manifest, ['a.xlsx'], '/r', ['e2e:a', 'macro']).map((f) => f.id)).toEqual(['macro', 'e2e:a']);
    expect(chooseFiles(manifest, [], '/r', [])).toEqual([]);
  });
  it('covers the corpus: every file of the manifest but the edge, run-time and refused ones, and the new fixture of the length limit', () => {
    const real = JSON.parse(readFileSync(path.resolve(__dirname, '../../../../fixtures/xlsx/manifest.json'), 'utf8')).fixtures;
    const ids = chooseFiles(real, [], '/r', undefined).map((f) => f.id);
    expect(ids).toContain('formula-too-long');
    expect(ids.some((id) => id.startsWith('edge-'))).toBe(false);
    for (const id of D8) expect(ids).toContain(id);
    for (const id of Object.keys(EXPECTED)) expect(ids).toContain(id);
  });
});

describe('sheetsOf', () => {
  it('reads the CSV of each sheet by the name LibreOffice gave it (the file name has the base and the sheet), and nothing else', () => {
    const files: Record<string, string> = { 'book-Sheet1.csv': 'a', 'book-Q1-Data.csv': 'b', 'book.xlsx': 'x', 'other-Sheet1.csv': 'c', 'book-notes.txt': 'd' };
    const sheets = sheetsOf('book', Object.keys(files), (n) => files[n]);
    expect([...sheets]).toEqual([['Sheet1', 'a'], ['Q1-Data', 'b']]);
  });
});

describe('judge', () => {
  const same = csv([['S1', 'a,b\n1,2'], ['S2', 'x']]);
  it('passes when LibreOffice shows the re-export as the original', () => {
    expect(judge('plain', same, csv([...same]))).toEqual({ verdict: 'ok  ', notes: [] });
  });
  it('fails when it refuses the re-export, and only notes it when it refuses the original', () => {
    expect(judge('plain', same, undefined)).toEqual({ verdict: 'FAIL', notes: ['LibreOffice refused the re-export'] });
    expect(judge('plain', undefined, same)).toEqual({ verdict: 'ok  ', notes: ['LibreOffice refused the original: nothing to compare with'] });
    expect(judge('plain', undefined, undefined).verdict).toBe('FAIL');
  });
  it('fails when the sheets differ, in names or in order, and says which', () => {
    const renamed = judge('plain', same, csv([['S1', 'a,b\n1,2'], ['S3', 'x']]));
    expect(renamed.verdict).toBe('FAIL');
    expect(renamed.notes[0]).toBe('sheets differ: S1, S2 -> S1, S3');
    expect(judge('plain', same, csv([['S2', 'x'], ['S1', 'a,b\n1,2']])).verdict).toBe('FAIL');
    expect(judge('plain', same, csv([['S1', 'a,b\n1,2']])).notes[0]).toBe('sheets differ: S1, S2 -> S1');
  });
  it('fails when a sheet shows other text, naming the first line that differs, and a sheet that is shorter or longer', () => {
    const v = judge('plain', same, csv([['S1', 'a,b\n1,3'], ['S2', 'x']]));
    expect(v).toEqual({ verdict: 'FAIL', notes: ['sheet "S1": line 2 differs: "1,2" -> "1,3"'] });
    expect(judge('plain', csv([['S', 'a\nb']]), csv([['S', 'a']])).notes).toEqual(['sheet "S": line 2 differs: "b" -> undefined']);
    expect(judge('plain', csv([['S', 'a']]), csv([['S', 'a\nb']])).verdict).toBe('FAIL');
  });
  it('accepts a difference that is known, with its reason, and fails a known difference that is not there any more', () => {
    const table = { known: 'the reason' };
    expect(judge('known', same, csv([['S1', 'other'], ['S2', 'x']]), table)).toEqual({ verdict: 'ok* ', notes: ['sheet "S1": line 1 differs: "a,b" -> "other"', 'expected: the reason'] });
    expect(judge('known', same, csv([...same]), table)).toEqual({ verdict: 'FAIL', notes: ['listed as expected to differ, and it does not: remove it from EXPECTED'] });
  });
  it('looks a file up in the table of known differences by its own name only (no id inherits from an object)', () => {
    for (const id of ['__proto__', 'constructor', 'toString', 'hasOwnProperty']) expect(judge(id, same, csv([...same]))).toEqual({ verdict: 'ok  ', notes: [] });
  });
  it('has known differences that say why (the table of the real run)', () => {
    expect(Object.keys(EXPECTED).sort()).toEqual(['cell-types', 'formula-too-long', 'xlsxwriter-rich']);
    for (const why of Object.values(EXPECTED)) expect(why.length).toBeGreaterThan(40);
    // (the tables and the pivot table are kept as written since S15, so LibreOffice shows the re-export as it shows the fixture: they are no longer here)
    expect(judge('cell-types', same, csv([['S1', 'Err:507'], ['S2', 'x']])).verdict).toBe('ok* ');
  });
});

describe('the lines of the run', () => {
  it('prints a file with its sheets and export warnings, and the notes after a semicolon', () => {
    expect(fileLine({ verdict: 'ok  ', notes: [] }, 'cell-types', 2, 0)).toBe('ok   cell-types: 2 sheet(s), 0 export warning(s)');
    expect(fileLine({ verdict: 'FAIL', notes: ['a', 'b'] }, 'x', 0, 3)).toBe('FAIL x: 0 sheet(s), 3 export warning(s); a; b');
  });
  it('names the files of the D8 ledger by their place on it, and no other', () => {
    expect(artifactName('styles-theme')).toBe('1-styles-theme.xlsx');
    expect(artifactName('names-scopes')).toBe('9-names-scopes.xlsx');
    expect(D8.map(artifactName)).toEqual(D8.map((id, i) => `${i + 1}-${id}.xlsx`));
    expect(D8_AFTER.map(artifactName)).toEqual(['11-filters-icons-x14.xlsx', '12-charts.xlsx', '13-images.xlsx', '14-pivots-slicers.xlsx', '15-sparklines.xlsx', '16-tables.xlsx', '17-print-setup.xlsx', '18-protection.xlsx', '19-references.xlsx', '20-cf-x14.xlsx', '21-opaque-extras.xlsx']);
    expect(artifactName('cell-types')).toBeUndefined();
    expect(artifactName('toString')).toBeUndefined();
  });
  it('names the output directory of a file, and sums up the run', () => {
    expect(outputDirName('e2e:styled-multisheet')).toBe('e2e_styled-multisheet');
    expect(outputDirName('a b/c.d')).toBe('a_b_c_d');
    expect(summaryLine(39, 0, '/tmp/o')).toBe('39 of 39 files shown as before; output in /tmp/o');
    expect(summaryLine(5, 2, '/o')).toBe('3 of 5 files shown as before; output in /o');
  });
});

describe('fillBigWorkbook', () => {
  it('fills rows x 10 cells in four kinds of column: numbers, texts, formulas of the row, booleans', () => {
    const wb = new WorkbookImpl('big', 'big');
    fillBigWorkbook(wb, 6);
    const cell = (r: number, c: number) => wb.getCell(undefined, r, c);
    expect(cell(3, 0)?.value).toBe(0);
    expect(cell(3, 4)?.value).toBe(12);
    expect(cell(3, 1)?.value).toBe('text 3');
    expect(cell(3, 2)?.formula).toBe('=A4*2');
    expect(cell(3, 2)?.value).toBe(0);
    expect(cell(2, 3)?.value).toBe(true);
    expect(cell(3, 3)?.value).toBe(false);
    expect(cell(5, 7)?.value).toBe(false);
    expect(cell(5, 9)?.value).toBe('text 5');
    expect(cell(6, 0)).toBeUndefined();
    expect(cell(0, 10)).toBeUndefined();
  });

  it('gives two columns and a row a format of their own, which the written sheet has as a style on <col> (and none of them as customFormat) and a customFormat on <row>', async () => {
    const wb = new WorkbookImpl('big', 'big');
    fillBigWorkbook(wb, 6);
    const sheet = wb.getSheet(undefined)!;
    expect(wb.getStylePool().get(sheet.getColFormat(4)?.styleId as string)).toMatchObject({ bold: true });
    expect(sheet.getColFormat(4)?.formatId).toBeDefined();
    expect(wb.getStylePool().get(sheet.getColFormat(9)?.styleId as string)).toMatchObject({ italic: true });
    expect(sheet.getColFormat(9)?.formatId).toBeUndefined();
    expect(wb.getStylePool().get(sheet.getRowFormat(1)?.styleId as string)).toMatchObject({ italic: true, fontColor: '#c00000' });
    expect(sheet.getColFormat(0)).toBeUndefined();
    const xml = (await JSZip.loadAsync(await exportToXlsx(wb))).file('xl/worksheets/sheet1.xml')!.async('string');
    const cols = [...(await xml).matchAll(/<col [^>]*\/>/g)].map((m) => m[0]);
    expect(cols).toHaveLength(2);
    expect(cols.every((c) => / style="\d+"/.test(c) && !c.includes('customFormat'))).toBe(true);
    expect(await xml).toMatch(/<row r="2" s="\d+" customFormat="1">/);
  });
});

describe('the D8 files that are a fixture edited and written again (S15)', () => {
  it('are numbered from 22 and named for what is done to them', () => {
    expect(D8_EDITED.map((_, i) => editedArtifactName(i))).toEqual(['22-sparklines-shifted.xlsx', '23-tables-shifted.xlsx', '24-pivots-shifted.xlsx', '25-charts-shifted.xlsx', '26-sparklines-deleted.xlsx', '27-grid-objects.xlsx', '28-objects-shifted.xlsx', '29-objects-deleted.xlsx', '30-objects-partly-deleted.xlsx', '31-objects-keep-size.xlsx', '32-objects-absolute.xlsx', '33-objects-row-taller.xlsx', '34-objects-col-wider.xlsx', '35-objects-filter-twocell.xlsx', '36-objects-filter-onecell.xlsx', '37-objects-filter-absolute.xlsx', '38-objects-onecell-deleted.xlsx', '39-svg-budget.xlsx', '40-charts-cached.xlsx', '41-cf-rules.xlsx', '42-cf-shifted.xlsx', '43-cf-rows-shrunk.xlsx', '44-cf-rows-gone.xlsx', '45-cf-sorted.xlsx', '46-cf-kept.xlsx', '47-cf-hostile.xlsx', '48-dv-rules.xlsx', '49-dv-shifted.xlsx', '50-dv-rows-shrunk.xlsx', '51-dv-rows-gone.xlsx', '52-dv-kept.xlsx', '53-dv-hostile.xlsx']);
  });

  it('writes a different file for each of the three filter cases (one for each editAs, not one file under three names)', async () => {
    const { WorkbookImpl } = await import('../workbook');
    const { importFromXlsx, exportToXlsx } = await import('../export/xlsx');
    const fs = await import('node:fs');
    const path = await import('node:path');
    const JSZip = (await import('jszip')).default;
    const texts = new Set<string>();
    for (const entry of D8_EDITED.filter((e) => /^objects-filter-/.test(e.name))) {
      const wb = new WorkbookImpl('w', 'W');
      await importFromXlsx(new Uint8Array(fs.readFileSync(path.resolve(__dirname, `../../../../fixtures/xlsx/${entry.fixture}.xlsx`))), wb);
      entry.edit(wb as never);
      const zip = await JSZip.loadAsync(await exportToXlsx(wb));
      texts.add((await (zip.file('xl/drawings/drawing1.xml') as { async(t: 'string'): Promise<string> }).async('string')) + (await (zip.file('xl/worksheets/sheet1.xml') as { async(t: 'string'): Promise<string> }).async('string')));
    }
    expect(texts.size).toBe(3);
  });

  it.each(D8_EDITED.map((e) => [e.name, e] as const))('%s: the edit runs on the fixture and what is written is the kept content moved (or told)', async (_name, entry) => {
    const { WorkbookImpl } = await import('../workbook');
    const { importFromXlsx, exportToXlsx } = await import('../export/xlsx');
    const fs = await import('node:fs');
    const path = await import('node:path');
    const JSZip = (await import('jszip')).default;
    const wb = new WorkbookImpl('w', 'W');
    await importFromXlsx(new Uint8Array(fs.readFileSync(path.resolve(__dirname, `../../../../fixtures/xlsx/${entry.fixture}.xlsx`))), wb);
    entry.edit(wb as never);
    const warnings: string[] = [];
    const zip = await JSZip.loadAsync(await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) }));
    const text = (await Promise.all(Object.keys(zip.files).filter((n) => /\.xml$/.test(n)).map((n) => (zip.file(n) as { async(t: 'string'): Promise<string> }).async('string')))).join('\n');
    const expected: Record<string, RegExp | RegExp[]> = {
      'sparklines-shifted': /<xm:f>Sparks!C4:F4<\/xm:f><xm:sqref>G4<\/xm:sqref>/,
      'tables-shifted': /ref="C4:G9"/,
      'pivots-shifted': /<location ref="A5:B9"/,
      'charts-shifted': /<c:f>Charts!\$B\$4:\$B\$8<\/c:f>/,
      'sparklines-deleted': /<xm:f>Sparks!B3:D3<\/xm:f><xm:sqref>E3<\/xm:sqref>/,
      'grid-objects': /<xdr:oneCellAnchor><xdr:from><xdr:col>1<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row>/,
      'objects-shifted': /<xdr:oneCellAnchor><xdr:from><xdr:col>2<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>10<\/xdr:row>/,
      'objects-deleted': /<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row>/,
      // (the bottom corner of the metafile placeholder, I9:K12, is on a deleted row: it is at the start of the row above, row index 9, and the top corner has not moved; the cropped picture, oneCell, keeps its three rows: its corners are where the file had them)
      'objects-partly-deleted': [
        /<xdr:twoCellAnchor><xdr:from><xdr:col>8<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>10<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>9<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:to>/,
        /<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>5<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>11<\/xdr:row>/,
      ],
      // (two rows inserted inside both: the oneCell picture keeps its extent, rows 8 to 11; the plain two-cell placeholder grows to row 13)
      'objects-keep-size': [
        /<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>5<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>11<\/xdr:row>/,
        /<xdr:twoCellAnchor><xdr:from><xdr:col>8<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>10<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>13<\/xdr:row>/,
      ],
      // (two rows inserted inside the rows of the callout, editAs absolute: its corners are where the file had them, rows 13 to 16; the text box below it moved down two rows, rows 20 to 23)
      'objects-absolute': [
        /<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>7<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>13<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>9<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>16<\/xdr:row>/,
        /<xdr:twoCellAnchor><xdr:from><xdr:col>7<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>20<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>10<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>23<\/xdr:row>/,
      ],
      // (row 10 made 60 px: the oneCell picture keeps its 60 px, so it ends 40 px = 381,000 EMU into row 10 (index 9); the callout, absolute, is two rows up, rows 11 to 14; the plain placeholder is at its cells)
      'objects-row-taller': [
        /<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>5<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>9<\/xdr:row><xdr:rowOff>381000<\/xdr:rowOff>/,
        /<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>7<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>11<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>9<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>14<\/xdr:row>/,
        /<xdr:twoCellAnchor><xdr:from><xdr:col>8<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>10<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>11<\/xdr:row>/,
      ],
      // (column E made 200 px: the oneCell picture keeps its 200 px (D to F as it was: 952,500 EMU into column E, index 4); the callout, absolute, is one column left, columns 6 to 8)
      'objects-col-wider': [
        /<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>4<\/xdr:col><xdr:colOff>952500<\/xdr:colOff><xdr:row>11<\/xdr:row>/,
        /<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>6<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>13<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>8<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>16<\/xdr:row>/,
      ],
      // (a filter hides rows 2 to 12: the file writes them hidden; the metafile (twoCell) and the chart are at their cells, the oneCell picture keeps three rows that show and ends at row 15, the callout (absolute) is eleven rows lower)
      'objects-filter-twocell': [
        /<xdr:twoCellAnchor><xdr:from><xdr:col>8<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>10<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>11<\/xdr:row>/,
        /<xdr:twoCellAnchor><xdr:from><xdr:col>1<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>13<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>6<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>25<\/xdr:row>/,
        /<row r="2"[^>]*hidden="1"/,
        /<row r="12"[^>]*hidden="1"/,
      ],
      // (rows 10 and 11 hidden by the filter: the oneCell picture keeps its three rows that show and ends at row index 13; the callout, absolute, is two rows lower)
      'objects-filter-onecell': [
        /<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>5<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>13<\/xdr:row>/,
        /<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>7<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>15<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>9<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>18<\/xdr:row>/,
        /<row r="10"[^>]*hidden="1"/,
        /<row r="11"[^>]*hidden="1"/,
      ],
      // (rows 2 to 10 hidden by the filter: the callout, absolute, is nine rows lower, H23:J26; row 11 shows)
      'objects-filter-absolute': [
        /<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>7<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>22<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>9<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>25<\/xdr:row>/,
        /<row r="10"[^>]*hidden="1"/,
      ],
      // (no edit: the three objects the file hides keep hidden="1", and the heavy picture is where the file had it)
      'svg-budget': [/<xdr:cNvPr hidden="1" id="5" name="Hidden picture"/, /<xdr:cNvPr hidden="1" id="20" name="Hidden chart"/, /<xdr:cNvPr hidden="1" id="31" name="Hidden callout"/, /<xdr:oneCellAnchor><xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row>/],
      // (no edit: the nine chart parts are written back as they were, the cache the editor draws from is in the file, and the chart over the paint budget is told on export)
      'charts-cached': [/<c:numCache><c:formatCode>General<\/c:formatCode><c:ptCount val="4"\/><c:pt idx="0"><c:v>12<\/c:v>/, /<a:t>Ums\u00e4tze in \u20ac \(\u65e5\u672c\)<\/a:t>/],
      // (rows 9 to 12 deleted, then two rows inserted: the oneCell picture is three rows tall at the row that took the place of the deleted ones, two rows lower; the metafile stays where the file had it)
      'objects-onecell-deleted': [
        /<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>10<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>5<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>13<\/xdr:row>/,
        /<xdr:twoCellAnchor><xdr:from><xdr:col>8<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>8<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>10<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>11<\/xdr:row>/,
      ],
      // (S17: no edit, the blocks as the file had them with the x14 link of the data bar and the extension list; two rows and a column inserted: B4:B15, and the relative formula of the row test follows its cell)
      'cf-rules': [/<conditionalFormatting sqref="A2:A13">/, /<x14:id>\{C1B1C2D3-0001-4A00-8000-0000000000A1\}<\/x14:id>/, /<cfRule type="iconSet"[^>]*><iconSet iconSet="5Quarters" percent="0">/],
      'cf-shifted': [/<conditionalFormatting sqref="B4:B15">/, /<formula>AND\(C4&gt;B4,B4&lt;&gt;""\)<\/formula>/],
      // (rows 4 and 5 deleted: the ranges lose two rows, and the range inside a formula too)
      'cf-rows-shrunk': [/<conditionalFormatting sqref="A2:A11">/, /<formula>C2&gt;AVERAGE\(\$C\$2:\$C\$11\)<\/formula>/],
      // (the rules of Cell values have no cell left; on Formats, F2:F13 shrank to F2:F8 and F5:F9 is gone)
      'cf-rows-gone': [/<conditionalFormatting sqref="F2:F8">/],
      // (sorted: the first data row holds the largest, and the ranges are where the file had them)
      'cf-sorted': [/<conditionalFormatting sqref="A2:A13">/, /<c r="A2"[^>]*><v>14<\/v>/],
      // (what is kept as written is written back as it was: the four-stop scale, the formula the engine cannot calculate and the extension of the rule it applies)
      'cf-kept': [/<colorScale><cfvo type="min"\/><cfvo type="percentile" val="33"\/><cfvo type="percentile" val="67"\/><cfvo type="max"\/>/, /SPINDLE_NO_SUCH_FUNCTION\(E2\)/, /<z:note value="kept"\/>/],
      'cf-hostile': [/<definedName name="__proto__">/, /<conditionalFormatting sqref="A1:XFD1048576">/],
      // (S18: no edit, the rules as the file had them with the file's inverted showDropDown, a typed list and the settings of the list; two rows and a column inserted: B4:B7 and the relative formula of the custom rule follows its cell)
      'dv-rules': [/<dataValidations count="15" xWindow="12" yWindow="34">/, /<dataValidation type="list" showDropDown="1"[^>]*sqref="L2:L5"><formula1>"One,Two"<\/formula1>/, /<formula1>"Yes,No,Maybe"<\/formula1>/],
      'dv-shifted': [/sqref="B4:B7"/, /<formula1>ISNUMBER\(K4\)<\/formula1>/],
      // (rows 3 and 4 deleted: the ranges lose two rows)
      'dv-rows-shrunk': [/sqref="A2:A3"/, /sqref="O2 O4:O5"/],
      // (rows 2 to 5 deleted: the rules whose range was wholly in them are not written; the rule over two ranges keeps the one that was at O6:O7, now O2:O3)
      'dv-rows-gone': [/<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="O2:O3">/],
      // (what is kept as written is written back as it was: the formulas the engine cannot calculate and the Excel 2010 validation in the extension list)
      'dv-kept': [/<formula1>SPINDLE_NO_SUCH_FUNCTION\(\$A\$1\)<\/formula1>/, /<x14:dataValidation type="list"/, /<xm:f>Elsewhere!\$A\$1:\$A\$3<\/xm:f>/],
      'dv-hostile': [/<definedName name="__proto__">/, /sqref="A1:XFD1048576"/],
    };
    for (const pattern of [expected[entry.name]].flat()) expect(text).toMatch(pattern);
    if (entry.name === 'dv-rows-gone') {
      expect(text).not.toMatch(/sqref="A2:A5"/);
      expect(text).not.toMatch(/sqref="B2:B5"/);
    }
    if (entry.name === 'cf-rows-gone') {
      expect(text).not.toMatch(/sqref="F5:F9"/);
      expect(text).not.toMatch(/<conditionalFormatting sqref="A2:A13"><cfRule type="cellIs"[^>]*operator="greaterThan"><formula>7<\/formula>/);
    }
    expect(warnings.filter((w) => w.startsWith('xlsx.cf.'))).toEqual([]);
    // (what the editor leaves out of a validation is told: the hostile file's rules that are not valid are not in the model, so nothing is left out at the writer; the Excel 2010 form of dv-kept is told)
    expect(warnings.filter((w) => w.startsWith('xlsx.dv.dropped'))).toEqual([]);
    expect(warnings.filter((w) => w.startsWith('xlsx.dv.crossSheet'))).toHaveLength(entry.name === 'dv-kept' ? 1 : 0);
    expect(warnings.some((w) => w.startsWith('xlsx.images.svgOverBudget'))).toBe(entry.name === 'svg-budget');
    expect(warnings.filter((w) => w.startsWith('xlsx.charts.overBudget'))).toHaveLength(entry.name === 'charts-cached' ? 1 : 0);
    expect(warnings.filter((w) => w.startsWith('xlsx.objects.hidden'))).toHaveLength(entry.name === 'svg-budget' ? 3 : 0);
    expect(warnings.some((w) => w.startsWith('xlsx.package.keptAnchor'))).toBe(entry.name === 'sparklines-deleted' || entry.name === 'objects-deleted' || entry.name === 'objects-onecell-deleted');
  });
});

describe('the edge re-exports', () => {
  it('are the seven edge workbooks the importer reads, each a file of the corpus that is not refused or run-time', () => {
    const manifest = JSON.parse(readFileSync(path.join(__dirname, '../../../../fixtures/xlsx/manifest.json'), 'utf8')).fixtures as Array<{ id: string; generatedAtRuntime?: boolean; expectImportError?: boolean }>;
    expect(EDGE_REEXPORTS).toHaveLength(7);
    for (const id of EDGE_REEXPORTS) {
      const entry = manifest.find((f) => f.id === id);
      expect(entry).toBeDefined();
      expect(entry?.generatedAtRuntime).toBeFalsy();
      expect(entry?.expectImportError).toBeFalsy();
    }
  });
  it('are named by their id', () => {
    expect(edgeArtifactName('edge-bad-rels')).toBe('edge-bad-rels.reexport.xlsx');
  });
});
