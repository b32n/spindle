import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { describeImportLoss, hasImportLoss } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';

/** The written package, read as text: the assertions below are on the XML the export writes, not on what a reader makes of it. */
interface Written {
  workbook: string;
  styles: string;
  /** The sheet part (1-based), as written. */
  sheet(n?: number): string;
  /** The `<c>` element of a cell (`''` when none is written). */
  cell(ref: string, n?: number): string;
  /** The shared string a `t="s"` cell points at. */
  text(ref: string, n?: number): string | undefined;
  /** The `<xf>` of the cell's `s` index, with the font, fill, border and number format it points at. */
  style(ref: string, n?: number): { xf: string; font: string; fill: string; border: string; numFmt: string | undefined };
  sheetNames: string[];
}

const unescapeXml = (t: string) => t.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
/** The i-th child element `<tag>...</tag>` (or `<tag/>`) inside the first `<group>` of the styles part. */
const nth = (xml: string, group: string, tag: string, i: number): string => {
  const inner = new RegExp(`<${group}[^>]*>([\\s\\S]*?)</${group}>`).exec(xml)?.[1] ?? '';
  return [...inner.matchAll(new RegExp(`<${tag}(?:\\s[^>]*?)?(?:/>|>[\\s\\S]*?</${tag}>)`, 'g'))][i]?.[0] ?? '';
};

async function readBack(workbook: WorkbookImpl): Promise<Written> {
  const zip = await JSZip.loadAsync(await exportToXlsx(workbook));
  const read = (name: string) => zip.file(name)!.async('string');
  const [workbookXml, styles, strings] = await Promise.all([read('xl/workbook.xml'), read('xl/styles.xml'), read('xl/sharedStrings.xml')]);
  const sheets = new Map<number, string>();
  for (let n = 1; zip.file(`xl/worksheets/sheet${n}.xml`); n++) sheets.set(n, await read(`xl/worksheets/sheet${n}.xml`));
  const sst = [...strings.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => unescapeXml([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((t) => t[1]).join('')));
  const sheet = (n = 1) => sheets.get(n)!;
  const cell = (ref: string, n = 1) => new RegExp(`<c r="${ref}"(?:\\s[^>]*?)?(?:/>|>[\\s\\S]*?</c>)`).exec(sheet(n))?.[0] ?? '';
  const attr = (xml: string, name: string) => new RegExp(`\\s${name}="([^"]*)"`).exec(xml)?.[1];
  return {
    workbook: workbookXml,
    styles,
    sheet,
    cell,
    sheetNames: [...workbookXml.matchAll(/<sheet name="([^"]*)"/g)].map((m) => unescapeXml(m[1])),
    text: (ref, n) => {
      const c = cell(ref, n);
      return attr(c, 't') === 's' ? sst[Number(/<v>(\d+)<\/v>/.exec(c)![1])] : undefined;
    },
    style: (ref, n) => {
      const xf = nth(styles, 'cellXfs', 'xf', Number(attr(cell(ref, n), 's') ?? 0));
      const numFmtId = attr(xf, 'numFmtId');
      const fmt = [...styles.matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].find((m) => m[1] === numFmtId);
      return {
        xf,
        font: nth(styles, 'fonts', 'font', Number(attr(xf, 'fontId'))),
        fill: nth(styles, 'fills', 'fill', Number(attr(xf, 'fillId'))),
        border: nth(styles, 'borders', 'border', Number(attr(xf, 'borderId'))),
        numFmt: fmt ? unescapeXml(fmt[2]) : undefined,
      };
    },
  };
}

function freshWorkbook(): WorkbookImpl {
  return new WorkbookImpl('wb', 'WB');
}

describe('exportToXlsx', () => {
  it('writes plain values', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 'hello');
    wb.setCellValue(undefined, 0, 1, 42);
    wb.setCellValue(undefined, 0, 2, true);

    const out = await readBack(wb);
    expect(out.sheetNames[0]).toBe(wb.getSheet().name);
    expect(out.text('A1')).toBe('hello');
    expect(out.cell('B1')).toMatch(/^<c r="B1"[^>]*><v>42<\/v><\/c>$/);
    expect(out.cell('B1')).not.toContain(' t=');
    expect(out.cell('C1')).toMatch(/^<c r="C1"[^>]* t="b"><v>1<\/v><\/c>$/);
  });

  it('writes a formula with its calculated result', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 2);
    wb.setCellValue(undefined, 0, 1, 3);
    wb.setFormula(undefined, 0, 2, '=SUM(A1:B1)');

    const out = await readBack(wb);
    const cell = out.cell('C1');
    expect(cell).toContain('<f>SUM(A1:B1)</f>'); // no leading '=' in xlsx's own convention
    expect(cell).toContain('<v>5</v>');
  });

  it('never writes #CIRCULAR! (a circular reference exports as its Excel value, 0)', async () => {
    for (const mode of ['zero', 'error'] as const) {
      const wb = freshWorkbook();
      wb.setCircularReferenceMode(mode);
      wb.setFormula(undefined, 0, 0, '=B1+1');
      wb.setFormula(undefined, 0, 1, '=A1+1');
      const out = await readBack(wb);
      for (const cell of [out.cell('A1'), out.cell('B1')]) {
        expect(cell).toContain('<f>');
        expect(cell).not.toContain('CIRCULAR');
        expect(cell).toContain('<v>0</v>');
      }
      expect(out.sheet()).not.toContain('CIRCULAR');
    }
  });

  it('translates cell style to xlsx font/fill/alignment', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 'styled');
    const stylePool = wb.getStylePool();
    const styleId = stylePool.getOrCreate({
      bold: true,
      textDecoration: 'underline',
      fontColor: '#ff0000',
      backgroundColor: '#00ff00',
      textAlign: 'center',
      textWrap: true,
    });
    wb.setCell(undefined, 0, 0, { styleId });

    const out = await readBack(wb);
    const { xf, font, fill } = out.style('A1');
    expect(font).toContain('<b/>');
    expect(font).toContain('<u/>');
    expect(font).toContain('<color rgb="FFFF0000"/>');
    expect(fill).toContain('<fgColor rgb="FF00FF00"/>');
    expect(xf).toContain('<alignment horizontal="center" wrapText="1"/>');
  });

  it('translates a CSS border shorthand to an xlsx border', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 'bordered');
    const styleId = wb.getStylePool().getOrCreate({ borderTop: '2px dashed #123456' });
    wb.setCell(undefined, 0, 0, { styleId });

    const out = await readBack(wb);
    expect(out.style('A1').border).toContain('<top style="dashed"><color rgb="FF123456"/></top>');
  });

  it('translates a currency format to an Excel number format code', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 1234.5);
    const formatId = wb.getFormatPool().getOrCreate({
      type: 'currency',
      currencyCode: 'USD',
      decimalPlaces: 2,
      useThousandsSeparator: true,
    });
    wb.setCell(undefined, 0, 0, { formatId });

    const out = await readBack(wb);
    expect(out.style('A1').numFmt).toBe('"$"#,##0.00');
  });

  it('carries merged regions, frozen panes, and hidden rows/columns', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 'merged');
    wb.mergeCells({ startRow: 0, startCol: 0, endRow: 1, endCol: 1 });
    wb.getSheet().setFreeze(1, 1);
    wb.getSheet().hideRow(2);
    wb.getSheet().hideCol(2);
    // Cells past the merge/freeze/hide so the bounded export loop reaches them.
    wb.setCellValue(undefined, 2, 2, 'x');

    const out = await readBack(wb);
    expect(out.sheet()).toContain('<mergeCell ref="A1:B2"/>'); // B2 is inside it
    expect(out.sheet()).toMatch(/<pane xSplit="1" ySplit="1"[^>]* state="frozen"\/>/);
    expect(out.sheet()).toMatch(/<row r="3"[^>]* hidden="1"/);
    expect(out.sheet()).toMatch(/<col min="3" max="3"[^>]* hidden="1"/);
  });

  it('exports every sheet, in order', async () => {
    const wb = freshWorkbook();
    wb.addSheet('Second');
    wb.addSheet('Third');

    const out = await readBack(wb);
    expect(out.sheetNames).toEqual(['Sheet1', 'Second', 'Third']);
  });
});

describe('importFromXlsx on a file without worksheets', () => {
  it('rejects it and leaves the workbook untouched', async () => {
    // a package whose workbook lists no sheet
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>');
    zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    zip.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>');
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 'keep');
    await expect(importFromXlsx(bytes, wb)).rejects.toThrow(/no worksheets/);
    expect(wb.getCellValue(undefined, 0, 0)).toBe('keep');
  });
});

describe('importFromXlsx on files that must not be opened', () => {
  const ole = (...streams: string[]) =>
    Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...Array(512).fill(0), ...streams.flatMap((s) => [...Array.from(s).flatMap((c) => [c.charCodeAt(0), 0]), 0, 0])]);

  it.each([
    ['an encrypted package', ole('EncryptionInfo', 'EncryptedPackage'), 'encrypted'],
    ['a legacy .xls', ole('Workbook'), 'legacy-binary'],
    ['random bytes', Uint8Array.from({ length: 512 }, (_, i) => (i * 31 + 7) & 0xff), 'not-a-package'],
    ['an empty file', new Uint8Array(0), 'not-a-package'],
  ])('fails %s with a named ImportError and leaves the workbook untouched', async (_name, bytes, code) => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 'keep');
    await expect(importFromXlsx(bytes, wb)).rejects.toMatchObject({ name: 'ImportError', code });
    expect(wb.getCellValue(undefined, 0, 0)).toBe('keep');
  });

  it('takes the import limits as an option', async () => {
    const bytes = await exportToXlsx(freshWorkbook());
    await expect(importFromXlsx(bytes, freshWorkbook(), { limits: { maxEntries: 1 } })).rejects.toMatchObject({ code: 'size-limit' });
  });
});

describe('importFromXlsx: what the import limits cut is in the loss it returns', () => {
  const fourBySix = async () => {
    const wb = freshWorkbook();
    for (let r = 0; r < 6; r++) wb.setCellValue(undefined, r, 0, r);
    return exportToXlsx(wb);
  };

  it('adds an xlsx.package.sizeLimit item that names what was cut and the option that raises the limit, and the cells that fit are imported', async () => {
    const wb = freshWorkbook();
    const { warnings, loss } = await importFromXlsx(await fourBySix(), wb, { limits: { maxTotalCells: 4 } });
    expect(wb.getCellValue(undefined, 3, 0)).toBe(3);
    expect(wb.getCellValue(undefined, 4, 0)).toBeFalsy();
    expect(warnings).toEqual([expect.stringContaining('maxTotalCells, 4; raise it with the limits option')]);
    expect(loss.format).toBe('xlsx');
    expect(loss.items).toEqual([
      {
        id: 'xlsx.package.sizeLimit',
        label: 'sheet(s) cut at the cell limit',
        count: 1,
        where: [expect.any(String)],
        effect: 'lost: the cells past maxTotalCells (4) over the workbook were not imported; raise it with the `limits` option of the import',
      },
    ]);
    expect(hasImportLoss(loss)).toBe(true);
    expect(describeImportLoss(loss)).toEqual([expect.stringMatching(/^1 × sheet\(s\) cut at the cell limit \(.+\) — lost: the cells past maxTotalCells \(4\)/)]);
  });

  it('adds nothing when nothing was cut, and appends to the items the detector found otherwise', async () => {
    const bytes = await fourBySix();
    const { loss } = await importFromXlsx(bytes, freshWorkbook());
    expect(loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit')).toEqual([]);
    // a limit that leaves one cell of two: the item is the last of the report, after whatever the detector found
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 1);
    wb.setCellValue(undefined, 0, 1, 2);
    const cut = await importFromXlsx(await exportToXlsx(wb), freshWorkbook(), { limits: { maxTotalCells: 1 } });
    expect(cut.loss.items.map((i) => i.id)).toEqual(['xlsx.package.sizeLimit']);
  });
});

describe('exportToXlsx -> importFromXlsx round-trips', () => {
  it('exports the active sheet as the one the file opens on', async () => {
    const wb = freshWorkbook();
    const second = wb.addSheet('Second');
    wb.addSheet('Third');
    wb.setActiveSheet(second.id);

    const wb2 = new WorkbookImpl('wb2', 'WB2');
    await importFromXlsx(await exportToXlsx(wb), wb2);
    expect(wb2.getSheet().name).toBe('Second');
    const out = await readBack(wb);
    expect(out.workbook).toMatch(/<workbookView [^>]*activeTab="1"/);
  });

  it('round-trips plain values, formulas, and every sheet', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 'hello');
    wb.setCellValue(undefined, 0, 1, 42);
    wb.setCellValue(undefined, 0, 2, true);
    wb.setFormula(undefined, 1, 0, '=SUM(B1)');
    wb.addSheet('Second');

    const bytes = await exportToXlsx(wb);
    const wb2 = new WorkbookImpl('wb2', 'WB2');
    const { warnings } = await importFromXlsx(bytes, wb2);

    expect(warnings).toEqual([]);
    expect(Array.from(wb2.sheets.values()).map((s) => s.name)).toEqual(['Sheet1', 'Second']);
    expect(wb2.getCellValue(undefined, 0, 0)).toBe('hello');
    expect(wb2.getCellValue(undefined, 0, 1)).toBe(42);
    expect(wb2.getCellValue(undefined, 0, 2)).toBe(true);
    expect(wb2.getCell(undefined, 1, 0)?.formula).toBe('=SUM(B1)');
  });

  it('round-trips style and a currency format', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 1234.5);
    const styleId = wb.getStylePool().getOrCreate({ bold: true, fontColor: '#ff0000' });
    const formatId = wb.getFormatPool().getOrCreate({
      type: 'currency', currencyCode: 'USD', decimalPlaces: 2, useThousandsSeparator: true,
    });
    wb.setCell(undefined, 0, 0, { styleId, formatId });

    const bytes = await exportToXlsx(wb);
    const wb2 = new WorkbookImpl('wb2', 'WB2');
    await importFromXlsx(bytes, wb2);

    const cell = wb2.getCell(undefined, 0, 0);
    const style = wb2.getStylePool().get(cell!.styleId!);
    const format = wb2.getFormatPool().get(cell!.formatId!);
    expect(style).toMatchObject({ bold: true, fontColor: '#ff0000' });
    expect(format).toMatchObject({ type: 'currency', currencyCode: 'USD', decimalPlaces: 2, useThousandsSeparator: true });
  });

  it('round-trips merged regions, frozen panes, and hidden rows/columns', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 'merged');
    wb.mergeCells({ startRow: 0, startCol: 0, endRow: 1, endCol: 1 });
    wb.getSheet().setFreeze(1, 1);
    wb.getSheet().hideRow(2);
    wb.getSheet().hideCol(2);
    wb.setCellValue(undefined, 2, 2, 'x');

    const bytes = await exportToXlsx(wb);
    const wb2 = new WorkbookImpl('wb2', 'WB2');
    await importFromXlsx(bytes, wb2);

    const sheet2 = wb2.getSheet();
    expect(sheet2.getMergeAt(0, 0)).toEqual({ startRow: 0, startCol: 0, endRow: 1, endCol: 1 });
    expect(sheet2.getFrozenRows()).toBe(1);
    expect(sheet2.getFrozenCols()).toBe(1);
    expect(sheet2.isRowHidden(2)).toBe(true);
    expect(sheet2.isColHidden(2)).toBe(true);
  });

  it('replaces the target workbook entirely rather than merging into it', async () => {
    const wb = freshWorkbook();
    wb.setCellValue(undefined, 0, 0, 'from file');

    const bytes = await exportToXlsx(wb);
    const target = new WorkbookImpl('target', 'Target');
    target.addSheet('PreExisting');
    target.setCellValue(undefined, 5, 5, 'should be gone');

    await importFromXlsx(bytes, target);

    expect(Array.from(target.sheets.values()).map((s) => s.name)).toEqual(['Sheet1']);
    expect(target.getCellValue(undefined, 0, 0)).toBe('from file');
    expect(target.getCellValue(undefined, 5, 5)).toBeNull();
  });
});

describe('importFromXlsx: merges are applied in bulk, as mergeCells would one by one', () => {
  it('imports merges per sheet with the covered cells gone, no undo history, and the result equal to merging by hand', async () => {
    const source = freshWorkbook();
    source.setCellValue(undefined, 0, 0, 'a');
    source.setCellValue(undefined, 0, 1, 'b');
    source.setCellValue(undefined, 4, 4, 'c');
    source.mergeCells({ startRow: 0, startCol: 0, endRow: 1, endCol: 1 });
    source.mergeCells({ startRow: 4, startCol: 4, endRow: 4, endCol: 6 });
    const second = source.addSheet('Second').id;
    source.setCellValue(second, 2, 2, 'x');
    source.mergeCells({ startRow: 2, startCol: 2, endRow: 3, endCol: 3 }, second);
    const bytes = await exportToXlsx(source);

    const target = freshWorkbook();
    const { warnings } = await importFromXlsx(bytes, target);
    const [first, other] = Array.from(target.sheets.values());
    expect(first.getMergedRegions()).toEqual([
      { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
      { startRow: 4, startCol: 4, endRow: 4, endCol: 6 },
    ]);
    expect(other.getMergedRegions()).toEqual([{ startRow: 2, startCol: 2, endRow: 3, endCol: 3 }]);
    // the covered cell is gone, the anchor stays
    expect(first.getCell(0, 1)).toBeUndefined();
    expect(first.getCell(0, 0)?.value).toBe('a');
    expect(warnings).toEqual([]);
    // a load replaces the document: nothing to undo (one step per merge would have taken the merges back one at a time)
    expect(target.canUndo()).toBe(false);
  });

  it('applies overlapping merges as one by one would (the later wins), however many, with no warning and no loss', async () => {
    const JSZip = (await import('jszip')).default;
    const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    const RELS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
    const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const build = async (merges: string[]): Promise<Uint8Array> => {
      const zip = new JSZip();
      zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>');
      zip.file('_rels/.rels', `<Relationships ${RELS}><Relationship Id="rId1" Type="${OD}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
      zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`);
      zip.file('xl/_rels/workbook.xml.rels', `<Relationships ${RELS}><Relationship Id="rId1" Type="${OD}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
      zip.file('xl/worksheets/sheet1.xml', `<worksheet ${MAIN}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><mergeCells>${merges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells></worksheet>`);
      return zip.generateAsync({ type: 'uint8array' });
    };

    // a few: the later merge drops the earlier it overlaps, and none is left out
    const few = freshWorkbook();
    const ok = await importFromXlsx(await build(['A1:C3', 'B2:D4', 'F1:G2']), few);
    expect(few.getSheet().getMergedRegions()).toEqual([
      { startRow: 1, startCol: 1, endRow: 3, endCol: 3 },
      { startRow: 0, startCol: 5, endRow: 1, endCol: 6 },
    ]);
    expect(ok.warnings).toEqual([]);

    // 20,005 in a chain, each over the next (more than the 20,000 an earlier version decided): all are decided, only the last stays
    const chain = Array.from({ length: 20_005 }, (_, i) => `A${i * 2 + 1}:B${i * 2 + 3}`);
    const wb = freshWorkbook();
    const long = await importFromXlsx(await build(chain), wb);
    expect(long.warnings).toEqual([]);
    expect(long.loss.items.map((i) => i.id)).not.toContain('xlsx.merges.overlapping');
    expect(wb.getSheet().getMergedRegions()).toEqual([{ startRow: 40_008, startCol: 0, endRow: 40_010, endCol: 1 }]);
  }, 60_000);
});
