import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { chartImageOf, clearChartMemo, readChartMemo } from '../index';
import * as chartExports from '../chart';
import { detectXlsxLoss } from '../../../io/src/xlsx/loss';
import { validateXlsxPackage } from '../../../io/src/xlsx/validate-package';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { CHART_OVER_BUDGET_ID, objectNoteLines } from './xlsx-opaque';
import { exportToXlsx, importFromXlsx } from './xlsx';

// Charts drawn read only from their cached values (X11c) through the XLSX adapter: the chart parts are kept, and written back byte for byte (drawing a chart changes nothing in the file), the editor model is
// untouched (no new keys: a chart is the object it was in S16), and the one new thing told on export is a chart over the paint budget, once for its part, with the stable id.

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));
const charts = async (zip: JSZip): Promise<Map<string, Uint8Array>> => {
  const out = new Map<string, Uint8Array>();
  for (const name of Object.keys(zip.files).filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n)).sort()) out.set(name, await (zip.file(name) as JSZip.JSZipObject).async('uint8array'));
  return out;
};

beforeEach(() => clearChartMemo());

describe('grid-charts.xlsx: charts drawn from their caches, written back as they were', () => {
  it('writes every chart part back byte for byte (the nine parts, drawn or not), and the whole drawing unchanged: a download keeps the charts as the file had them', async () => {
    const original = load('grid-charts.xlsx');
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(original, wb);
    const warnings: string[] = [];
    const saved = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(await validateXlsxPackage(saved)).toEqual([]);
    const before = await charts(await JSZip.loadAsync(original));
    const after = await charts(await JSZip.loadAsync(saved));
    expect([...after.keys()]).toEqual([...before.keys()]);
    expect(before.size).toBe(9);
    for (const [name, bytes] of before) expect([name, Buffer.from(after.get(name) as Uint8Array).equals(Buffer.from(bytes))]).toEqual([name, true]);
    const drawing = async (b: Uint8Array): Promise<string> => (await (await JSZip.loadAsync(b)).file('xl/drawings/drawing1.xml')?.async('string')) as string;
    expect(await drawing(saved)).toBe(await drawing(original));
  });

  it('models each chart as the S16 object it was: nine objects of kind chart, each with its part named, and nothing else new in the model', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(load('grid-charts.xlsx'), wb);
    const objects = (wb.getSheet() as SheetImpl).getObjects();
    expect(objects.map((o) => [o.kind, o.partRefs.length, o.alt?.slice(0, 16)])).toEqual([
      ['chart', 1, 'Quarterly sales '],
      ['chart', 1, 'Revenue by regio'],
      ['chart', 1, 'Monthly visits a'],
      ['chart', 1, 'Market share by '],
      ['chart', 1, 'Chart with label'],
      ['chart', 1, 'A scatter chart:'],
      ['chart', 1, 'A stacked column'],
      ['chart', 1, 'A chart of 400 p'],
      ['chart', 1, 'A chart with no '],
    ]);
  });

  it('tells the one chart that is over the paint budget on export with the stable id, once for its part, naming the sheet, the chart and the part, and says nothing for the others', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(load('grid-charts.xlsx'), wb);
    const lines = objectNoteLines(wb);
    expect(lines).toHaveLength(1);
    expect(lines[0]).toMatch(new RegExp(`^${CHART_OVER_BUDGET_ID.replace(/\./g, '\\.')}: sheet "Charts", chart "Heavy" at [A-Z]+\\d+:[A-Z]+\\d+ \\(part xl/charts/chart8\\.xml\\) is a chart that is over the paint budget at the largest bitmap the editor paints, the file giving its box no extent \\(a box the file does not give: a two-cell anchor\\) \\(paint weight \\d+\\): it is kept, saved back as the file had it, and shown as a placeholder\\.$`));
    expect(CHART_OVER_BUDGET_ID).toBe('xlsx.charts.overBudget');
  });

  it('gives the first 20 lines and counts the rest: 23 distinct heavy chart parts; a part named by two charts is told once; a chart this peer holds no part of, and a hidden one, are not told', async () => {
    const zip = await JSZip.loadAsync(load('grid-charts.xlsx'));
    let drawing = await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string');
    let rels = await (zip.file('xl/drawings/_rels/drawing1.xml.rels') as JSZip.JSZipObject).async('string');
    const heavy = await (zip.file('xl/charts/chart8.xml') as JSZip.JSZipObject).async('string');
    const anchors = drawing.match(/<xdr:twoCellAnchor>.*?<\/xdr:twoCellAnchor>/g) as string[];
    const frame = anchors[7];
    const hidden = frame.replace(/<xdr:cNvPr id="\d+"/, '<xdr:cNvPr hidden="1" id="999"');
    let extra = '';
    for (let i = 0; i < 22; i++) {
      zip.file(`xl/charts/heavy${i}.xml`, heavy.replace('<a:t>Heavy</a:t>', `<a:t>Heavy ${i}</a:t>`));
      rels = rels.replace('</Relationships>', `<Relationship Id="rIdH${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/heavy${i}.xml"/></Relationships>`);
      extra += frame.replace(/r:id="[^"]*"/, `r:id="rIdH${i}"`).replace(/<xdr:cNvPr id="\d+"/, `<xdr:cNvPr id="${200 + i}"`);
    }
    // (the first heavy part named by a second chart, and a hidden one)
    extra += frame.replace(/<xdr:cNvPr id="\d+"/, '<xdr:cNvPr id="198"') + hidden;
    drawing = drawing.replace('</xdr:wsDr>', `${extra}</xdr:wsDr>`);
    zip.file('xl/drawings/drawing1.xml', drawing);
    zip.file('xl/drawings/_rels/drawing1.xml.rels', rels);
    // (the copies are chart parts: typed so)
    const types = await (zip.file('[Content_Types].xml') as JSZip.JSZipObject).async('string');
    zip.file('[Content_Types].xml', types.replace('</Types>', `${Array.from({ length: 22 }, (_, i) => `<Override PartName="/xl/charts/heavy${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join('')}</Types>`));
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })), wb);
    const lines = objectNoteLines(wb).filter((m) => m.startsWith(CHART_OVER_BUDGET_ID));
    // (chart8 and the 22 copies, 23 parts; the copy of a part is told once: the 22 differ in their title, so are 22 parts of their own)
    expect(lines).toHaveLength(21);
    expect(lines[20]).toBe(`${CHART_OVER_BUDGET_ID}: 3 more charts over a drawing budget are kept and shown as placeholders, in the same way.`);
    // (this peer holds none of the parts yet: nothing to tell)
    wb.opaqueParts.clear();
    expect(objectNoteLines(wb).filter((m) => m.startsWith(CHART_OVER_BUDGET_ID))).toEqual([]);
  });

  describe('one key (the content hash) and every reason, as the import tells them', () => {
    const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
    const frameOf = async (): Promise<{ zip: JSZip; frame: string; anchors: string[]; heavy: string }> => {
      const zip = await JSZip.loadAsync(load('grid-charts.xlsx'));
      const drawing = await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string');
      const anchors = drawing.match(/<xdr:twoCellAnchor>.*?<\/xdr:twoCellAnchor>/g) as string[];
      return { zip, frame: anchors[7], anchors, heavy: await (zip.file('xl/charts/chart8.xml') as JSZip.JSZipObject).async('string') };
    };
    const open = async (zip: JSZip): Promise<WorkbookImpl> => {
      const wb = new WorkbookImpl('wb', 'WB');
      await importFromXlsx(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })), wb);
      return wb;
    };
    const add = async (zip: JSZip, parts: Record<string, string>): Promise<void> => {
      const drawing = await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string');
      let rels = await (zip.file('xl/drawings/_rels/drawing1.xml.rels') as JSZip.JSZipObject).async('string');
      let types = await (zip.file('[Content_Types].xml') as JSZip.JSZipObject).async('string');
      const frame = ((drawing.match(/<xdr:twoCellAnchor>.*?<\/xdr:twoCellAnchor>/g) as string[])[7]);
      let extra = '';
      Object.keys(parts).forEach((name, i) => {
        zip.file(`xl/charts/${name}.xml`, parts[name]);
        rels = rels.replace('</Relationships>', `<Relationship Id="rIdX${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/${name}.xml"/></Relationships>`);
        types = types.replace('</Types>', `<Override PartName="/xl/charts/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`);
        extra += frame.replace(/r:id="[^"]*"/, `r:id="rIdX${i}"`).replace(/<xdr:cNvPr id="\d+"/, `<xdr:cNvPr id="${300 + i}"`);
      });
      zip.file('xl/drawings/drawing1.xml', drawing.replace('</xdr:wsDr>', `${extra}</xdr:wsDr>`));
      zip.file('xl/drawings/_rels/drawing1.xml.rels', rels);
      zip.file('[Content_Types].xml', types);
    };
    const told = (wb: WorkbookImpl): string[] => objectNoteLines(wb).filter((m) => m.startsWith(CHART_OVER_BUDGET_ID));

    it('two chart parts with the same bytes are told once (the import gives one item for them)', async () => {
      const { zip, heavy } = await frameOf();
      await add(zip, { twinA: heavy, twinB: heavy });
      // (chart8 and its two twins have one content hash: one line)
      expect(told(await open(zip))).toHaveLength(1);
    });

    it('the chart paint bound is one answer: import, export and the editor (the same table is in objectCharts.test.ts of the React package) tell a chart of the same weights over, from 60 units at the largest bitmap, and none other', async () => {
      const { zip } = await frameOf();
      const cats = (n: number): string => `<c:cat><c:strLit><c:ptCount val="${n}"/>${Array.from({ length: n }, (_, i) => `<c:pt idx="${i}"><c:v>C${i}</c:v></c:pt>`).join('')}</c:strLit></c:cat>`;
      const ser = (k: number, n: number): string => `<c:ser><c:tx><c:v>S${k}</c:v></c:tx>${cats(n)}<c:val><c:numLit><c:ptCount val="${n}"/>${Array.from({ length: n }, (_, i) => `<c:pt idx="${i}"><c:v>${(i * 7 + k) % 23}</c:v></c:pt>`).join('')}</c:numLit></c:val></c:ser>`;
      const chart = (kind: 'column' | 'line', k: number, n: number): string => {
        const series = Array.from({ length: k }, (_, j) => ser(j, n)).join('');
        return `<c:chartSpace ${NS}><c:chart><c:plotArea>${kind === 'column' ? `<c:barChart><c:barDir val="col"/>${series}</c:barChart>` : `<c:lineChart>${series}</c:lineChart>`}</c:plotArea></c:chart></c:chartSpace>`;
      };
      const TABLE: Array<[string, 'column' | 'line', number, number, boolean]> = [
        ['col4x20', 'column', 4, 20, false],
        ['col4x44', 'column', 4, 44, false],
        ['col4x45', 'column', 4, 45, true],
        ['col4x60', 'column', 4, 60, true],
        ['col1x100', 'column', 1, 100, false],
        ['line2x53', 'line', 2, 53, false],
        ['line2x54', 'line', 2, 54, true],
        ['line1x107', 'line', 1, 107, false],
        ['line1x108', 'line', 1, 108, true],
      ];
      await add(zip, Object.fromEntries(TABLE.map(([name, kind, k, n]) => [name, chart(kind, k, n)])));
      const bytes = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
      const wb = new WorkbookImpl('wb', 'WB');
      await importFromXlsx(bytes, wb);
      const toldNames = told(wb).map((l) => /\(part xl\/charts\/(\w+)\.xml\)/.exec(l)?.[1]).filter((n) => n !== 'chart8').sort();
      const over = TABLE.filter((r) => r[4]).map((r) => r[0]).sort();
      expect(toldNames).toEqual(over);
      // (the import's item counts the same charts, and the heavy part of the fixture)
      const item = (await detectXlsxLoss(bytes)).items.find((i) => i.id === 'xlsx.charts.overBudget');
      expect(item?.count).toBe(over.length + 1);
    });

    it('a chart in a two-cell anchor (no box of its own in the file) of paint weight between 150 and 240 is told, at the largest bitmap the editor paints, as the import tells it', async () => {
      const { zip } = await frameOf();
      const points = Array.from({ length: 60 }, (_, i) => i);
      const series = [0, 1].map((k) => `<c:ser><c:tx><c:v>S${k}</c:v></c:tx><c:val><c:numLit><c:ptCount val="60"/>${points.map((i) => `<c:pt idx="${i}"><c:v>${(i * 7 + k) % 23}</c:v></c:pt>`).join('')}</c:numLit></c:val></c:ser>`).join('');
      await add(zip, { line: `<c:chartSpace ${NS}><c:chart><c:plotArea><c:lineChart>${series}</c:lineChart></c:plotArea></c:chart></c:chartSpace>` });
      const lines = told(await open(zip)).filter((l) => l.includes('xl/charts/line.xml'));
      expect(lines).toHaveLength(1);
      // (a frame that states an extent of 480 x 320 px in a two-cell anchor gives no box either)
      const framed = await frameOf();
      await add(framed.zip, { line: `<c:chartSpace ${NS}><c:chart><c:plotArea><c:lineChart>${series}</c:lineChart></c:plotArea></c:chart></c:chartSpace>` });
      const drawing = await (framed.zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string');
      framed.zip.file('xl/drawings/drawing1.xml', drawing.replace(/(<xdr:cNvPr id="30\d"[^>]*\/>[^]*?<\/xdr:nvGraphicFramePr>)/, '$1<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="3048000"/></xdr:xfrm>'));
      expect(told(await open(framed.zip)).filter((l) => l.includes('xl/charts/line.xml'))).toHaveLength(1);
      expect(lines[0]).toMatch(/is a chart that is over the paint budget at the largest bitmap the editor paints, the file giving its box no extent \(a box the file does not give: a two-cell anchor\) \(paint weight (?:1[5-9]\d|2[0-3]\d)\): it is kept/);
    });

    it('a chart whose box the file gives (a one-cell anchor with its extent) is told at that extent, in the words the export has always used', async () => {
      const wb = await open((await frameOf()).zip);
      const sheet = wb.getSheet() as SheetImpl;
      const original = sheet.getObjects.bind(sheet);
      const sized = (size: { cx: number; cy: number }): void => {
        (sheet as unknown as { getObjects: () => ReturnType<SheetImpl['getObjects']> }).getObjects = () => original().map((o) => (o.kind === 'chart' && o.partRefs[0]?.name === 'xl/charts/chart8.xml' ? { ...o, anchor: { ...o.anchor, type: 'oneCell' as const }, size } : o));
      };
      sized({ cx: 1200 * 9525, cy: 800 * 9525 });
      const lines = told(wb).filter((l) => l.includes('chart8.xml'));
      expect(lines).toHaveLength(1);
      expect(lines[0]).toMatch(/is a chart that is over the paint budget at the extent the file gives it \(paint weight \d+\): it is kept/);
      // (the same part in a box of 40 x 30 px is a quarter of a megapixel at least: still over, for it is that heavy)
      sized({ cx: 40 * 9525, cy: 30 * 9525 });
      expect(told(wb).filter((l) => l.includes('chart8.xml'))).toHaveLength(1);
    });

    it('a chart with more series than the reader draws is told with the reason, and the line is the same id', async () => {
      const { zip } = await frameOf();
      const series = Array.from({ length: 65 }, (_, k) => `<c:ser><c:tx><c:v>S${k}</c:v></c:tx><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser>`).join('');
      await add(zip, { many: `<c:chartSpace ${NS}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>${series}</c:barChart></c:plotArea></c:chart></c:chartSpace>` });
      const lines = told(await open(zip));
      expect(lines).toHaveLength(2);
      expect(lines.filter((l) => /\(part xl\/charts\/many\.xml\) is a chart that is over the series, point and pie-slice caps of the editor: it is kept/.test(l))).toHaveLength(1);
    });

    it('a pie of more slices than a sheet draws (13) is told with the reason (the same id), one of 12 is not', async () => {
      const { zip } = await frameOf();
      const pie = (n: number): string => `<c:chartSpace ${NS}><c:chart><c:plotArea><c:pieChart><c:ser><c:tx><c:v>S</c:v></c:tx><c:val><c:numLit><c:ptCount val="${n}"/>${Array.from({ length: n }, (_, i) => `<c:pt idx="${i}"><c:v>${i + 1}</c:v></c:pt>`).join('')}</c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>`;
      await add(zip, { pie12: pie(12), pie13: pie(13) });
      const lines = told(await open(zip));
      expect(lines.filter((l) => /\(part xl\/charts\/pie13\.xml\) is a chart that is over the series, point and pie-slice caps of the editor: it is kept/.test(l))).toHaveLength(1);
      expect(lines.filter((l) => l.includes('pie12.xml'))).toHaveLength(0);
    });

    it('a workbook reads 64 distinct chart parts: the 65th and beyond are told with the reason, in the first 20 lines and the count of the rest, and the part that is drawn is not', async () => {
      const { zip } = await frameOf();
      const parts: Record<string, string> = {};
      for (let i = 0; i < 100; i++) parts[`p${i}`] = `<c:chartSpace ${NS}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:tx><c:v>S${i}</c:v></c:tx><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>${i}</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
      await add(zip, parts);
      const wb = await open(zip);
      const lines = told(wb);
      // (109 chart parts in the file: the 9 of the fixture and the 100; 64 are read, 45 are not: chart8 is over the paint budget and the others are beyond the budget; 20 lines and the rest counted)
      const beyond = lines.filter((l) => l.includes('beyond the chart parts one workbook reads')).length;
      expect(lines).toHaveLength(21);
      expect(beyond).toBeGreaterThan(0);
      expect(lines[20]).toMatch(/^xlsx\.charts\.overBudget: \d+ more charts over a drawing budget are kept and shown as placeholders, in the same way\.$/);
    });

    it('the same set of parts gives the same answer in any order of the objects (the choice is by content hash)', async () => {
      const { zip } = await frameOf();
      const parts: Record<string, string> = {};
      for (let i = 0; i < 70; i++) parts[`p${i}`] = `<c:chartSpace ${NS}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:tx><c:v>S${i}</c:v></c:tx><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>${i}</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
      await add(zip, parts);
      const wb = await open(zip);
      const names = (): string[] => told(wb).flatMap((l) => l.match(/part (xl\/charts\/p\d+\.xml)/)?.[1] ?? []).sort();
      const first = names();
      const sheet = wb.getSheet() as SheetImpl;
      const original = sheet.getObjects.bind(sheet);
      (sheet as unknown as { getObjects: () => ReturnType<SheetImpl['getObjects']> }).getObjects = () => [...original()].reverse();
      expect(names()).toEqual(first);
    });
  });

  it('says nothing of a chart whose drawing names no part (its relationship is gone): it is the placeholder it always was', async () => {
    const zip = await JSZip.loadAsync(load('grid-charts.xlsx'));
    const rels = await (zip.file('xl/drawings/_rels/drawing1.xml.rels') as JSZip.JSZipObject).async('string');
    // (the heavy chart, the eighth, has no relationship)
    zip.file('xl/drawings/_rels/drawing1.xml.rels', rels.replace(/<Relationship [^>]*chart8\.xml"[^>]*\/>/, ''));
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })), wb);
    expect((wb.getSheet() as SheetImpl).getObjects().filter((o) => o.kind === 'chart' && o.partRefs.length === 0)).toHaveLength(1);
    expect(objectNoteLines(wb)).toEqual([]);
  });

  describe('a chart part that is not typed as a chart part (chartex, application/xml) is no chart one workbook reads: told on neither side as over a budget, import and export agreeing', () => {
    const retyped = async (part: string, type: string): Promise<Uint8Array> => {
      const zip = await JSZip.loadAsync(load('grid-charts.xlsx'));
      const types = await (zip.file('[Content_Types].xml') as JSZip.JSZipObject).async('string');
      const next = types.replace(new RegExp(`(PartName="/${part.replace('/', '\\/')}" ContentType=")[^"]*"`), `$1${type}"`);
      expect(next).not.toBe(types);
      zip.file('[Content_Types].xml', next);
      return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
    };
    const toldBoth = async (bytes: Uint8Array): Promise<{ exported: string[]; imported: string[] }> => {
      const wb = new WorkbookImpl('wb', 'WB');
      await importFromXlsx(bytes, wb);
      const exported = objectNoteLines(wb).filter((m) => m.startsWith(CHART_OVER_BUDGET_ID)).map((m) => /\(part ([^)]*)\)/.exec(m)?.[1] ?? m);
      const report = await detectXlsxLoss(bytes);
      const item = report.items.find((i) => i.id === CHART_OVER_BUDGET_ID);
      return { exported, imported: item === undefined ? [] : [`${item.count}`] };
    };

    it.each(['application/vnd.ms-office.chartex+xml', 'application/xml'])('a light chart (chart1) typed %s is told on neither side', async (type) => {
      const { exported, imported } = await toldBoth(await retyped('xl/charts/chart1.xml', type));
      // (the heavy chart8 is still told: once, on both sides)
      expect(exported).toEqual(['xl/charts/chart8.xml']);
      expect(imported).toEqual(['1']);
    });

    it.each(['application/vnd.ms-office.chartex+xml', 'application/xml'])('the heavy chart (chart8) typed %s is told on neither side: it is not a chart part, so no budget is the reason', async (type) => {
      const { exported, imported } = await toldBoth(await retyped('xl/charts/chart8.xml', type));
      expect(exported).toEqual([]);
      expect(imported).toEqual([]);
    });

    it('the unchanged fixture is told on both sides as the same one chart', async () => {
      const { exported, imported } = await toldBoth(load('grid-charts.xlsx'));
      expect(exported).toEqual(['xl/charts/chart8.xml']);
      expect(imported).toEqual(['1']);
    });
  });

  it('hands the editor\'s React package the reader and the drawer of a chart part, through this package', async () => {
    const zip = await JSZip.loadAsync(load('grid-charts.xlsx'));
    const read = readChartMemo('h', await (zip.file('xl/charts/chart1.xml') as JSZip.JSZipObject).async('uint8array'));
    expect(read.ok && read.data.kind).toBe('column');
    const drawing = chartImageOf((read.ok && read.data) as never, 480, 320);
    expect(drawing.label).toBe('Quarterly sales: column chart, 2 series (North, South), 4 categories');
    expect(drawing.svg).not.toContain('<text');
  });
});

describe('what this package hands the editor\'s React package to draw a chart part', () => {
  it('is the memoised reader, its budget and the drawer, each a value that is there', () => {
    const names = ['readChartMemo', 'clearChartMemo', 'admitChartParts', 'chartImageOf', 'chartReadStats', 'MAX_CHART_MEMO', 'MAX_CHART_PART_BYTES', 'pieOver', 'chartPaintOver', 'MAX_PIE_SLICES', 'MAX_CHART_PAINT_COST', 'isChartPartType'];
    for (const n of names) expect([n, (chartExports as Record<string, unknown>)[n] !== undefined]).toEqual([n, true]);
    expect(Object.keys(chartExports).sort()).toEqual([...names].sort());
  });
});
