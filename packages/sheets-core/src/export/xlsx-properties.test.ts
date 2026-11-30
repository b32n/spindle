import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { WorkbookImpl } from '../workbook';

async function patched(wb: WorkbookImpl, edit: (files: Record<string, string>) => void): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await exportToXlsx(wb));
  const files: Record<string, string> = {};
  for (const name of ['xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml']) {
    const f = zip.file(name);
    if (f) files[name] = await f.async('string');
  }
  edit(files);
  for (const [name, text] of Object.entries(files)) zip.file(name, text);
  return zip.generateAsync({ type: 'uint8array' });
}

const read = async (bytes: Uint8Array, name: string): Promise<string> => (await JSZip.loadAsync(bytes)).file(name)!.async('string');

function book(): WorkbookImpl {
  const wb = new WorkbookImpl('w', 'W');
  wb.setCellValue(undefined, 0, 0, 'one');
  const two = wb.addSheet('Two').id;
  const three = wb.addSheet('Three').id;
  wb.setCellValue(two, 0, 0, 'two');
  wb.setCellValue(three, 0, 0, 'three');
  return wb;
}

describe('sheet and workbook properties through XLSX', () => {
  it('writes state, tab colour, zoom, hidden grid lines, rtl, date1904 and calcPr, and reads them back identically', async () => {
    const wb = book();
    const [one, two, three] = [...wb.sheets.keys()];
    wb.getSheet(one).setTabColor('#ff8800');
    wb.getSheet(one).setZoom(150);
    wb.getSheet(one).setShowGridLines(false);
    wb.getSheet(one).setRtl(true);
    wb.setSheetVisibility(two, 'hidden');
    wb.setSheetVisibility(three, 'veryHidden');
    wb.setDate1904(true);
    wb.setCalcSettings({ calcMode: 'manual', iterate: true, iterateCount: 20, iterateDelta: 0.5, fullPrecision: false, refMode: 'R1C1', calcOnSave: false });
    const bytes = await exportToXlsx(wb);

    const workbookXml = await read(bytes, 'xl/workbook.xml');
    expect(workbookXml).toMatch(/<workbookPr[^>]*date1904="1"/);
    expect(workbookXml).toMatch(/<sheet [^>]*name="Two"[^>]*state="hidden"/);
    expect(workbookXml).toMatch(/<sheet [^>]*name="Three"[^>]*state="veryHidden"/);
    expect(workbookXml).toMatch(/<calcPr calcId="171027" calcMode="manual" refMode="R1C1" iterate="1" calcOnSave="0" fullPrecision="0" iterateCount="20" iterateDelta="0.5"\/>/);
    const sheetXml = await read(bytes, 'xl/worksheets/sheet1.xml');
    expect(sheetXml).toMatch(/<tabColor rgb="FFFF8800"\/>/);
    expect(sheetXml).toMatch(/<sheetView[^>]*zoomScale="150"/);
    expect(sheetXml).toMatch(/<sheetView[^>]*showGridLines="0"/);
    expect(sheetXml).toMatch(/<sheetView[^>]*rightToLeft="1"/);

    const back = new WorkbookImpl('b', 'B');
    const { loss } = await importFromXlsx(bytes, back);
    expect(loss.items.map((i) => i.id)).toEqual([]);
    expect(back.date1904).toBe(true);
    expect(back.calcSettings).toEqual({ calcMode: 'manual', iterate: true, iterateCount: 20, iterateDelta: 0.5, fullPrecision: false, refMode: 'R1C1', calcOnSave: false });
    const ids = [...back.sheets.keys()];
    expect(back.getSheet(ids[0]).config).toMatchObject({ tabColor: '#ff8800', zoom: 150, showGridLines: false, rtl: true });
    expect(back.getSheet(ids[1]).getVisibility()).toBe('hidden');
    expect(back.getSheet(ids[2]).getVisibility()).toBe('veryHidden');
    // export again: the same bytes of the parts that carry them (identity)
    const again = await exportToXlsx(back);
    for (const part of ['xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']) expect(await read(again, part)).toBe(await read(bytes, part));
  });

  it('writes fullCalcOnLoad as the model has it (true as 1, false as 0), and when the model says nothing only for formulas the engine could not compute, never in manual mode', async () => {
    const through = async (settings: Parameters<WorkbookImpl['setCalcSettings']>[0], cachedOnly: boolean) => {
      const wb = book();
      wb.setCalcSettings(settings);
      // (the model stores true and false as they are)
      expect(wb.calcSettings?.fullCalcOnLoad).toBe(settings?.fullCalcOnLoad);
      if (cachedOnly) wb.setCell(undefined, 5, 5, { value: 7, formula: 'FUTUREFN(1)', cachedOnly: true });
      const bytes = await exportToXlsx(wb);
      const back = new WorkbookImpl('x', 'X');
      await importFromXlsx(bytes, back);
      // a re-export of what was read is the same workbook.xml, and a second read the same model
      const again = await exportToXlsx(back);
      expect(await read(again, 'xl/workbook.xml')).toBe(await read(bytes, 'xl/workbook.xml'));
      const third = new WorkbookImpl('y', 'Y');
      await importFromXlsx(again, third);
      expect(third.calcSettings).toEqual(back.calcSettings);
      return { xml: (await read(bytes, 'xl/workbook.xml')).match(/<calcPr[^>]*\/>/)![0], settings: back.calcSettings };
    };
    // explicit values, with and without such formulas
    expect(await through({ fullCalcOnLoad: true }, false)).toEqual({ xml: '<calcPr calcId="171027" fullCalcOnLoad="1"/>', settings: { fullCalcOnLoad: true } });
    expect(await through({ fullCalcOnLoad: false }, false)).toEqual({ xml: '<calcPr calcId="171027" fullCalcOnLoad="0"/>', settings: { fullCalcOnLoad: false } });
    expect(await through({ fullCalcOnLoad: false }, true)).toEqual({ xml: '<calcPr calcId="171027" fullCalcOnLoad="0"/>', settings: { fullCalcOnLoad: false } });
    expect(await through({ calcMode: 'manual', fullCalcOnLoad: true }, false)).toEqual({ xml: '<calcPr calcId="171027" calcMode="manual" fullCalcOnLoad="1"/>', settings: { calcMode: 'manual', fullCalcOnLoad: true } });
    // an explicit true next to formulas the engine could not compute is what the writer gives such a file anyway: the same file, the same model after a re-open
    expect(await through({ fullCalcOnLoad: true }, true)).toEqual({ xml: '<calcPr calcId="171027" fullCalcOnLoad="1"/>', settings: undefined });
    // nothing said, a plain workbook: nothing is written
    expect(await through(undefined, false)).toEqual({ xml: '<calcPr calcId="171027"/>', settings: undefined });
    // nothing said, formulas the engine could not compute: asked for
    expect(await through(undefined, true)).toEqual({ xml: '<calcPr calcId="171027" fullCalcOnLoad="1"/>', settings: undefined });
    expect(await through({ iterate: true }, true)).toEqual({ xml: '<calcPr calcId="171027" iterate="1" fullCalcOnLoad="1"/>', settings: { iterate: true } });
    // manual mode is never overridden
    expect(await through({ calcMode: 'manual' }, true)).toEqual({ xml: '<calcPr calcId="171027" calcMode="manual"/>', settings: { calcMode: 'manual' } });
    expect(await through({ calcMode: 'manual' }, false)).toEqual({ xml: '<calcPr calcId="171027" calcMode="manual"/>', settings: { calcMode: 'manual' } });
  });

  it('writes nothing for a workbook without any of them (a sheet reads back without them)', async () => {
    const bytes = await exportToXlsx(book());
    const wbXml = await read(bytes, 'xl/workbook.xml');
    expect(wbXml).not.toMatch(/date1904|state="(?:hidden|veryHidden)"/);
    expect(wbXml).toMatch(/<calcPr calcId="171027"\/>/);
    const sheetXml = await read(bytes, 'xl/worksheets/sheet1.xml');
    expect(sheetXml).not.toMatch(/tabColor|zoomScale|showGridLines|rightToLeft/);
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back);
    expect(back.calcSettings).toEqual(undefined);
    expect(back.date1904).toBe(false);
  });

  it('keeps the serials of a 1904 workbook as they are (no shift) on import and export', async () => {
    const wb = book();
    wb.setDate1904(true);
    wb.setCell(undefined, 1, 0, { value: 0, formatId: wb.getFormatPool().getOrCreate({ type: 'date', dateFormat: 'YYYY-MM-DD' }) });
    wb.setCell(undefined, 2, 0, { value: 46000, formatId: wb.getFormatPool().getOrCreate({ type: 'date', dateFormat: 'YYYY-MM-DD' }) });
    const bytes = await exportToXlsx(wb);
    expect(await read(bytes, 'xl/worksheets/sheet1.xml')).toMatch(/<c r="A2"[^>]*><v>0<\/v>/);
    expect(await read(bytes, 'xl/worksheets/sheet1.xml')).toMatch(/<c r="A3"[^>]*><v>46000<\/v>/);
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back);
    expect(back.getCell(undefined, 1, 0)?.value).toBe(0);
    expect(back.getCell(undefined, 2, 0)?.value).toBe(46000);
  });

  it('makes the first visible sheet the active one when the file opens on a hidden one, and when the active sheet is hidden on export', async () => {
    const wb = book();
    const [, two, three] = [...wb.sheets.keys()];
    const bytes = await patched(wb, (f) => {
      f['xl/workbook.xml'] = f['xl/workbook.xml'].replace(/(<sheet [^>]*name="Two"[^>]*?)\/>/, '$1 state="hidden"/>').replace(/activeTab="\d+"/, 'activeTab="1"');
    });
    expect(await read(bytes, 'xl/workbook.xml')).toMatch(/activeTab="1"/);
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back);
    expect(back.getSheet(back.activeSheetId).name).toBe('Three');
    // a hidden active sheet is never written as the active tab
    wb.setActiveSheet(three);
    wb.setSheetVisibility(two, 'hidden');
    wb.activeSheetId = two;
    const out = await exportToXlsx(wb);
    expect(await read(out, 'xl/workbook.xml')).toMatch(/activeTab="0"/);
  });

  it('exports a workbook whose active sheet id is not a sheet (it opens on the first)', async () => {
    const wb = book();
    wb.activeSheetId = 'gone';
    expect(await read(await exportToXlsx(wb), 'xl/workbook.xml')).toMatch(/activeTab="0"/);
  });

  it('shows the first sheet and reports it when the file hides every worksheet', async () => {
    const wb = book();
    const bytes = await patched(wb, (f) => {
      f['xl/workbook.xml'] = f['xl/workbook.xml'].replace(/(<sheet [^>]*?)\/>/g, '$1 state="hidden"/>');
    });
    const back = new WorkbookImpl('b', 'B');
    const { loss } = await importFromXlsx(bytes, back);
    expect(back.getVisibleSheetIds()).toHaveLength(1);
    expect(back.getSheet(back.activeSheetId).name).toBe('Sheet1');
    expect(back.getHiddenSheetIds()).toHaveLength(2);
    const item = loss.items.find((i) => i.id === 'xlsx.hiddenSheets');
    expect(item).toMatchObject({ count: 1, state: 'approximated' });
    // (an ordinary hidden sheet is kept and not reported)
    const some = await patched(wb, (f) => {
      f['xl/workbook.xml'] = f['xl/workbook.xml'].replace(/(<sheet [^>]*name="Two"[^>]*?)\/>/, '$1 state="hidden"/>');
    });
    const { loss: lossSome } = await importFromXlsx(some, new WorkbookImpl('c', 'C'));
    expect(lossSome.items.find((i) => i.id === 'xlsx.hiddenSheets')).toBeUndefined();
  });

  it('survives hostile attribute values: they are left out, never written or stored', async () => {
    const wb = book();
    const bytes = await patched(wb, (f) => {
      f['xl/workbook.xml'] = f['xl/workbook.xml']
        .replace(/(<sheet [^>]*name="Two"[^>]*?)\/>/, '$1 state="__proto__"/>')
        .replace(/(<sheet [^>]*name="Three"[^>]*?)\/>/, '$1 state="HIDDEN"/>')
        .replace(/<calcPr[^>]*\/>/, '<calcPr calcMode="evil" iterateCount="99999999999" iterateDelta="-3" refMode="__proto__" iterate="maybe"/>');
      const view = (zoom: string) => (xml: string) => xml.replace(/<sheetViews>.*?<\/sheetViews>/s, '').replace('<sheetData', `<sheetViews><sheetView workbookViewId="0" zoomScale="${zoom}"/></sheetViews><sheetData`);
      f['xl/worksheets/sheet1.xml'] = view('NaN')(f['xl/worksheets/sheet1.xml']);
      f['xl/worksheets/sheet2.xml'] = view('-50')(f['xl/worksheets/sheet2.xml']);
      f['xl/worksheets/sheet3.xml'] = view('99999999999999999999')(f['xl/worksheets/sheet3.xml']);
    });
    const back = new WorkbookImpl('b', 'B');
    const { warnings } = await importFromXlsx(bytes, back);
    expect(back.getVisibleSheetIds()).toHaveLength(3);
    for (const id of back.sheets.keys()) expect(back.getSheet(id).getZoom()).toBe(100);
    expect(back.calcSettings).toBeUndefined();
    expect(warnings.some((w) => /zoom/.test(w))).toBe(true);
  });

  it('hides the sheets of a thousand-sheet workbook but keeps one', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const data = wb.getData();
    const sheets = Array.from({ length: 200 }, (_, i) => ({ ...data.sheets[0], id: `s${i}`, name: `S${i}`, config: { ...data.sheets[0].config, visibility: i === 0 ? undefined : ('hidden' as const) } }));
    wb.setData({ ...data, sheets });
    const bytes = await exportToXlsx(wb);
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back);
    expect(back.getVisibleSheetIds()).toHaveLength(1);
    expect(back.getHiddenSheetIds()).toHaveLength(199);
  });

  it('writes only valid values for a model that holds hostile ones (a peer, a saved document)', async () => {
    const wb = book();
    const [one] = [...wb.sheets.keys()];
    const s = wb.getSheet(one);
    Object.assign(s.config, { zoom: 5000, tabColor: 'url(x)', visibility: 'sometimes', rtl: 'yes' });
    wb.calcSettings = { calcMode: 'bogus', iterateCount: 1e12, iterateDelta: NaN } as never;
    const bytes = await exportToXlsx(wb);
    const sheetXml = await read(bytes, 'xl/worksheets/sheet1.xml');
    expect(sheetXml).not.toMatch(/zoomScale|tabColor|rightToLeft/);
    expect(await read(bytes, 'xl/workbook.xml')).not.toMatch(/state="(?:hidden|veryHidden|sometimes)"|iterateCount|calcMode|iterateDelta/);
  });
});
