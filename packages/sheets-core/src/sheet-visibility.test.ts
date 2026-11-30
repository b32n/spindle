import { WorkbookImpl } from './workbook';
import type { WorkbookData } from './types';

function three(): { wb: WorkbookImpl; a: string; b: string; c: string } {
  const wb = new WorkbookImpl('w', 'W');
  const a = wb.getSheet(undefined).id;
  const b = wb.addSheet('Two').id;
  const c = wb.addSheet('Three').id;
  return { wb, a, b, c };
}

describe('sheet visibility', () => {
  it('hides, very-hides and shows a sheet; hidden ones are not listed as tabs and only hidden ones can be unhidden', () => {
    const { wb, a, b, c } = three();
    expect(wb.getVisibleSheetIds()).toEqual([a, b, c]);
    wb.setSheetVisibility(b, 'hidden');
    wb.setSheetVisibility(c, 'veryHidden');
    expect(wb.getVisibleSheetIds()).toEqual([a]);
    expect(wb.getHiddenSheetIds()).toEqual([b]);
    expect(wb.isSheetVisible(b)).toBe(false);
    expect(wb.isSheetVisible('nope')).toBe(false);
    expect(wb.getSheet(b).getVisibility()).toBe('hidden');
    wb.setSheetVisibility(b, 'visible');
    expect(wb.getVisibleSheetIds()).toEqual([a, b]);
    expect(wb.getSheet(b).config.visibility).toBeUndefined();
  });

  it('ignores an unknown state and a no-op change', () => {
    const { wb, b } = three();
    wb.setSheetVisibility(b, 'collapsed' as never);
    wb.setSheetVisibility(b, 'visible');
    expect(wb.getSheet(b).getVisibility()).toBe('visible');
    expect(() => wb.setSheetVisibility('nope', 'hidden')).toThrow('Sheet not found');
    wb.getSheet(b).setVisibility('nonsense' as never);
    expect(wb.getSheet(b).getVisibility()).toBe('visible');
  });

  it('never hides the last visible sheet, and never deletes it while hidden sheets remain', () => {
    const { wb, a, b, c } = three();
    wb.setSheetVisibility(b, 'hidden');
    wb.setSheetVisibility(c, 'veryHidden');
    expect(() => wb.setSheetVisibility(a, 'hidden')).toThrow('Cannot hide the last visible sheet');
    expect(() => wb.setSheetVisibility(a, 'veryHidden')).toThrow('Cannot hide the last visible sheet');
    expect(() => wb.deleteSheet(a)).toThrow('Cannot delete the last visible sheet');
    wb.deleteSheet(b); // a hidden one can go
    expect(wb.sheets.size).toBe(2);
  });

  it('hiding the active sheet moves the view to the next visible sheet, else the one before', () => {
    const { wb, a, b, c } = three();
    wb.setActiveSheet(b);
    wb.setSheetVisibility(b, 'hidden');
    expect(wb.activeSheetId).toBe(c);
    wb.setSheetVisibility(c, 'hidden');
    expect(wb.activeSheetId).toBe(a);
    const seen: string[] = [];
    wb.on('sheetChange', (e) => seen.push((e.payload as { sheetId: string }).sheetId));
    wb.setSheetVisibility(b, 'visible');
    expect(wb.activeSheetId).toBe(a);
    expect(seen).toEqual([]);
  });

  it('deleting the active sheet falls to the first visible one', () => {
    const { wb, a, b, c } = three();
    wb.setSheetVisibility(a, 'hidden');
    wb.setActiveSheet(c);
    wb.deleteSheet(c);
    expect(wb.activeSheetId).toBe(b);
  });

  it('emits workbookChange and is undone and redone', () => {
    const { wb, b } = three();
    const actions: unknown[] = [];
    wb.on('workbookChange', (e) => actions.push(e.payload));
    wb.setSheetVisibility(b, 'hidden');
    expect(actions).toContainEqual({ action: 'sheetVisibility', sheetId: b });
    expect(wb.undo()).toBe(true);
    expect(wb.isSheetVisible(b)).toBe(true);
    expect(wb.redo()).toBe(true);
    expect(wb.isSheetVisible(b)).toBe(false);
  });

  it('setData keeps the states, sanitises hostile ones and always leaves a sheet to show', () => {
    const { wb } = three();
    const data = wb.getData();
    const hostile = (v: unknown): WorkbookData => ({ ...data, sheets: data.sheets.map((s, i) => ({ ...s, config: { ...s.config, visibility: i === 1 ? (v as never) : undefined } })) });
    for (const v of ['__proto__', 'constructor', 'Hidden', 5, {}, [], null, 'visible']) {
      wb.setData(hostile(v));
      expect(wb.getVisibleSheetIds()).toHaveLength(3);
    }
    wb.setData(hostile('hidden'));
    expect(wb.getHiddenSheetIds()).toHaveLength(1);
    // every sheet hidden (a file, or two peers hiding different sheets at once): the first is shown again
    wb.setData({ ...data, sheets: data.sheets.map((s, i) => ({ ...s, config: { ...s.config, visibility: i === 2 ? 'veryHidden' : 'hidden' } })) });
    expect(wb.getVisibleSheetIds()).toEqual([data.sheets[0].id]);
    // an active sheet that is hidden falls to the first visible one
    wb.setData({ ...data, activeSheetId: data.sheets[1].id, sheets: data.sheets.map((s, i) => ({ ...s, config: { ...s.config, visibility: i === 1 ? 'hidden' : undefined } })) });
    expect(wb.activeSheetId).toBe(data.sheets[0].id);
  });

  it('a thousand sheets all hidden: one stays visible', () => {
    const wb = new WorkbookImpl('w', 'W');
    const data = wb.getData();
    const sheets = Array.from({ length: 1000 }, (_, i) => ({ ...data.sheets[0], id: `s${i}`, name: `S${i}`, config: { ...data.sheets[0].config, visibility: 'hidden' as const } }));
    wb.setData({ ...data, activeSheetId: 's500', sheets });
    expect(wb.getVisibleSheetIds()).toEqual(['s0']);
    expect(wb.activeSheetId).toBe('s0');
    expect(wb.getHiddenSheetIds()).toHaveLength(999);
  });
});

describe('sheet tab colour, zoom, grid lines and right-to-left', () => {
  it('sets and clears each, validating the value', () => {
    const wb = new WorkbookImpl('w', 'W');
    const s = wb.getSheet(undefined);
    s.setTabColor('#FF8800');
    expect(s.getTabColor()).toBe('#ff8800');
    s.setTabColor('red');
    s.setTabColor('#12');
    expect(s.getTabColor()).toBe('#ff8800');
    s.setTabColor(undefined);
    expect(s.getTabColor()).toBeUndefined();

    expect(s.getZoom()).toBe(100);
    s.setZoom(150);
    expect(s.getZoom()).toBe(150);
    for (const bad of [NaN, Infinity, -5, 0, 9, 401, 1e12]) s.setZoom(bad);
    expect(s.getZoom()).toBe(150);
    s.setZoom(100);
    expect(s.config.zoom).toBeUndefined();
    s.setZoom(10);
    expect(s.getZoom()).toBe(10);
    s.setZoom(400);
    expect(s.getZoom()).toBe(400);

    expect(s.getShowGridLines()).toBe(true);
    s.setShowGridLines(false);
    expect(s.getShowGridLines()).toBe(false);
    s.setShowGridLines(true);
    expect(s.config.showGridLines).toBe(true);

    expect(s.isRtl()).toBe(false);
    s.setRtl(true);
    expect(s.isRtl()).toBe(true);
    s.setRtl(false);
    expect(s.config.rtl).toBeUndefined();
  });

  it('round trips through getData and setData, sanitising hostile values', () => {
    const wb = new WorkbookImpl('w', 'W');
    const s = wb.getSheet(undefined);
    s.setTabColor('#00b050');
    s.setZoom(75);
    s.setRtl(true);
    s.setShowGridLines(false);
    const data = wb.getData();
    expect(data.sheets[0].config).toMatchObject({ tabColor: '#00b050', zoom: 75, rtl: true, showGridLines: false });
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(data);
    expect(copy.getSheet(undefined).config).toMatchObject({ tabColor: '#00b050', zoom: 75, rtl: true, showGridLines: false });
    const evil = { ...data, sheets: [{ ...data.sheets[0], config: { ...data.sheets[0].config, tabColor: 'url(javascript:1)', zoom: NaN, rtl: 'yes' as never } }] };
    copy.setData(evil);
    expect(copy.getSheet(undefined).config).toMatchObject({ tabColor: undefined, zoom: undefined, rtl: undefined });
  });

  it('is undone with the structure', () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.recordHistory();
    wb.getSheet(undefined).setZoom(200);
    expect(wb.undo()).toBe(true);
    expect(wb.getSheet(undefined).getZoom()).toBe(100);
  });
});

describe('calculation settings', () => {
  it('stores validated settings, ignores a repeat and clears with undefined', () => {
    const wb = new WorkbookImpl('w', 'W');
    const seen: unknown[] = [];
    wb.on('workbookChange', (e) => seen.push(e.payload));
    wb.setCalcSettings({ calcMode: 'manual', iterate: true, iterateCount: 9999999, iterateDelta: -1 } as never);
    expect(wb.calcSettings).toEqual({ calcMode: 'manual', iterate: true });
    expect(wb.getData().calcSettings).toEqual({ calcMode: 'manual', iterate: true });
    wb.setCalcSettings({ iterate: true, calcMode: 'manual' });
    expect(seen).toEqual([{ action: 'calcSettings' }]);
    wb.setCalcSettings(undefined);
    expect(wb.calcSettings).toBeUndefined();
    expect(wb.getData().calcSettings).toBeUndefined();
    wb.setData({ ...wb.getData(), calcSettings: { refMode: 'R1C1', bogus: 1 } as never });
    expect(wb.calcSettings).toEqual({ refMode: 'R1C1' });
  });
});

describe('edge cases of the sheet list', () => {
  it('loads a document with no sheets without throwing', () => {
    const wb = new WorkbookImpl('w', 'W');
    const data = wb.getData();
    expect(() => wb.setData({ ...data, sheets: [] })).not.toThrow();
    expect(wb.getVisibleSheetIds()).toEqual([]);
  });
});
