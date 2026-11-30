import { MAX_ZOOM, MIN_ZOOM, sheetViewProps, tabColorOf, validZoom } from './sheet-props';

describe('validZoom', () => {
  it.each([
    [100, 100],
    [10, 10],
    [400, 400],
    [149.5, 150],
    [10.4, 10],
    [399.6, 400],
  ])('%s -> %s', (value, expected) => expect(validZoom(value)).toBe(expected));

  it.each([undefined, NaN, Infinity, -Infinity, 0, -1, 9, 9.4, 400.5, 401, 1e9, -1e9])('%s is not a zoom', (value) => expect(validZoom(value)).toBeUndefined());

  it('has the range of Excel', () => expect([MIN_ZOOM, MAX_ZOOM]).toEqual([10, 400]));
});

describe('sheetViewProps', () => {
  it('has nothing for no view', () => expect(sheetViewProps([])).toEqual({}));

  it('reads the first view only', () => {
    expect(sheetViewProps([{ activeCells: [], zoomScale: 150 }, { activeCells: [], zoomScale: 50 }])).toEqual({ zoom: 150 });
  });

  it('does not carry the defaults', () => {
    expect(sheetViewProps([{ activeCells: [], zoomScale: 100, showGridLines: true, rightToLeft: false }])).toEqual({});
  });

  it('reports a zoom that is not usable and keeps the other properties', () => {
    expect(sheetViewProps([{ activeCells: [], zoomScale: 4000, showGridLines: false, rightToLeft: true }])).toEqual({ badZoom: 4000, showGridLines: false, rtl: true });
  });

  it('does not take zoomScaleNormal', () => {
    expect(sheetViewProps([{ activeCells: [], zoomScaleNormal: 200 }])).toEqual({});
  });
});

describe('tabColorOf', () => {
  it('gives #rrggbb in lower case', () => expect(tabColorOf({ tabColor: { resolved: '#00B050' } })).toBe('#00b050'));
  it.each([undefined, '', 'red', '#fff', '#00b0500', '00b050', '#gg0000'])('%s is not a colour', (resolved) => expect(tabColorOf({ tabColor: { resolved } })).toBeUndefined());
  it('has none without a tab colour', () => expect(tabColorOf({})).toBeUndefined());
});
