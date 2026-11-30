import { MAX_ITERATE_COUNT, MAX_ZOOM, MIN_ZOOM, sameCalcSettings, sanitizeCalcSettings, sanitizeTabColor, sanitizeVisibility, sanitizeZoom } from './sheet-properties';

describe('sanitizeVisibility', () => {
  it.each(['visible', 'hidden', 'veryHidden'])('%s is a state', (v) => expect(sanitizeVisibility(v)).toBe(v));
  it.each([undefined, null, '', 'Hidden', 'VERYHIDDEN', 'very hidden', 'collapsed', 1, true, {}, [], '__proto__', 'constructor', 'toString'])('%s is not a state', (v) => expect(sanitizeVisibility(v)).toBeUndefined());
});

describe('sanitizeZoom', () => {
  it.each([[100, 100], [MIN_ZOOM, 10], [MAX_ZOOM, 400], [149.5, 150], [10.49, 10]])('%s -> %s', (v, e) => expect(sanitizeZoom(v)).toBe(e));
  it.each([undefined, null, '100', NaN, Infinity, -Infinity, -1, 0, 9, 9.49, 400.5, 1e9, {}, [], true])('%s is not a zoom', (v) => expect(sanitizeZoom(v)).toBeUndefined());
});

describe('sanitizeTabColor', () => {
  it('gives #rrggbb in lower case', () => expect(sanitizeTabColor('#00B050')).toBe('#00b050'));
  it.each([undefined, null, '', '00b050', '#fff', '#00b0500', '#gg0000', 'red', 'rgb(0,0,0)', 5, {}, '#00b050; background: url(x)'])('%s is not a colour', (v) => expect(sanitizeTabColor(v)).toBeUndefined());
});

describe('sanitizeCalcSettings', () => {
  it('keeps the known fields in their ranges', () => {
    const all = { calcMode: 'manual', refMode: 'R1C1', iterate: true, iterateCount: 50, iterateDelta: 0.01, fullCalcOnLoad: true, fullPrecision: false, calcOnSave: false, concurrentCalc: true, forceFullCalc: false };
    expect(sanitizeCalcSettings(all)).toEqual(all);
  });
  it.each(['auto', 'manual', 'autoNoTable'])('calcMode %s', (calcMode) => expect(sanitizeCalcSettings({ calcMode })).toEqual({ calcMode }));
  it.each([
    [{ calcMode: 'sometimes' }],
    [{ refMode: 'a1' }],
    [{ iterate: 'true' }],
    [{ iterateCount: 0 }],
    [{ iterateCount: MAX_ITERATE_COUNT + 1 }],
    [{ iterateCount: 1.5 }],
    [{ iterateCount: NaN }],
    [{ iterateCount: 1e12 }],
    [{ iterateCount: '5' }],
    [{ iterateDelta: -0.001 }],
    [{ iterateDelta: NaN }],
    [{ iterateDelta: Infinity }],
    [{ iterateDelta: '0.1' }],
    [{ unknown: true }],
  ])('%j has nothing valid', (v) => expect(sanitizeCalcSettings(v)).toBeUndefined());
  it('keeps the valid fields and drops the others', () => {
    expect(sanitizeCalcSettings({ calcMode: 'auto', iterateCount: -3, iterate: true, extra: 1 })).toEqual({ calcMode: 'auto', iterate: true });
  });
  it('accepts the bounds', () => {
    expect(sanitizeCalcSettings({ iterateCount: 1, iterateDelta: 0 })).toEqual({ iterateCount: 1, iterateDelta: 0 });
    expect(sanitizeCalcSettings({ iterateCount: MAX_ITERATE_COUNT })).toEqual({ iterateCount: 32767 });
  });
  it.each([undefined, null, 'x', 5, true, [], [{ calcMode: 'auto' }]])('%j is not a settings object', (v) => expect(sanitizeCalcSettings(v)).toBeUndefined());
  it('ignores inherited and prototype keys', () => {
    expect(sanitizeCalcSettings(JSON.parse('{"__proto__":{"calcMode":"manual"},"constructor":{"iterate":true}}'))).toBeUndefined();
    expect(sanitizeCalcSettings(Object.create({ calcMode: 'manual' }))).toBeUndefined();
    const out = sanitizeCalcSettings(JSON.parse('{"__proto__":{"x":1},"iterate":true}')) as Record<string, unknown>;
    expect(out).toEqual({ iterate: true });
    expect(({} as Record<string, unknown>).x).toBeUndefined();
  });
});

describe('sameCalcSettings', () => {
  it('compares by content', () => {
    expect(sameCalcSettings(undefined, undefined)).toBe(true);
    expect(sameCalcSettings({ iterate: true }, { iterate: true })).toBe(true);
    expect(sameCalcSettings({ iterate: true }, { iterate: false })).toBe(false);
    expect(sameCalcSettings({ iterate: true }, undefined)).toBe(false);
    expect(sameCalcSettings(undefined, { iterate: true })).toBe(false);
    expect(sameCalcSettings({ iterate: true }, { calcMode: 'auto' })).toBe(false);
    expect(sameCalcSettings({ iterate: true }, { iterate: true, calcMode: 'auto' })).toBe(false);
  });
});
