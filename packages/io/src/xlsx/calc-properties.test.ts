import { calcPrAttributes, MAX_ITERATE_COUNT } from './calc-properties';

describe('calcPrAttributes', () => {
  it('has nothing for no settings, empty settings or only invalid ones', () => {
    expect(calcPrAttributes(undefined)).toBeUndefined();
    expect(calcPrAttributes({})).toBeUndefined();
    expect(calcPrAttributes(null as never)).toBeUndefined();
    expect(calcPrAttributes('x' as never)).toBeUndefined();
    expect(calcPrAttributes({ calcMode: 'x', refMode: 'y', iterate: 'true', iterateCount: 0, iterateDelta: -1 } as never)).toBeUndefined();
  });

  it('writes every field in range, after the writer\'s own calcId', () => {
    expect(calcPrAttributes({ calcMode: 'autoNoTable', refMode: 'A1', iterate: false, fullCalcOnLoad: true, calcOnSave: true, fullPrecision: true, concurrentCalc: false, forceFullCalc: true, iterateCount: MAX_ITERATE_COUNT, iterateDelta: 1e-7 })).toBe(
      'calcId="171027" calcMode="autoNoTable" refMode="A1" iterate="0" calcOnSave="1" fullPrecision="1" concurrentCalc="0" forceFullCalc="1" iterateCount="32767" iterateDelta="1e-7" fullCalcOnLoad="1"'
    );
  });

  it.each([[0], [-1], [1.5], [NaN], [Infinity], [32768], [1e12]])('iterateCount %s is not written', (n) => expect(calcPrAttributes({ iterateCount: n })).toBeUndefined());
  it.each([[-0.0001], [NaN], [Infinity], [-Infinity]])('iterateDelta %s is not written', (n) => expect(calcPrAttributes({ iterateDelta: n })).toBeUndefined());
  it('writes iterateDelta 0 and iterateCount 1', () => expect(calcPrAttributes({ iterateCount: 1, iterateDelta: 0 })).toBe('calcId="171027" iterateCount="1" iterateDelta="0" fullCalcOnLoad="1"'));
  it('asks Excel to recalculate on load unless the settings say not to', () => {
    expect(calcPrAttributes({ calcMode: 'manual' })).toBe('calcId="171027" calcMode="manual" fullCalcOnLoad="1"');
    expect(calcPrAttributes({ calcMode: 'manual', fullCalcOnLoad: true })).toBe('calcId="171027" calcMode="manual" fullCalcOnLoad="1"');
    expect(calcPrAttributes({ calcMode: 'manual', fullCalcOnLoad: false })).toBe('calcId="171027" calcMode="manual" fullCalcOnLoad="0"');
    expect(calcPrAttributes({ fullCalcOnLoad: true })).toBeUndefined();
    expect(calcPrAttributes({ fullCalcOnLoad: false })).toBe('calcId="171027" fullCalcOnLoad="0"');
    // (a value that is not a boolean is not what the file said)
    expect(calcPrAttributes({ calcMode: 'manual', fullCalcOnLoad: 'no' } as never)).toBe('calcId="171027" calcMode="manual" fullCalcOnLoad="1"');
  });
  it('does not read inherited fields or a quote in a value', () => {
    expect(calcPrAttributes(Object.create({ calcMode: 'manual' }))).toBeUndefined();
    expect(calcPrAttributes({ calcMode: 'auto" evil="1' } as never)).toBeUndefined();
  });
});
