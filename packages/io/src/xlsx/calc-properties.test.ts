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
      'calcId="171027" calcMode="autoNoTable" refMode="A1" iterate="0" fullCalcOnLoad="1" calcOnSave="1" fullPrecision="1" concurrentCalc="0" forceFullCalc="1" iterateCount="32767" iterateDelta="1e-7"'
    );
  });

  it.each([[0], [-1], [1.5], [NaN], [Infinity], [32768], [1e12]])('iterateCount %s is not written', (n) => expect(calcPrAttributes({ iterateCount: n })).toBeUndefined());
  it.each([[-0.0001], [NaN], [Infinity], [-Infinity]])('iterateDelta %s is not written', (n) => expect(calcPrAttributes({ iterateDelta: n })).toBeUndefined());
  it('writes iterateDelta 0 and iterateCount 1', () => expect(calcPrAttributes({ iterateCount: 1, iterateDelta: 0 })).toBe('calcId="171027" iterateCount="1" iterateDelta="0"'));
  it('writes fullCalcOnLoad as the settings have it, true as 1 and false as 0, whatever else the workbook holds', () => {
    expect(calcPrAttributes({ fullCalcOnLoad: true })).toBe('calcId="171027" fullCalcOnLoad="1"');
    expect(calcPrAttributes({ fullCalcOnLoad: false })).toBe('calcId="171027" fullCalcOnLoad="0"');
    expect(calcPrAttributes({ fullCalcOnLoad: false }, true)).toBe('calcId="171027" fullCalcOnLoad="0"');
    expect(calcPrAttributes({ fullCalcOnLoad: true }, true)).toBe('calcId="171027" fullCalcOnLoad="1"');
    // (an explicit value is written even in manual mode: it is what the file said)
    expect(calcPrAttributes({ calcMode: 'manual', fullCalcOnLoad: true })).toBe('calcId="171027" calcMode="manual" fullCalcOnLoad="1"');
    expect(calcPrAttributes({ calcMode: 'manual', fullCalcOnLoad: false }, true)).toBe('calcId="171027" calcMode="manual" fullCalcOnLoad="0"');
  });
  it('when the settings say nothing, asks for a calculation on load only for a workbook with formulas the engine could not compute, and never in manual mode', () => {
    // no settings or other settings, a plain workbook: nothing is written (as before)
    expect(calcPrAttributes(undefined)).toBeUndefined();
    expect(calcPrAttributes(undefined, false)).toBeUndefined();
    expect(calcPrAttributes({ iterate: true })).toBe('calcId="171027" iterate="1"');
    // cached-only formulas: asked for, with or without other settings, in automatic modes
    expect(calcPrAttributes(undefined, true)).toBe('calcId="171027" fullCalcOnLoad="1"');
    expect(calcPrAttributes({ iterate: true }, true)).toBe('calcId="171027" iterate="1" fullCalcOnLoad="1"');
    expect(calcPrAttributes({ calcMode: 'autoNoTable' }, true)).toBe('calcId="171027" calcMode="autoNoTable" fullCalcOnLoad="1"');
    // manual mode is never overridden
    expect(calcPrAttributes({ calcMode: 'manual' }, true)).toBe('calcId="171027" calcMode="manual"');
    expect(calcPrAttributes({ calcMode: 'manual' }, false)).toBe('calcId="171027" calcMode="manual"');
    // (a value that is not a boolean is not what the file said)
    expect(calcPrAttributes({ fullCalcOnLoad: 'no' } as never, true)).toBe('calcId="171027" fullCalcOnLoad="1"');
    expect(calcPrAttributes({ calcMode: 'manual', fullCalcOnLoad: 'no' } as never, true)).toBe('calcId="171027" calcMode="manual"');
  });
  it('does not read inherited fields or a quote in a value', () => {
    expect(calcPrAttributes(Object.create({ calcMode: 'manual' }))).toBeUndefined();
    expect(calcPrAttributes({ calcMode: 'auto" evil="1' } as never)).toBeUndefined();
  });
});
