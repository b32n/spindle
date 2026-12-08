import { resolve } from 'node:path';
import { runChild } from '../xlsx/read/hostile/child';

type Result = { ok: boolean; reason?: string; labels?: number; svg?: number; weight?: number; ms: number; texts?: string[]; svgHasScript?: boolean };
type Budget = { partBytes: number; parts: number; importItems: number; reimportItems: number; afterImport: { parses: number; bytes: number }; afterReimport: { parses: number; bytes: number }; admitted: number; beyond: number; afterOthers: { parses: number; bytes: number }; limits: { parts: number; bytes: number } };

describe('hostile chart parts, read and drawn in a child process with a small heap', () => {
  const run = runChild<Record<string, Result>>(resolve(__dirname, 'hostile/chart-probe.ts'), [], { heapMb: 256, timeoutMs: 120_000 });

  it('the child survives: no out-of-memory, no timeout, every shape answered', () => {
    expect({ status: run.status, signal: run.signal }).toEqual({ status: 0, signal: null });
    expect(Object.keys(run.out)).toHaveLength(26);
  });

  it('the size caps: 64 series of 500 points and one series of 2,000 points are drawn (thinned by the renderer), 65 series or 2,001 points or a declared count of a billion are not drawn', () => {
    expect(run.out.maxChart).toMatchObject({ ok: true });
    expect(run.out.maxPoints).toMatchObject({ ok: true });
    expect(run.out.seriesOver).toMatchObject({ ok: false, reason: 'too-large' });
    expect(run.out.pointsOver).toMatchObject({ ok: false, reason: 'too-large' });
    expect(run.out.declared).toMatchObject({ ok: false, reason: 'too-large' });
  });

  it('values that are not finite numbers are gaps, a negative pie is drawn by magnitude, an empty cache or pie is not a chart of anything', () => {
    for (const name of ['notNumbers', 'negativePie', 'zeroPie', 'ragged', 'absurdAxis', 'invertedAxis', 'markup', 'formatCode', 'prototype']) expect([name, run.out[name].ok]).toEqual([name, true]);
    expect(run.out.emptyCache).toMatchObject({ ok: false, reason: 'empty' });
  });

  it('a document type with entities, a processing instruction and a part over 2 MiB are refused before they are parsed; a part nested far past the depth cap is not a chart', () => {
    expect(run.out.entities).toMatchObject({ ok: false, reason: 'unsafe' });
    expect(run.out.instruction).toMatchObject({ ok: false, reason: 'unsafe' });
    expect(run.out.partOver).toMatchObject({ ok: false, reason: 'part-size' });
    expect(run.out.deep).toMatchObject({ ok: false, reason: 'malformed' });
  });

  it('what a title with markup says is text on a label, verbatim, and is not in the drawing; the part names no address that is read', () => {
    expect(run.out.markup.texts).toContain('<script>alert(1)</script>');
    expect(run.out.markup.svgHasScript).toBe(false);
    expect(run.out.markup.labels).toBe(8);
  });

  it('the text of a chart is bounded whatever its cache holds: exact label counts (the title, the ticks, every n-th category up to 40, the legend up to 24 entries and "…n more")', () => {
    // 500 categories against one value: 39 names and the 6 ticks; 2,000 categories with no values or all NaN: 40 names and 6 ticks
    expect([run.out.ragged.labels, run.out.categoriesNoValues.labels, run.out.categoriesNullValues.labels]).toEqual([45, 46, 46]);
    expect(run.out.categoriesNoValues.texts?.filter((t) => /^c\d+…?$/.test(t))).toHaveLength(40);
    // a pie of 2,000 slices (with values, and with none): 24 legend entries and the count of the rest; 64 series: the legend names 24 and counts 40
    expect([run.out.pieMany.labels, run.out.pieNoValues.labels]).toEqual([25, 26]);
    expect(run.out.pieMany.texts).toContain('…1976 more');
    expect(run.out.manySeries.labels).toBe(32);
    expect(run.out.manySeries.texts).toContain('…40 more');
    // 30 names of 30,000 characters and a title of 30,000: each is cut (a label is at most a few dozen characters)
    expect(run.out.longNames.labels).toBe(35);
    expect(Math.max(...(run.out.longNames.texts ?? []).map((t) => t.length))).toBeLessThanOrEqual(80);
    // the largest charts the reader draws (64 series of 500 points, one of 2,000 points) have 45 pieces of text, not one for each point
    expect([run.out.maxChart.labels, run.out.maxPoints.labels]).toEqual([45, 45]);
  });

  // (how long a shape takes is not asserted: it is proved only by the child ending within its time limit, and `ms` is what it measured, for a reader of the output)

  it('the drawing of the largest chart is within the SVG byte cap of the sniffer: it has a weight (it is an SVG the allow-list takes)', () => {
    expect(run.out.maxChart.weight).toEqual(expect.any(Number));
    expect(run.out.maxChart.svg).toBeLessThan(256 * 1024);
  });
});

describe('the chart reads of one workbook are budgeted, in a child process with a small heap', () => {
  const run = runChild<Budget>(resolve(__dirname, 'hostile/chart-budget-probe.ts'), [], { heapMb: 256, timeoutMs: 120_000 });

  it('12 distinct chart parts of 1.1 MB: the import parses the 7 that fit 8 MiB (once each, whatever the order), tells every one (7 over the paint budget, 5 beyond the read budget), and neither a second import nor the export and the editor asking by content hash parses anything again', () => {
    expect({ status: run.status, signal: run.signal }).toEqual({ status: 0, signal: null });
    expect(run.out.limits).toEqual({ parts: 64, bytes: 8 * 1024 * 1024 });
    expect([run.out.parts, run.out.admitted, run.out.beyond]).toEqual([12, Math.floor(run.out.limits.bytes / run.out.partBytes), 5]);
    expect(run.out.afterImport.parses).toBe(run.out.admitted);
    expect(run.out.afterImport.bytes).toBeLessThanOrEqual(run.out.limits.bytes);
    expect(run.out.afterReimport).toEqual(run.out.afterImport);
    expect(run.out.afterOthers).toEqual(run.out.afterImport);
    expect([run.out.importItems, run.out.reimportItems]).toEqual([12, 12]);
  });
});
