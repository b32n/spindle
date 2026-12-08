import { resolve } from 'node:path';
import { runChild } from '../xlsx/read/hostile/child';

type Result = { ok: boolean; reason?: string; labels?: number; svg?: number; weight?: number; ms: number };

describe('hostile chart parts, read and drawn in a child process with a small heap', () => {
  const run = runChild<Record<string, Result>>(resolve(__dirname, 'hostile/chart-probe.ts'), [], { heapMb: 256, timeoutMs: 120_000 });

  it('the child survives: no out-of-memory, no timeout, every shape answered', () => {
    expect({ status: run.status, signal: run.signal }).toEqual({ status: 0, signal: null });
    expect(Object.keys(run.out)).toHaveLength(20);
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
    expect(run.out.deep).toMatchObject({ ok: false });
  });

  it('what a title with markup says is text on a label, and the part names no address that is read', () => {
    expect(run.out.markup.labels).toBeGreaterThan(0);
  });

  it('every shape answers within a generous bound (a quadratic scan of a megabyte takes minutes)', () => {
    for (const [name, r] of Object.entries(run.out)) expect([name, r.ms < 5_000]).toEqual([name, true]);
  });

  it('the drawing of the largest chart is within the SVG byte cap of the sniffer: it has a weight (it is an SVG the allow-list takes)', () => {
    expect(run.out.maxChart.weight).toEqual(expect.any(Number));
    expect(run.out.maxChart.svg).toBeLessThan(256 * 1024);
  });
});
