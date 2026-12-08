import type { ChartRenderOptions } from './render';
import type { ChartData } from './types';

// The inputs the markup form of the chart renderer (`renderChartSvg`, the one slides draws) is compared on: its output for each is pinned by `markup.test.ts` to what the renderer wrote before the sheets
// wiring (X11c) added the image form, so that the thinning of text the image form does cannot reach slides. Deterministic: nothing here is random.

export interface MarkupCase {
  name: string;
  data: ChartData;
  options: ChartRenderOptions;
}

const names = (n: number, prefix: string): string[] => Array.from({ length: n }, (_, i) => `${prefix}${i}`);
const series = (count: number, points: number): ChartData['series'] =>
  Array.from({ length: count }, (_, k) => ({ name: `Series ${k}`, values: Array.from({ length: points }, (_, i) => ((i * 7 + k * 3) % 11) - (k % 3 === 0 ? 2 : 0)) }));

/** The kinds, the counts of categories and series that sit at and beyond the caps of the image form (40 category names, 24 legend entries), long and markup-looking names, gaps in the values, and sizes. */
export function markupCorpus(): MarkupCase[] {
  const out: MarkupCase[] = [];
  const add = (name: string, data: Partial<ChartData> & Pick<ChartData, 'kind'>, options: ChartRenderOptions = {}): void => {
    out.push({ name, data: { title: 'Sales', categories: ['Q1', 'Q2', 'Q3'], series: series(2, 3), legend: true, ...data }, options });
  };
  for (const kind of ['column', 'bar', 'line'] as const) {
    for (const n of [1, 3, 39, 40, 41, 60, 200, 2500]) add(`${kind} ${n} categories`, { kind, categories: names(n, 'Category '), series: series(2, n) });
    for (const k of [1, 4, 23, 24, 25, 30, 64]) add(`${kind} ${k} series`, { kind, series: series(k, 5), categories: names(5, 'C') });
    add(`${kind} 60 categories 30 series`, { kind, categories: names(60, 'Cat '), series: series(30, 60) });
    add(`${kind} 200 categories without values`, { kind, categories: names(200, 'x'), series: [{ name: 'S', values: [] }] });
    add(`${kind} gaps and span`, { kind, series: [{ name: 'A', values: [1, null, 3] }], blanksAs: 'span' });
    add(`${kind} gaps and zero`, { kind, series: [{ name: 'A', values: [1, null, 3] }], blanksAs: 'zero' });
    add(`${kind} reversed fixed axis`, { kind, reverseCategories: true, valueMin: -5, valueMax: 20 });
    add(`${kind} no title no legend`, { kind, title: '', legend: false });
    add(`${kind} markup names`, { kind, title: '<script>x</script> & "q"', categories: ['<b>', 'a&b', "it's"], series: [{ name: '</text>', values: [1, 2, 3] }] });
    add(`${kind} long names`, { kind, title: 't'.repeat(300), categories: ['k'.repeat(300), 'é€漢', 'z'], series: [{ name: 's'.repeat(300), values: [1, 2, 3] }] });
    add(`${kind} tiny canvas`, { kind }, { width: 80, height: 80 });
    add(`${kind} large canvas`, { kind, categories: names(60, 'C'), series: series(3, 60) }, { width: 3000, height: 2000 });
  }
  for (const n of [1, 3, 24, 25, 30, 60, 200]) add(`pie ${n} slices`, { kind: 'pie', categories: names(n, 'Slice '), series: series(1, n) });
  add('pie one slice', { kind: 'pie', categories: ['a'], series: [{ name: 'S', values: [5] }] });
  add('pie no data', { kind: 'pie', categories: ['a', 'b'], series: [{ name: 'S', values: [0, 0] }] });
  add('pie negative', { kind: 'pie', categories: ['a', 'b'], series: [{ name: 'S', values: [-3, 4] }] });
  add('empty series', { kind: 'column', categories: [], series: [] });
  return out;
}
