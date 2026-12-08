import { spawnSync } from 'node:child_process';
import { resolve } from 'node:path';
import { MAX_DRAW_CHART_BOXES, MAX_DRAW_LABELS } from './objectImages';

// The pieces of text of a chart are DOM nodes: a small file must not be able to make the editor hold hundreds of thousands of them. The overlay of a sheet of 200 hostile charts is rendered to markup in a child process (a small
// heap, a time limit: surviving is the proof) and its nodes are counted: the text of each chart is thinned by the renderer and the view holds at most `MAX_DRAW_LABELS` pieces in all, whatever the cache of a chart says.
type Shape = { objects: number; images: number; labelBoxes: number; labels: number; nodes: number; notDrawn: number; bytes: number };

const run = spawnSync(process.execPath, ['--max-old-space-size=512', '--import', 'tsx', resolve(__dirname, 'hostile/overlay-probe.tsx')], { cwd: resolve(__dirname, '../..'), encoding: 'utf8', timeout: 180_000, maxBuffer: 64 * 1024 * 1024 });
const out = JSON.parse(run.stdout.trim().split('\n').pop() ?? '{}') as Record<string, Shape>;

describe('the overlay of 200 hostile charts, rendered in a child process', () => {
  it('the child survives and answers every shape', () => {
    expect({ status: run.status, signal: run.signal }).toEqual({ status: 0, signal: null });
    expect(Object.keys(out)).toEqual(['categoriesNoValues', 'categoriesNullValues', 'manySeries', 'pieNoValues', 'frozenPanes', 'longNames']);
  });

  it('2,000 categories with an empty or all-null cache (an SVG of a few hundred bytes): the view holds 3,995 pieces of text, 85 charts are drawn and the other 115 are placeholders that name xlsx.charts.overBudget (it was about 400,000 spans)', () => {
    for (const name of ['categoriesNoValues', 'categoriesNullValues']) {
      expect([name, out[name].objects, out[name].images, out[name].labelBoxes, out[name].labels, out[name].notDrawn]).toEqual([name, 200, 85, 85, 3995, 115]);
    }
  });

  it('every shape: the pieces of text of the view are within the budget, the nodes of 200 charts are counted in thousands, and each object is drawn or a placeholder', () => {
    for (const [name, r] of Object.entries(out)) {
      expect([name, r.labels <= MAX_DRAW_LABELS]).toEqual([name, true]);
      expect([name, r.nodes < 6_000]).toEqual([name, true]);
      expect([name, r.images + r.notDrawn]).toEqual([name, r.objects]);
      expect([name, r.bytes < 1_000_000]).toEqual([name, true]);
    }
  });

  it('60 charts that straddle both freeze lines (3 frozen rows, 2 frozen columns), each drawn in four panes: the spans and the pictures of all the panes are within the budget (it was up to four times the 4,000 pieces of text)', () => {
    const r = out.frozenPanes;
    expect([r.labels, r.images, r.labelBoxes, r.notDrawn, r.objects]).toEqual([4000, 80, 80, 160, 240]);
    expect(r.labels).toBeLessThanOrEqual(MAX_DRAW_LABELS);
    expect(r.images).toBeLessThanOrEqual(MAX_DRAW_CHART_BOXES);
  });

  it('64 series and names of 50,000 characters: the legend and the names are cut, not one node for each series or character; a pie of 2,000 slices is past the slices a sheet draws, so each of its charts is a placeholder and has no node of text or picture', () => {
    expect(out.manySeries.labels / out.manySeries.images).toBeLessThanOrEqual(130);
    expect([out.pieNoValues.images, out.pieNoValues.labels, out.pieNoValues.notDrawn]).toEqual([0, 0, out.pieNoValues.objects]);
    expect(out.longNames.labels / out.longNames.images).toBeLessThanOrEqual(130);
    expect(out.longNames.bytes).toBeLessThan(1_000_000);
  });
});
