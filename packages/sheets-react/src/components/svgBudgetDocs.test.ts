import { readFileSync } from 'fs';
import { join } from 'path';
import { MAX_SVG_PAINT_COST } from '@b32nio/spindle-shared';
import { MAX_DRAW_SVG_COST } from './objectImages';

const root = join(__dirname, '../../../..');
const read = (path: string): string => readFileSync(join(root, path), 'utf8');

/** The figures the documentation and the fixture notes quote for the SVG paint budget are the code's, so a change of a constant fails here until they are updated. */
describe('the SVG paint budget as the documentation and the fixture notes quote it', () => {
  const golden = read('fixtures/xlsx/goldens/grid-svg-budget.roundtrip.json');
  const weight = Number(/paint weight (\d+)/.exec(golden)?.[1]);
  const units = Math.round(weight / 4).toLocaleString('en-US');

  it('says the code bound of one picture and of one view, and the paint weight the golden of grid-svg-budget holds', () => {
    expect(MAX_SVG_PAINT_COST).toBe(60);
    expect(MAX_DRAW_SVG_COST).toBe(600);
    expect(weight).toBeGreaterThan(0);
    const doc = read('documentation/import-loss.md');
    expect(doc).toContain(`a picture over ${MAX_SVG_PAINT_COST} units, and a view that would spend more than ${MAX_DRAW_SVG_COST} units in all`);
    expect(doc).toContain(`paint weight ${weight})`);
    expect(read('CHANGELOG.md')).toContain(`(${MAX_SVG_PAINT_COST} units for one picture, ${MAX_DRAW_SVG_COST} for a view)`);
  });

  it('says the same in the catalog, the manifest and the builder of the fixture, and quotes no unit count of a bound that is gone', () => {
    const budget = `over the budget of one picture, ${MAX_SVG_PAINT_COST} units`;
    expect(read('fixtures/xlsx/generators/catalog.py')).toContain(budget);
    expect(read('fixtures/xlsx/manifest.json')).toContain(budget);
    expect(read('fixtures/xlsx/generators/build_objects.py')).toContain(`${units} units of ${MAX_SVG_PAINT_COST}`);
    for (const path of ['documentation/import-loss.md', 'CHANGELOG.md', 'fixtures/xlsx/generators/catalog.py', 'fixtures/xlsx/manifest.json', 'fixtures/xlsx/generators/build_objects.py', 'fixtures/xlsx/README.md', 'fixtures/xlsx/real-app-checks.md']) {
      expect(read(path)).not.toMatch(/\b125 units|\bunits of 125\b|paint weight 2940/);
    }
  });
});
