import { validateXlsxPackage } from '../../validate-package';
import { exportXlsx } from '../../writer';
import { build, SHAPES } from './shapes';

// The shapes the writer is measured on (`../writer-memory.test.ts`, in child processes) are built here at a thousandth of their size, in this
// process, so the code that makes them is run by jest and what they make is a model the writer takes and the validator accepts.

describe('the shapes of the writer measurements', () => {
  it.each(SHAPES)('%s, at a thousandth of its size, is written as a valid package, the same bytes twice', async (shape) => {
    const input = build(shape, 0.001);
    const bytes = await exportXlsx(input);
    expect(await validateXlsxPackage(bytes)).toEqual([]);
    expect(await exportXlsx(input)).toEqual(bytes);
  });

  it('builds the full size by default (the sheets of the shape that is cheapest to count)', () => {
    expect(build('sheets-20k').sheets).toHaveLength(20_000);
    expect(build('empty').sheets).toEqual([]);
  });
});
