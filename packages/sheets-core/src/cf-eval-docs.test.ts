import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import * as evaluation from './cf-eval';
import { CF_ICON_SPECS } from './cf-icons';
import { CF_ICON_SET_SIZES } from './conditional-format';

// The figures documentation/sheets/conditional-formatting.md quotes are the code's (as the SVG budget's are in svgBudgetDocs.test.ts): a change of a constant fails here until the document says it too.

const doc = readFileSync(join(__dirname, '../../../documentation/sheets/conditional-formatting.md'), 'utf8');
const BOUNDS = [
  'MAX_CF_SCAN_CELLS',
  'MAX_CF_STATS_RETAINED',
  'MAX_CF_CELLS_PER_RESOLVE',
  'MAX_CF_WORK_PER_FRAME',
  'CF_FORMULA_BASE_COST',
  'CF_RANGE_CELL_COST',
  'CF_OVERSIZED_RANGE_CELLS',
  'CF_UNKNOWN_SIZE',
  'MAX_CF_RUN_OUTPUT',
  'MAX_CF_SLOW_REMEMBERED',
  'CF_SPAN_FACTOR',
  'MAX_CF_FORMULA_COST',
  'CF_SCAN_CELL_COST',
  'CF_SCAN_CHUNK',
  'MAX_CF_FRAME_MS',
  'CF_CLOCK_STRIDE',
  'MAX_CF_CELL_CACHE',
  'CF_DEFAULT_BAR_MIN',
  'CF_DEFAULT_BAR_MAX',
] as const;

describe('the bounds of the evaluation as the document quotes them', () => {
  it.each(BOUNDS)('%s is in the table of bounds with the code’s value', (name) => {
    const value = (evaluation as unknown as Record<string, number>)[name];
    expect(typeof value).toBe('number');
    expect(doc).toContain(`| \`${name}\` | ${value.toLocaleString('en-US')} |`);
  });

  it('names every constant of the table, and no other bound', () => {
    const named = [...doc.matchAll(/^\| `((?:MAX_)?CF_[A-Z_]+)` \|/gm)].map((m) => m[1]);
    expect(named.sort()).toEqual([...BOUNDS].sort());
  });

  it('says the defaults of a data bar are those of sml.xsd (10 and 90)', () => {
    expect(evaluation.CF_DEFAULT_BAR_MIN).toBe(10);
    expect(evaluation.CF_DEFAULT_BAR_MAX).toBe(90);
    expect(doc).toContain('`minLength` 10 and `maxLength` 90');
  });

  it('draws the 17 sets the document says it draws', () => {
    expect(doc).toContain('All 17 sets of ST_IconSetType');
    expect(CF_ICON_SPECS.size).toBe(17);
    expect(CF_ICON_SET_SIZES.size).toBe(17);
  });

  it('does not claim a bound the frame does not have: it names the uninterruptible steps, and says the units are an estimate and not a time', () => {
    expect(doc).toContain('What a frame can overrun by is ONE uninterruptible step');
    expect(doc).toContain('NOT a time');
    expect(doc).toContain('A single call of the engine cannot be interrupted');
    expect(doc).not.toContain('a frame ends within one formula of it');
  });

  it('does not say Excel does anything: every reading is the editor’s and unverified', () => {
    expect(doc).toContain('Nothing here is verified against Excel');
    expect(doc).not.toMatch(/\bExcel (does|draws|shows|treats|uses|applies)\b(?! for negative)/);
  });
});
