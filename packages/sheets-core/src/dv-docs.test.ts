import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import * as model from './data-validation';
import * as checker from './dv-check';

// The figures documentation/sheets/data-validation.md quotes are the code's (as the conditional formats' are in cf-eval-docs.test.ts): a change of a constant fails here until the document says it too.

const doc = readFileSync(join(__dirname, '../../../documentation/sheets/data-validation.md'), 'utf8');
const BOUNDS = [
  'MAX_DV_FORMULA_COST',
  'MAX_DV_WORK_PER_OP',
  'MAX_DV_PROBES_PER_OP',
  'MAX_DV_LIST_ITEMS',
  'MAX_DV_DROPDOWN_OPTIONS',
  'MAX_DV_OPTION_CHARS',
  'MAX_DV_RULES_PER_SHEET',
  'MAX_DV_RANGES_SHEET',
  'MAX_DV_RANGES_PER_RULE',
  'MAX_DV_RULES_ROOM',
  'MAX_DV_FORMULA_CHARS',
  'MAX_DV_INLINE_CHARS',
  'MAX_DV_INLINE_ITEMS',
  'MAX_DV_TITLE',
  'MAX_DV_MESSAGE',
] as const;
const values = { ...model, ...checker } as unknown as Record<string, number>;

describe('the bounds as the document quotes them', () => {
  it.each(BOUNDS)('%s is in the table of bounds with the code’s value', (name) => {
    expect(typeof values[name]).toBe('number');
    expect(doc).toContain(`| \`${name}\` | ${values[name].toLocaleString('en-US')} |`);
  });

  it('names every constant of the table, and no other bound', () => {
    const named = [...doc.matchAll(/^\| `(MAX_DV_[A-Z_]+)` \|/gm)].map((m) => m[1]);
    expect(named.sort()).toEqual([...BOUNDS].sort());
  });

  it('does not say Excel does anything: every reading is the editor’s and unverified', () => {
    expect(doc).toContain('Nothing here is verified against Excel');
    expect(doc).not.toMatch(/\bExcel (does|draws|shows|treats|uses|applies)\b/);
  });

  it('says the reader reads formulas up to 8,192 characters and the model keeps 2,048', () => {
    expect(model.MAX_DV_FORMULA_CHARS).toBe(2048);
    expect(doc).toContain('the reader reads 8,192');
  });
});
