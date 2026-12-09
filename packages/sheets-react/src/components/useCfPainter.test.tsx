import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import type { CfRule, SheetImpl } from '@b32nio/spindle-sheets-core';
import { reset, settle } from './miniReact';

// The hook run with the mini renderer (no DOM under node): a stand-in component calls it, and what it returned is kept for the test.

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { useCfPainter } from './useCfPainter';

type Result = ReturnType<typeof useCfPainter>;

function setup() {
  const wb = new WorkbookImpl('b', 'B');
  const sheet = wb.getSheet() as SheetImpl;
  wb.setCellValue(undefined, 0, 0, 1);
  const rule = {
    id: 'r00001',
    kind: 'duplicateValues',
    priority: 1,
    ranges: [{ startRowId: sheet.ensureRowId(0), startColId: sheet.ensureColId(0), endRowId: sheet.ensureRowId(2), endColId: sheet.ensureColId(0) }],
    format: { bold: true },
  } as CfRule;
  let out!: Result;
  let renders = 0;
  const Comp = (): unknown => {
    renders++;
    out = useCfPainter(wb, wb.getSheet() as SheetImpl);
    return null;
  };
  const render = () => settle({ type: Comp, props: {} });
  render();
  return { wb, sheet, rule, render, result: () => out, renders: () => renders };
}

afterEach(() => reset());

describe('useCfPainter', () => {
  it('gives no painter for a sheet without rules, and one once rules are set (the component renders again on the workbook’s change), with the painter’s version', () => {
    const t = setup();
    expect(t.result()).toEqual({ painter: undefined, version: undefined });
    const before = t.renders();
    t.wb.setConditionalFormats(t.sheet.id, [t.rule]);
    t.render();
    expect(t.renders()).toBeGreaterThan(before);
    expect(t.result().painter).toBeDefined();
    expect(t.result().version?.startsWith(`${t.result().painter?.version}|`)).toBe(true);
    t.wb.setConditionalFormats(t.sheet.id, undefined);
    t.render();
    expect(t.result()).toEqual({ painter: undefined, version: undefined });
  });

  it('does not render again for the events of the workbook and its sheets while the sheet has no rules', () => {
    const t = setup();
    const before = t.renders();
    t.wb.addSheet('Other');
    t.wb.setCellValue(undefined, 3, 3, 'x');
    t.wb.addDefinedName({ name: 'Name1', refersTo: 'Sheet1!$A$1' });
    t.render();
    expect(t.renders()).toBe(before + 1);
    expect(t.result()).toEqual({ painter: undefined, version: undefined });
  });

  it('keeps the same painter across renders, and renders again when a sheet changes as a whole; the version changes when the rules do', () => {
    const t = setup();
    t.wb.setConditionalFormats(t.sheet.id, [t.rule]);
    t.render();
    const first = t.result();
    t.render();
    expect(t.result().painter).toBe(first.painter);
    const before = t.renders();
    t.wb.addSheet('Other');
    t.render();
    expect(t.renders()).toBeGreaterThan(before);
    expect(t.result().painter).toBe(first.painter);
    t.wb.setConditionalFormats(t.sheet.id, [{ ...t.rule, priority: 2 }]);
    t.render();
    expect(t.result().version).not.toBe(first.version);
  });

  it('renders again, with another version, when the painter had no room for a frame and asked to be painted again', () => {
    const t = setup();
    t.wb.setConditionalFormats(t.sheet.id, [t.rule]);
    t.render();
    const first = t.result();
    const before = t.renders();
    first.painter?.begin();
    for (let c = 0; c < 31; c++) for (let r = 0; r < 1000; r++) first.painter?.resolve(r, c);
    t.render();
    expect(t.renders()).toBeGreaterThan(before);
    expect(t.result().painter).toBe(first.painter);
    expect(t.result().version).not.toBe(first.version);
  });

  it('stops listening to the workbook when the component is gone', () => {
    const t = setup();
    reset();
    const before = t.renders();
    t.wb.setConditionalFormats(t.sheet.id, [t.rule]);
    expect(t.renders()).toBe(before);
  });
});
