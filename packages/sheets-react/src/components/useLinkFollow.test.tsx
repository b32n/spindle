import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import type { CellPosition } from '@b32nio/spindle-sheets-core';
import { reset, settle } from './miniReact';

// The hook run with the mini renderer (no DOM under node): the hook is called from a stand-in component, its result is kept for the test.

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});
const opened: string[] = [];
jest.mock('./linkActions', () => {
  const actual = jest.requireActual('./linkActions');
  return { ...actual, openExternalLink: (url: string) => (opened.push(url), true) };
});

import { useLinkFollow } from './useLinkFollow';

type Result = ReturnType<typeof useLinkFollow>;

function setup() {
  const wb = new WorkbookImpl('b', 'B');
  const s1 = wb.activeSheetId;
  const s2 = wb.addSheet('Other').id;
  const navigated: CellPosition[] = [];
  const navigateRef = { current: ((c: CellPosition) => void navigated.push(c)) as ((c: CellPosition) => void) | null };
  const state = { active: { row: 0, col: 0 } as CellPosition | null, refreshes: 0 };
  let out!: Result;
  const Comp = (): unknown => {
    out = useLinkFollow(wb, state.active, navigateRef, () => void state.refreshes++);
    return null;
  };
  const render = () => settle({ type: Comp, props: {} });
  render();
  return { wb, s1, s2, navigated, navigateRef, state, render, result: () => out };
}

const keyEvent = (over: Record<string, unknown> = {}) => {
  const e = { key: 'Enter', altKey: true, ctrlKey: false, metaKey: false, shiftKey: false, prevented: 0, preventDefault() { e.prevented++; }, ...over };
  return e;
};
const clickEvent = (over: Record<string, unknown> = {}) => ({ button: 0, ctrlKey: true, metaKey: false, shiftKey: false, altKey: false, target: { tagName: 'CANVAS' }, ...over });

beforeEach(() => {
  opened.length = 0;
});
afterEach(() => reset());

describe('useLinkFollow', () => {
  it('link is the link of the active cell, undefined for none or a hostile one', () => {
    const t = setup();
    expect(t.result().link).toBeUndefined();
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: 'https://a.com' });
    t.render();
    expect(t.result().link).toBe('https://a.com');
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: 'javascript:alert(1)' as never });
    t.render();
    expect(t.result().link).toBeUndefined();
    t.state.active = null;
    t.render();
    expect(t.result().link).toBeUndefined();
  });

  it('follow opens an external link and says nothing', () => {
    const t = setup();
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: { url: 'https://a.com', tooltip: 'tip' } });
    t.render();
    t.result().follow();
    t.render();
    expect(opened).toEqual(['https://a.com']);
    expect(t.result().message).toBe('');
  });

  it('follow of an internal link on this sheet navigates to its cell, without switching sheets', () => {
    const t = setup();
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: { location: 'C5' } });
    t.render();
    t.result().follow();
    t.render();
    expect(t.navigated).toEqual([{ row: 4, col: 2 }]);
    expect(t.wb.activeSheetId).toBe(t.s1);
    expect(t.state.refreshes).toBe(0);
  });

  it('follow of an internal link on another sheet switches the sheet, refreshes, and navigates on the next effect run', () => {
    const t = setup();
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: { location: 'Other!B3' } });
    t.render();
    t.result().follow();
    expect(t.wb.activeSheetId).toBe(t.s2);
    expect(t.state.refreshes).toBe(1);
    expect(t.navigated).toEqual([]);
    t.render();
    expect(t.navigated).toEqual([{ row: 2, col: 1 }]);
    t.render();
    expect(t.navigated).toHaveLength(1);
  });

  it('a pending jump waits for the navigate function of the grid and is taken on the first effect run after it arrives', () => {
    const t = setup();
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: { location: 'Other!B3' } });
    t.render();
    const nav = t.navigateRef.current;
    t.navigateRef.current = null;
    t.result().follow();
    t.render();
    expect(t.navigated).toEqual([]);
    t.navigateRef.current = nav;
    t.render();
    expect(t.navigated).toEqual([{ row: 2, col: 1 }]);
    // (and once: later renders do not jump again)
    t.render();
    expect(t.navigated).toHaveLength(1);
  });

  it('a message is shown only for the place it was said on', () => {
    const t = setup();
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: { location: 'Nowhere!A1' } });
    t.render();
    t.result().follow();
    t.render();
    expect(t.result().message).toMatch(/not in this workbook/);
    t.state.active = { row: 1, col: 0 };
    t.render();
    expect(t.result().message).toBe('');
    t.state.active = { row: 0, col: 0 };
    t.render();
    expect(t.result().message).toMatch(/not in this workbook/);
  });

  it('follow on a cell with no link says so', () => {
    const t = setup();
    t.result().follow();
    t.render();
    expect(t.result().message).toBe('There is no link in this cell.');
  });

  it('the functions are stable across renders and read the latest active cell', () => {
    const t = setup();
    const first = t.result();
    t.wb.setCell(undefined, 3, 3, { value: 'x', hyperlink: 'https://b.com' });
    t.state.active = { row: 3, col: 3 };
    t.render();
    const second = t.result();
    expect(second.follow).toBe(first.follow);
    expect(second.followFromKey).toBe(first.followFromKey);
    expect(second.followFromClick).toBe(first.followFromClick);
    first.follow();
    expect(opened).toEqual(['https://b.com']);
  });

  it('followFromKey follows on Alt+Enter over a link and prevents the default, otherwise does nothing', () => {
    const t = setup();
    const none = keyEvent();
    expect(t.result().followFromKey(none as never)).toBe(false);
    expect(none.prevented).toBe(0);
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: 'https://a.com' });
    t.render();
    const plain = keyEvent({ altKey: false });
    expect(t.result().followFromKey(plain as never)).toBe(false);
    expect(opened).toEqual([]);
    const e = keyEvent();
    expect(t.result().followFromKey(e as never)).toBe(true);
    expect(e.prevented).toBe(1);
    expect(opened).toEqual(['https://a.com']);
  });

  it('followFromClick follows on ctrl-click of the canvas over a link only', () => {
    const t = setup();
    t.result().followFromClick(clickEvent() as never);
    expect(opened).toEqual([]);
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: 'https://a.com' });
    t.render();
    t.result().followFromClick(clickEvent({ ctrlKey: false }) as never);
    t.result().followFromClick(clickEvent({ target: { tagName: 'DIV' } }) as never);
    expect(opened).toEqual([]);
    t.result().followFromClick(clickEvent() as never);
    t.result().followFromClick(clickEvent({ ctrlKey: false, metaKey: true }) as never);
    expect(opened).toEqual(['https://a.com', 'https://a.com']);
  });

  it('with no active cell there is no link to follow (and nothing is asked of a grid that is not there)', () => {
    const t = setup();
    t.state.active = null;
    t.render();
    t.result().follow();
    t.render();
    expect(t.result().message).toBe('There is no link in this cell.');
    expect(t.result().followFromKey(keyEvent() as never)).toBe(false);
    t.result().followFromClick(clickEvent() as never);
    expect(opened).toEqual([]);
  });

  it('an internal link on this sheet does nothing when the grid has not handed over its navigate function', () => {
    const t = setup();
    t.wb.setCell(undefined, 0, 0, { value: 'x', hyperlink: { location: 'C5' } });
    t.render();
    t.navigateRef.current = null;
    t.result().follow();
    t.render();
    expect(t.navigated).toEqual([]);
    expect(t.result().message).toBe('');
  });
});
