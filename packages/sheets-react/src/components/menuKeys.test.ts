import { ENABLED_ITEMS, focusInitial, focusTab, menuKeyAction, runMenuKey, stepIndex, tabKeyAction, type FocusItem } from './menuKeys';

/** A menu item that records focus and click. */
function item(log: string[], name: string): FocusItem {
  return { focus: () => log.push(`focus ${name}`), click: () => log.push(`click ${name}`) };
}
/** A menu whose selector queries answer from a table (the checked item for the checked query, the enabled ones for the other). */
function menu(items: FocusItem[], checked: FocusItem[] = [], log: string[] = []) {
  return {
    log,
    focus: () => log.push('focus menu'),
    querySelectorAll: (selector: string) => (selector === ENABLED_ITEMS ? items : checked),
  };
}

describe('menuKeyAction', () => {
  it.each([
    ['ArrowDown', 'next'], ['ArrowUp', 'prev'], ['Home', 'first'], ['End', 'last'], ['Enter', 'activate'], [' ', 'activate'], ['Escape', 'close'], ['Tab', 'leave'],
  ])('%s is %s', (key, action) => expect(menuKeyAction(key)).toBe(action));
  it.each(['a', 'ArrowLeft', 'ArrowRight', 'F10', 'ContextMenu', '', 'enter', 'Spacebar'])('%j is nothing', (key) => expect(menuKeyAction(key)).toBeNull());
});

describe('tabKeyAction', () => {
  it.each([
    ['ArrowRight', false, 'next'], ['ArrowLeft', false, 'prev'], ['Home', false, 'first'], ['End', false, 'last'], ['Enter', false, 'activate'], [' ', false, 'activate'],
    ['ContextMenu', false, 'menu'], ['F10', true, 'menu'], ['ContextMenu', true, 'menu'], ['ArrowRight', true, 'next'],
  ])('%j (shift %s) is %s', (key, shift, action) => expect(tabKeyAction(key, shift)).toBe(action));
  it.each([['F10', false], ['ArrowDown', false], ['Escape', false], ['a', true], ['Tab', false]])('%j (shift %s) is nothing', (key, shift) => expect(tabKeyAction(key, shift)).toBeNull());
});

describe('stepIndex', () => {
  it('moves and wraps at both ends', () => {
    expect(stepIndex('next', 0, 3)).toBe(1);
    expect(stepIndex('next', 2, 3)).toBe(0);
    expect(stepIndex('prev', 1, 3)).toBe(0);
    expect(stepIndex('prev', 0, 3)).toBe(2);
    expect(stepIndex('first', 2, 3)).toBe(0);
    expect(stepIndex('last', 0, 3)).toBe(2);
  });
  it('starts from the first (next) or the last (prev) when nothing has focus yet', () => {
    expect(stepIndex('next', -1, 3)).toBe(0);
    expect(stepIndex('prev', -1, 3)).toBe(2);
  });
  it('is -1 for an empty list and stays on a single item', () => {
    for (const a of ['next', 'prev', 'first', 'last'] as const) {
      expect(stepIndex(a, 0, 0)).toBe(-1);
      expect(stepIndex(a, -1, -2)).toBe(-1);
      expect(stepIndex(a, 0, 1)).toBe(0);
    }
  });
  it('always lands inside the list (property over sizes, positions and moves)', () => {
    for (let count = 1; count <= 6; count++) {
      for (let index = -1; index < count; index++) {
        for (const a of ['next', 'prev', 'first', 'last'] as const) {
          const at = stepIndex(a, index, count);
          expect(at).toBeGreaterThanOrEqual(0);
          expect(at).toBeLessThan(count);
        }
      }
    }
  });
});

describe('focusInitial', () => {
  it('focuses the checked item, else the first enabled one, else the menu itself', () => {
    const log: string[] = [];
    const a = item(log, 'a');
    const b = item(log, 'b');
    focusInitial(menu([a, b], [b], log));
    focusInitial(menu([a, b], [], log));
    focusInitial(menu([], [], log));
    expect(log).toEqual(['focus b', 'focus a', 'focus menu']);
  });
  it('does nothing without a menu', () => {
    expect(() => focusInitial(null)).not.toThrow();
  });
});

describe('runMenuKey', () => {
  const setup = () => {
    const log: string[] = [];
    const [a, b, c] = ['a', 'b', 'c'].map((n) => item(log, n));
    return { log, a, b, c, m: menu([a, b, c], [], log) };
  };
  it('moves focus with the arrow keys, Home and End (wrapping), and says it handled the key', () => {
    const { log, a, b, c, m } = setup();
    expect(runMenuKey('ArrowDown', m, a)).toBe('handled');
    expect(runMenuKey('ArrowDown', m, c)).toBe('handled');
    expect(runMenuKey('ArrowUp', m, a)).toBe('handled');
    expect(runMenuKey('ArrowUp', m, b)).toBe('handled');
    expect(runMenuKey('Home', m, c)).toBe('handled');
    expect(runMenuKey('End', m, a)).toBe('handled');
    expect(log).toEqual(['focus b', 'focus a', 'focus c', 'focus a', 'focus a', 'focus c']);
  });
  it('starts from the first or last item when focus is on the menu itself', () => {
    const { log, m } = setup();
    runMenuKey('ArrowDown', m, m);
    runMenuKey('ArrowUp', m, null);
    expect(log).toEqual(['focus a', 'focus c']);
  });
  it('Enter and Space choose the focused item only', () => {
    const { log, b, m } = setup();
    expect(runMenuKey('Enter', m, b)).toBe('handled');
    expect(runMenuKey(' ', m, b)).toBe('handled');
    expect(runMenuKey('Enter', m, m)).toBe('handled'); // focus is on the menu: nothing to choose, but the key is not left to the page
    expect(log).toEqual(['click b', 'click b']);
  });
  it('Tab leaves the menu; Escape and other keys are not its business; an empty or missing menu does nothing', () => {
    const { log, a, m } = setup();
    expect(runMenuKey('Tab', m, a)).toBe('leave');
    expect(runMenuKey('Tab', null, a)).toBe('leave');
    expect(runMenuKey('Escape', m, a)).toBeNull();
    expect(runMenuKey('x', m, a)).toBeNull();
    expect(runMenuKey('ArrowDown', null, a)).toBeNull();
    expect(runMenuKey('ArrowDown', menu([]), null)).toBe('handled');
    expect(runMenuKey('Enter', menu([]), null)).toBe('handled');
    expect(log).toEqual([]);
  });
});

describe('focusTab', () => {
  const tab = (log: string[], id: string) => ({ focus: () => log.push(`focus ${id}`), getAttribute: (n: string) => (n === 'data-sheet-id' ? id : null) });
  it('focuses the tab of the sheet, else the first tab, and copes with no strip or no tabs', () => {
    const log: string[] = [];
    const strip = { querySelectorAll: () => [tab(log, 'a'), tab(log, 'b')] };
    focusTab(strip, 'b');
    focusTab(strip, 'gone');
    focusTab(null, 'a');
    focusTab({ querySelectorAll: () => [] }, 'a');
    expect(log).toEqual(['focus b', 'focus a']);
  });
});
