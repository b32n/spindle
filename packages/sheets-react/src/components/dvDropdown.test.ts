import { DV_TYPE_AHEAD_MS, DV_VISIBLE_OPTIONS, cellBox, dropdownKey, dropdownWindow, findByPrefix, wheelStart, DV_WHEEL_OPTIONS, focusGrid, focusNextInDialog, listButtonLabel, listenForOpen, nextInDialog, pageDocument, tabInDialog, openDropdown, opensList, rememberFocus, truncatedNote, type DropdownState } from './dvDropdown';

const OPTIONS = ['Apple', 'apricot', 'Banana', 'Blueberry', 'Cherry', 'date', 'Elderberry'];
const open = (current = '', options: readonly string[] = OPTIONS): DropdownState => openDropdown(options, current);
const press = (state: DropdownState, key: string, now = 1000, extra: object = {}) => dropdownKey(state, { key, ...extra }, now);

describe('opening', () => {
  it('has the option equal to the cell’s value active (without regard to case, trimmed), else the first, else none', () => {
    expect(open('Cherry').active).toBe(4);
    expect(open(' DATE ').active).toBe(5);
    expect(open('nope').active).toBe(0);
    expect(open('').active).toBe(0);
    expect(open('', []).active).toBe(-1);
    expect(open('x', []).active).toBe(-1);
  });
});

describe('the window of options', () => {
  it.each([
    [20, 0, 8, 0, 0, 8],
    [20, 7, 8, 0, 0, 8],
    [20, 8, 8, 0, 1, 9],
    [20, 19, 8, 0, 12, 20],
    [20, 3, 8, 10, 3, 11],
    [20, 15, 8, 4, 8, 16],
    [3, 2, 8, 0, 0, 3],
    [0, -1, 8, 0, 0, 0],
    [20, -1, 8, 5, 5, 13],
    [20, 99, 8, 5, 5, 13],
    [20, 5, 0, 0, 5, 6],
  ])('%i options, active %i, size %i, from %i: [%i, %i)', (total, active, size, from, start, end) => {
    expect(dropdownWindow(total, active, size, from)).toEqual({ start, end });
  });

  it('shows DV_VISIBLE_OPTIONS by default', () => {
    expect(dropdownWindow(100, 0)).toEqual({ start: 0, end: DV_VISIBLE_OPTIONS });
  });
});

describe('finding by prefix', () => {
  it('finds the first option from a place that starts with the text, without regard to case, wrapping round', () => {
    expect(findByPrefix(OPTIONS, 'b', 0)).toBe(2);
    expect(findByPrefix(OPTIONS, 'B', 3)).toBe(3);
    expect(findByPrefix(OPTIONS, 'b', 4)).toBe(2);
    expect(findByPrefix(OPTIONS, 'ap', 0)).toBe(0);
    expect(findByPrefix(OPTIONS, 'apr', 0)).toBe(1);
    expect(findByPrefix(OPTIONS, 'z', 0)).toBe(-1);
    expect(findByPrefix([], 'a', 0)).toBe(-1);
    expect(findByPrefix(['  Padded'], 'pad', 0)).toBe(0);
  });
});

describe('the keys of the list', () => {
  it('moves with the arrows, Home, End and the page keys, and stops at the ends', () => {
    let s = open();
    s = press(s, 'ArrowDown').state;
    expect(s.active).toBe(1);
    s = press(s, 'End').state;
    expect(s.active).toBe(6);
    expect(press(s, 'ArrowDown').state.active).toBe(6);
    s = press(s, 'ArrowUp').state;
    expect(s.active).toBe(5);
    s = press(s, 'Home').state;
    expect(s.active).toBe(0);
    expect(press(s, 'ArrowUp').state.active).toBe(0);
    expect(press(s, 'PageDown').state.active).toBe(6);
    expect(press(press(s, 'End').state, 'PageUp').state.active).toBe(0);
    for (const key of ['ArrowDown', 'ArrowUp', 'Home', 'End', 'PageDown', 'PageUp']) expect(press(s, key)).toMatchObject({ handled: true, action: { type: 'none' } });
  });

  it('has no active option in an empty list, and Enter closes it', () => {
    const empty = open('', []);
    for (const key of ['ArrowDown', 'ArrowUp', 'Home', 'PageDown', 'PageUp']) expect(press(empty, key).state.active).toBe(-1);
    expect(press(empty, 'End').state.active).toBe(-1);
    expect(press(empty, 'Enter').action).toEqual({ type: 'close' });
  });

  it('chooses the active option on Enter, closes on Escape (handled) and on Tab (not handled, so the focus moves on)', () => {
    const s = press(open(), 'ArrowDown').state;
    expect(press(s, 'Enter')).toMatchObject({ handled: true, action: { type: 'choose', index: 1 } });
    expect(press(s, 'Escape')).toMatchObject({ handled: true, action: { type: 'close' } });
    expect(press(s, 'Tab')).toMatchObject({ handled: false, action: { type: 'close' } });
  });

  it('finds an option by typing: a letter goes to the next that starts with it, more letters narrow it, a pause starts again', () => {
    let s = open();
    s = press(s, 'b', 1000).state;
    expect(s.active).toBe(2);
    s = press(s, 'b', 1100).state;
    expect(s.active).toBe(3);
    s = press(s, 'l', 1200).state;
    expect(s.typed).toBe('bbl');
    s = press(open(), 'b', 1000).state;
    s = press(s, 'l', 1100).state;
    expect(s.active).toBe(3);
    expect(s.typed).toBe('bl');
    s = press(s, 'a', 1200 + DV_TYPE_AHEAD_MS).state;
    expect(s.typed).toBe('a');
    expect(OPTIONS[s.active]).toBe('Apple');
    expect(OPTIONS[press(open(), 'c', 1000).state.active]).toBe('Cherry');
    // (nothing starts with it: the active option stays)
    const stay = press(open('Banana'), 'q', 1000).state;
    expect(stay.active).toBe(2);
  });

  it('takes a space as part of the text once there is some, and leaves a key with a shortcut, and keys that are not characters, to the host', () => {
    const typed = press(open('', ['a b', 'ab', 'a c']), 'a', 1000).state;
    const s = press(typed, ' ', 1100);
    expect(s.handled).toBe(true);
    expect(s.state.typed).toBe('a ');
    expect(press(open(), ' ', 1000).handled).toBe(false);
    expect(press(open(), 'a', 1000, { ctrlKey: true }).handled).toBe(false);
    expect(press(open(), 'a', 1000, { altKey: true }).handled).toBe(false);
    expect(press(open(), 'a', 1000, { metaKey: true }).handled).toBe(false);
    expect(press(open(), 'F5').handled).toBe(false);
    expect(press(open(), 'Shift').handled).toBe(false);
  });

  it('never mutates the state it is given', () => {
    const s = open();
    const copy = JSON.stringify(s);
    for (const key of ['ArrowDown', 'End', 'b', 'Enter', 'Escape']) press(s, key);
    expect(JSON.stringify(s)).toBe(copy);
  });
});

describe('opening the list from the grid', () => {
  it.each([
    [{ key: 'ArrowDown', altKey: true }, true],
    [{ key: 'ArrowDown' }, false],
    [{ key: 'ArrowUp', altKey: true }, false],
    [{ key: 'ArrowDown', altKey: true, ctrlKey: true }, false],
    [{ key: 'ArrowDown', altKey: true, metaKey: true }, false],
    [{ key: 'ArrowDown', altKey: true, shiftKey: true }, false],
  ])('%j opens it: %s', (event, yes) => {
    expect(opensList(event)).toBe(yes);
  });

  it('has a name for its button and a note for a list that is cut, as text', () => {
    expect(listButtonLabel('B7')).toBe('Show the list of values for B7');
    expect(truncatedNote(1000, 5230, false)).toBe('Showing the first 1,000 of 5,230 values; type the value to enter one that is not shown.');
    expect(truncatedNote(1000, 32768, true)).toContain('of more than 32,768 values');
  });
});

describe('where a cell is', () => {
  const sheet = { getColWidth: (c: number) => (c === 2 ? 0 : 100), getRowHeight: (r: number) => (r === 3 ? 0 : 20) };
  const view = { scrollTop: 0, scrollLeft: 0, headerWidth: 50, headerHeight: 24, width: 600, height: 300 };

  it('is past the headers after the lines before it, less the scroll', () => {
    expect(cellBox(sheet, { row: 0, col: 0 }, view)).toEqual({ x: 50, y: 24, w: 100, h: 20 });
    expect(cellBox(sheet, { row: 2, col: 1 }, view)).toEqual({ x: 150, y: 64, w: 100, h: 20 });
    expect(cellBox(sheet, { row: 2, col: 1 }, { ...view, scrollTop: 10, scrollLeft: 30 })).toEqual({ x: 120, y: 54, w: 100, h: 20 });
  });

  it('is nowhere when its line is hidden, it is scrolled out above or to the left of the cells, or it is past the box', () => {
    expect(cellBox(sheet, { row: 0, col: 2 }, view)).toBeUndefined();
    expect(cellBox(sheet, { row: 3, col: 0 }, view)).toBeUndefined();
    expect(cellBox(sheet, { row: 5, col: 0 }, { ...view, scrollTop: 200 })).toBeUndefined();
    expect(cellBox(sheet, { row: 0, col: 1 }, { ...view, scrollLeft: 400 })).toBeUndefined();
    expect(cellBox(sheet, { row: 0, col: 9 }, view)).toBeUndefined();
    expect(cellBox(sheet, { row: 40, col: 0 }, view)).toBeUndefined();
    expect(cellBox({ getColWidth: () => NaN, getRowHeight: () => 20 }, { row: 0, col: 0 }, view)).toBeUndefined();
  });

  it('counts a hidden row or column as none: the cell after it is where it would be without it, and the cell of a hidden line is nowhere', () => {
    const sized = { getColWidth: () => 100, getRowHeight: () => 20, isColHidden: (c: number) => c === 1 };
    expect(cellBox(sized, { row: 3, col: 2 }, view, new Set([1, 2]))).toEqual({ x: 150, y: 44, w: 100, h: 20 });
    expect(cellBox(sized, { row: 1, col: 0 }, view, new Set([1]))).toBeUndefined();
    expect(cellBox(sized, { row: 0, col: 1 }, view)).toBeUndefined();
    expect(cellBox({ getColWidth: () => 100, getRowHeight: () => 20 }, { row: 0, col: 1 }, view)).toEqual({ x: 150, y: 24, w: 100, h: 20 });
  });
});

describe('the grid’s box', () => {
  it('gives the focus back to the canvas without scrolling, and does nothing for a box that has none', () => {
    const focus = jest.fn();
    focusGrid({ querySelector: () => ({ focus }) });
    expect(focus).toHaveBeenCalledWith({ preventScroll: true });
    expect(() => focusGrid({ querySelector: () => null })).not.toThrow();
    expect(() => focusGrid(null)).not.toThrow();
    expect(() => focusGrid(undefined)).not.toThrow();
  });

  it('listens for Alt and the down arrow on the canvas only while the cell has a list, opens on that key from the canvas and on no other, and stops when told', () => {
    let listener: ((e: never) => void) | undefined;
    const box = { addEventListener: jest.fn((_t: string, l: (e: never) => void) => void (listener = l)), removeEventListener: jest.fn() };
    const open = jest.fn();
    expect(listenForOpen(null, true, open)).toBeUndefined();
    expect(listenForOpen(box, false, open)).toBeUndefined();
    expect(box.addEventListener).not.toHaveBeenCalled();
    const stop = listenForOpen(box, true, open) as () => void;
    expect(box.addEventListener).toHaveBeenCalledWith('keydown', listener);
    const press = (target: { tagName?: string } | null, key: string, altKey = true) => {
      const preventDefault = jest.fn();
      const stopPropagation = jest.fn();
      (listener as (e: unknown) => void)({ target, key, altKey, preventDefault, stopPropagation });
      // (what it takes from the grid it takes whole: the key does not go on)
      expect(stopPropagation.mock.calls.length).toBe(preventDefault.mock.calls.length);
      return preventDefault;
    };
    expect(press({ tagName: 'CANVAS' }, 'ArrowDown')).toHaveBeenCalled();
    expect(open).toHaveBeenCalledTimes(1);
    expect(press({ tagName: 'INPUT' }, 'ArrowDown')).not.toHaveBeenCalled();
    expect(press(null, 'ArrowDown')).not.toHaveBeenCalled();
    expect(press({}, 'ArrowDown')).not.toHaveBeenCalled();
    expect(press({ tagName: 'CANVAS' }, 'ArrowDown', false)).not.toHaveBeenCalled();
    expect(press({ tagName: 'CANVAS' }, 'ArrowUp')).not.toHaveBeenCalled();
    expect(open).toHaveBeenCalledTimes(1);
    stop();
    expect(box.removeEventListener).toHaveBeenCalledWith('keydown', listener);
  });
});

describe('the focus of a dialog', () => {
  it('is given back to what had it when the dialog closes, and to nothing when nothing did', () => {
    const focus = jest.fn();
    rememberFocus({ activeElement: { focus } })();
    expect(focus).toHaveBeenCalledWith({ preventScroll: true });
    expect(() => rememberFocus({ activeElement: null })()).not.toThrow();
    expect(() => rememberFocus(undefined)()).not.toThrow();
  });

  it('goes round the buttons on Tab and back on Shift and Tab, starts at the first from outside them, and is nowhere with none', () => {
    const b = ['a', 'b', 'c'];
    expect(nextInDialog(b, 'a', false)).toBe('b');
    expect(nextInDialog(b, 'c', false)).toBe('a');
    expect(nextInDialog(b, 'a', true)).toBe('c');
    expect(nextInDialog(b, 'b', true)).toBe('a');
    expect(nextInDialog(b, 'outside', false)).toBe('a');
    expect(nextInDialog(b, null, true)).toBe('a');
    expect(nextInDialog([], 'a', false)).toBeUndefined();
  });
});

describe('the buttons of a dialog and the document of the page', () => {
  it('moves the focus to the next button, and says whether it did', () => {
    const buttons = [{ focus: jest.fn() }, { focus: jest.fn() }, { focus: jest.fn() }];
    const root = { querySelectorAll: () => buttons };
    expect(focusNextInDialog(root, buttons[0], false)).toBe(true);
    expect(buttons[1].focus).toHaveBeenCalled();
    expect(focusNextInDialog(root, buttons[0], true)).toBe(true);
    expect(buttons[2].focus).toHaveBeenCalled();
    expect(focusNextInDialog({ querySelectorAll: () => [] }, null, false)).toBe(false);
    expect(focusNextInDialog(null, null, false)).toBe(false);
    expect(focusNextInDialog(undefined, null, false)).toBe(false);
  });

  it('stops the browser’s own move on Tab only when the focus was moved, and goes back on Shift and Tab', () => {
    const buttons = [{ focus: jest.fn() }, { focus: jest.fn() }];
    const root = { querySelectorAll: () => buttons };
    const forward = { preventDefault: jest.fn() };
    tabInDialog(forward, root, buttons[0]);
    expect(forward.preventDefault).toHaveBeenCalled();
    expect(buttons[1].focus).toHaveBeenCalled();
    const back = { shiftKey: true, preventDefault: jest.fn() };
    tabInDialog(back, root, buttons[0]);
    expect(back.preventDefault).toHaveBeenCalled();
    const none = { preventDefault: jest.fn() };
    tabInDialog(none, null, null);
    expect(none.preventDefault).not.toHaveBeenCalled();
  });

  it('is the document of the page the host has, or nothing under node', () => {
    const doc = { activeElement: null };
    expect(pageDocument({ document: doc })).toBe(doc);
    expect(pageDocument({})).toBeUndefined();
    expect(pageDocument()).toBeUndefined();
  });
});

describe('the wheel moves the window', () => {
  it.each([
    [100, 0, 1, DV_WHEEL_OPTIONS],
    [100, 10, -1, 10 - DV_WHEEL_OPTIONS],
    [100, 0, -1, 0],
    [100, 91, 1, 92],
    [100, 92, 1, 92],
    [100, 5, 0, 5],
    [5, 0, 1, 0],
    [0, 0, 1, 0],
    [100, 3.9, 100, 6],
  ])('over %d options from %d with a delta of %d the window starts at %d', (total, start, delta, expected) => {
    expect(wheelStart(total, start, delta)).toBe(expected);
  });

  it('reaches the last option of a thousand in a bounded number of turns', () => {
    let start = 0;
    let turns = 0;
    while (start < 1000 - DV_VISIBLE_OPTIONS) {
      start = wheelStart(1000, start, 120);
      turns++;
    }
    expect(dropdownWindow(1000, -1, DV_VISIBLE_OPTIONS, start).end).toBe(1000);
    expect(turns).toBeLessThan(400);
  });
});
