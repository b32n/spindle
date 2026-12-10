// The list dropdown of a cell with a data validation list (S18), as data: which options are shown, which is active, what a key does. No DOM here: `DataValidationOverlay.tsx` turns it into elements. Pure so it is tested as
// tables. The keys are the ones of an ARIA listbox (arrows, Home and End, Enter to choose, Escape to close) with type-ahead; the dropdown shows a window of the options (`DV_VISIBLE_OPTIONS`), however many there are.

/** How many options the popup shows at a time (the others are a scroll of the window away). */
export const DV_VISIBLE_OPTIONS = 8;
/** How long a pause (milliseconds) ends the text of a type-ahead. */
export const DV_TYPE_AHEAD_MS = 800;

export interface DropdownState {
  /** The options, as text. */
  options: readonly string[];
  /** Index of the active option (the one Enter chooses). -1: none. */
  active: number;
  /** What was typed to find an option, and when the last key was (milliseconds). */
  typed: string;
  typedAt: number;
}

export type DropdownAction = { type: 'choose'; index: number } | { type: 'close' } | { type: 'none' };

/** The state of a dropdown opened on a cell whose value is `current`: the option equal to it (without regard to case) is active, else the first one. */
export function openDropdown(options: readonly string[], current: string): DropdownState {
  const at = current === '' ? -1 : options.findIndex((o) => o.trim().toLowerCase() === current.trim().toLowerCase());
  return { options, active: at >= 0 ? at : options.length > 0 ? 0 : -1, typed: '', typedAt: 0 };
}

/** The window of `size` options that holds `active` (the first one that makes it visible, from `from`): `[start, end)`. */
export function dropdownWindow(total: number, active: number, size: number = DV_VISIBLE_OPTIONS, from = 0): { start: number; end: number } {
  const n = Math.max(0, Math.floor(total));
  const len = Math.min(n, Math.max(1, Math.floor(size)));
  let start = Math.min(Math.max(0, Math.floor(from)), n - len);
  if (active >= 0 && active < n) {
    if (active < start) start = active;
    else if (active >= start + len) start = active - len + 1;
  }
  start = Math.max(0, Math.min(start, n - len));
  return { start, end: start + len };
}

/** How many options a notch of the mouse wheel moves the window. */
export const DV_WHEEL_OPTIONS = 3;

/** The start of the window after a turn of the wheel (`deltaY` positive: down) from `start`, kept inside the list: a window of `size` options of `total`. */
export function wheelStart(total: number, start: number, deltaY: number, size: number = DV_VISIBLE_OPTIONS): number {
  const last = Math.max(0, Math.floor(total) - Math.max(1, Math.floor(size)));
  const step = deltaY > 0 ? DV_WHEEL_OPTIONS : deltaY < 0 ? -DV_WHEEL_OPTIONS : 0;
  return Math.min(last, Math.max(0, Math.floor(start) + step));
}

/** The index of the first option from `from` (wrapping) whose text starts with `prefix` without regard to case, or -1. */
export function findByPrefix(options: readonly string[], prefix: string, from: number): number {
  const p = prefix.toLowerCase();
  const n = options.length;
  for (let k = 0; k < n; k++) {
    const i = (from + k) % n;
    if (options[i].trim().toLowerCase().startsWith(p)) return i;
  }
  return -1;
}

/** What a key does to the dropdown: the next state, and what the host does (choose an option, close, nothing). `now` is the time of the key. A key it does not use is `none` and the same state. */
export function dropdownKey(state: DropdownState, event: { key: string; altKey?: boolean; ctrlKey?: boolean; metaKey?: boolean }, now: number): { state: DropdownState; action: DropdownAction; handled: boolean } {
  const n = state.options.length;
  const at = (active: number): { state: DropdownState; action: DropdownAction; handled: boolean } => ({ state: { ...state, active, typed: '', typedAt: now }, action: { type: 'none' }, handled: true });
  switch (event.key) {
    case 'ArrowDown':
      return at(n === 0 ? -1 : Math.min(n - 1, state.active + 1));
    case 'ArrowUp':
      return at(n === 0 ? -1 : Math.max(0, state.active - 1));
    case 'Home':
      return at(n === 0 ? -1 : 0);
    case 'End':
      return at(n - 1);
    case 'PageDown':
      return at(n === 0 ? -1 : Math.min(n - 1, state.active + DV_VISIBLE_OPTIONS));
    case 'PageUp':
      return at(n === 0 ? -1 : Math.max(0, state.active - DV_VISIBLE_OPTIONS));
    case 'Enter':
      return { state, action: state.active >= 0 ? { type: 'choose', index: state.active } : { type: 'close' }, handled: true };
    case 'Escape':
    case 'Tab':
      return { state, action: { type: 'close' }, handled: event.key === 'Escape' };
    default:
  }
  // (type-ahead: one printable character, not with a shortcut key; a space is part of the text once there is some)
  if (event.key.length === 1 && !event.altKey && !event.ctrlKey && !event.metaKey && (event.key !== ' ' || state.typed !== '')) {
    const typed = now - state.typedAt > DV_TYPE_AHEAD_MS ? event.key : state.typed + event.key;
    // (the same letter again goes to the next option that starts with it)
    const same = typed.length > 1 && [...typed].every((c) => c === typed[0]);
    const found = findByPrefix(state.options, same ? typed[0] : typed, same || typed.length === 1 ? state.active + 1 : Math.max(0, state.active));
    return { state: { ...state, active: found >= 0 ? found : state.active, typed, typedAt: now }, action: { type: 'none' }, handled: true };
  }
  return { state, action: { type: 'none' }, handled: false };
}

/** Whether a key on the grid opens the list of the active cell (Alt and the down arrow, as in Excel; UNVERIFIED there). */
export const opensList = (event: { key: string; altKey?: boolean; ctrlKey?: boolean; metaKey?: boolean; shiftKey?: boolean }): boolean => event.key === 'ArrowDown' && event.altKey === true && !event.ctrlKey && !event.metaKey && !event.shiftKey;

/** The accessible name of the button that opens the list of a cell. */
export const listButtonLabel = (cellName: string): string => `Show the list of values for ${cellName}`;

/** The text of the note under a list that has more items than it shows (as text, never markup). */
export const truncatedNote = (shown: number, total: number, over: boolean): string => `Showing the first ${shown.toLocaleString('en-US')} of ${over ? 'more than ' : ''}${total.toLocaleString('en-US')} values; type the value to enter one that is not shown.`;

/** What the overlay needs of a sheet to place a cell. */
export interface CellSizes {
  getRowHeight(row: number): number;
  getColWidth(col: number): number;
  isColHidden?(col: number): boolean;
}

/**
 * Where a cell is in the overlay's box (the canvas's), as the canvas draws it: the widths and heights of the lines before it (a hidden line has none: `hiddenRows` is the rows the grid hides, the sheet's own and those a
 * filter hides), less the scroll, past the headers. `undefined` when the cell is not shown (a hidden line, or wholly scrolled out of the area the cells are in, or past the box).
 */
export function cellBox(
  sheet: CellSizes,
  cell: { row: number; col: number },
  view: { scrollTop: number; scrollLeft: number; headerWidth: number; headerHeight: number; width: number; height: number },
  hiddenRows: ReadonlySet<number> = new Set()
): { x: number; y: number; w: number; h: number } | undefined {
  const width = (c: number): number => (sheet.isColHidden?.(c) === true ? 0 : sheet.getColWidth(c));
  const height = (r: number): number => (hiddenRows.has(r) ? 0 : sheet.getRowHeight(r));
  let x = view.headerWidth - view.scrollLeft;
  for (let c = 0; c < cell.col; c++) x += width(c);
  let y = view.headerHeight - view.scrollTop;
  for (let r = 0; r < cell.row; r++) y += height(r);
  const [w, h] = [width(cell.col), height(cell.row)];
  if (!(w > 0) || !(h > 0)) return undefined;
  if (x + w <= view.headerWidth || y + h <= view.headerHeight || x >= view.width || y >= view.height) return undefined;
  return { x, y, w, h };
}

/** What the overlay needs of the box it is in (the grid's): to listen for a key on it, and to find the grid's canvas. */
export interface GridBox {
  addEventListener(type: 'keydown', listener: (e: never) => void): void;
  removeEventListener(type: 'keydown', listener: (e: never) => void): void;
  querySelector(selector: 'canvas'): { focus(options?: { preventScroll?: boolean }): void } | null;
}

/** Give the focus back to the grid's canvas (a list that closes does: moving with the keyboard goes on from the cell). */
export function focusGrid(box: Pick<GridBox, 'querySelector'> | null | undefined): void {
  box?.querySelector('canvas')?.focus({ preventScroll: true });
}

/**
 * Open the list on Alt and the down arrow pressed on the grid's canvas (the key bubbles from it to its box, and goes no further: the grid does not move): listens on `box` while `can` says the active cell has a list to open; returns what stops the listening, or
 * `undefined` when there is nothing to listen for.
 */
export function listenForOpen(box: Pick<GridBox, 'addEventListener' | 'removeEventListener'> | null | undefined, can: boolean, open: () => void): (() => void) | undefined {
  if (!box || !can) return undefined;
  const onKey = (e: { target: { tagName?: string } | null; key: string; altKey?: boolean; ctrlKey?: boolean; metaKey?: boolean; shiftKey?: boolean; preventDefault(): void; stopPropagation(): void }): void => {
    if (e.target?.tagName === 'CANVAS' && opensList(e)) {
      // (the grid's own key handler is above this box in the page: it would move the selection down, and the list would close with it)
      e.preventDefault();
      e.stopPropagation();
      open();
    }
  };
  box.addEventListener('keydown', onKey as (e: never) => void);
  return () => box.removeEventListener('keydown', onKey as (e: never) => void);
}

/** Something that can have the focus. */
export interface Focusable {
  focus(options?: { preventScroll?: boolean }): void;
}

/** Remember what has the focus in `doc` now, and give back what puts it there again (a dialog that closes does): nothing to do for a page that has no document or nothing focused. */
export function rememberFocus(doc: { activeElement: Focusable | null } | undefined): () => void {
  const before = doc?.activeElement ?? null;
  return () => before?.focus({ preventScroll: true });
}

/** The button the focus goes to on Tab (or Shift and Tab) in a modal dialog of `nodes`: the next one round, the one before round for `back`; the first when the focus is on none of them; `undefined` when there are none. */
export function nextInDialog<T>(nodes: readonly T[], active: unknown, back: boolean): T | undefined {
  if (nodes.length === 0) return undefined;
  const at = nodes.indexOf(active as T);
  return nodes[at < 0 ? 0 : (at + (back ? nodes.length - 1 : 1)) % nodes.length];
}

/** Move the focus to the next button of a modal dialog (the one before for `back`); `false` when the dialog has none, and nothing was done. `active` is what has the focus now. */
export function focusNextInDialog(root: { querySelectorAll(selector: 'button'): ArrayLike<Focusable> } | null | undefined, active: unknown, back: boolean): boolean {
  const go = nextInDialog(Array.from(root?.querySelectorAll('button') ?? []), active, back);
  if (go === undefined) return false;
  go.focus();
  return true;
}

/** Tab (or Shift and Tab) in a modal dialog: the focus goes to the next button round, and the browser's own move is stopped when it did. */
export function tabInDialog(e: { shiftKey?: boolean; preventDefault(): void }, root: Parameters<typeof focusNextInDialog>[0], active: unknown): void {
  if (focusNextInDialog(root, active, e.shiftKey === true)) e.preventDefault();
}

/** The document of a page, or nothing for a host that has none (a test under node): what the dialog reads the focus from. */
export const pageDocument = (host: { document?: { activeElement: unknown } } = globalThis as { document?: { activeElement: unknown } }): { activeElement: Focusable | null } | undefined =>
  host.document as { activeElement: Focusable | null } | undefined;
