import React, { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { columnIndexToLabel, type SheetImpl, type WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { gridHiddenRows } from './sheetView';
import { DV_VISIBLE_OPTIONS, cellBox, dropdownKey, dropdownWindow, focusGrid, listButtonLabel, listenForOpen, openDropdown, truncatedNote, wheelStart, type DropdownState, type GridBox } from './dvDropdown';

// The list dropdown and the input prompt of the active cell (S18): DOM over the canvas, like the remote selections and the objects. What is shown is `dvDropdown.ts` (as data) and the checker of the workbook; this only turns it
// into elements. Every text is a text node (an option is the file's, a message is the file's: never markup). The list is an ARIA listbox that has the focus while it is open (arrows, Home, End, Enter, Escape, type-ahead),
// opened by its button (a click) or by Alt and the down arrow on the grid, and it gives the focus back to the grid when it closes, so moving with the keyboard is what it was. It shows `DV_VISIBLE_OPTIONS` options at a time (the wheel of the mouse moves the window, a key brings the active option into it),
// and says when the list has more than the checker holds for a dropdown.

export interface DataValidationOverlayProps {
  workbook: WorkbookImpl;
  sheet: SheetImpl;
  activeCell: { row: number; col: number } | null;
  /** The cell editor is open on the active cell: no button then (the prompt stays). */
  editing: boolean;
  readOnly?: boolean;
  /** A value chosen from the list: the host writes it as it writes a typed entry. */
  onPick: (cell: { row: number; col: number }, text: string) => void;
  scrollTop: number;
  scrollLeft: number;
  headerWidth: number;
  headerHeight: number;
  width: number;
  height: number;
  /** The time of a key, for type-ahead (default `Date.now`). */
  now?: () => number;
}

const BUTTON = 18;
const ROW = 22;

export function DataValidationOverlay(props: DataValidationOverlayProps): React.ReactElement | null {
  const { workbook, sheet, activeCell, editing, readOnly, onPick, now = Date.now } = props;
  const [, setTick] = useState(0);
  // (the list belongs to the cell it was opened on: when the active cell is another, it is closed)
  const [opened, setOpened] = useState<{ key: string; state: DropdownState | undefined; top?: number } | undefined>(undefined);
  const root = useRef<HTMLDivElement>(null);
  const box = useRef<HTMLDivElement>(null);

  // the rules, the cells they read or the sheet changed: ask again (and a list that is open on a cell that is no longer the active one is closed)
  useEffect(() => {
    const bump = (): void => setTick((n) => n + 1);
    const offs = [workbook.on('workbookChange', bump), workbook.on('sheetChange', bump)];
    return () => offs.forEach((off) => off());
  }, [workbook]);
  const cellKey = activeCell === null ? '' : `${sheet.id}|${activeCell.row}|${activeCell.col}`;
  const list = opened?.key === cellKey ? opened.state : undefined;
  const setList = useCallback((state: DropdownState | undefined): void => setOpened({ key: cellKey, state }), [cellKey]);

  const checker = activeCell === null ? undefined : workbook.getDvChecker(sheet.id);
  // (what is asked for each frame is cheap: the rule of the cell and its prompt. The items of a list are read when the list is opened, and for the note of an open one)
  const rule = activeCell === null ? undefined : checker?.ruleAt(activeCell.row, activeCell.col);
  const hasList = rule?.type === 'list' && rule.hideDropDown !== true;
  const prompt = activeCell === null ? undefined : checker?.prompt(activeCell.row, activeCell.col);
  const place = activeCell === null || (prompt === undefined && !hasList) ? undefined : cellBox(sheet, activeCell, props, gridHiddenRows(sheet, workbook));
  const offered = list === undefined || activeCell === null ? undefined : checker?.options(activeCell.row, activeCell.col);
  const name = activeCell === null ? '' : `${columnIndexToLabel(activeCell.col)}${activeCell.row + 1}`;
  const canOpen = readOnly !== true && hasList && place !== undefined;

  const toGrid = useCallback((): void => focusGrid(root.current?.parentElement), []);

  // (`open` is offered only while the active cell has a list to open, and the list only while it is open: `cell` and `list` are there when they are used)
  const cell = activeCell as { row: number; col: number };
  const open = useCallback((): void => {
    const at = activeCell as { row: number; col: number };
    // (a list that is an error, or is empty, has nothing to open)
    const items = workbook.getDvChecker(sheet.id).options(at.row, at.col);
    if (items === undefined || items.options.length === 0) return;
    const current = workbook.getCell(sheet.id, at.row, at.col)?.value;
    setList(openDropdown(items.options, current === null || current === undefined ? '' : String(current)));
  }, [activeCell, workbook, sheet, setList]);

  const close = useCallback((): void => {
    setList(undefined);
    toGrid();
  }, [toGrid, setList]);

  // Alt and the down arrow on the grid opens the list of the active cell
  useEffect(() => listenForOpen(root.current?.parentElement as GridBox | null | undefined, canOpen, open), [canOpen, open]);

  // the list has the focus while it is open
  const isOpen = list !== undefined;
  useLayoutEffect(() => {
    if (isOpen) box.current?.focus({ preventScroll: true });
  }, [isOpen]);

  const choose = (index: number): void => {
    onPick(cell, (list as DropdownState).options[index]);
    close();
  };

  const onListKey = (e: React.KeyboardEvent): void => {
    const next = dropdownKey(list as DropdownState, e, now());
    if (!next.handled && next.action.type === 'none') return;
    if (next.handled) {
      e.preventDefault();
      e.stopPropagation();
    }
    if (next.action.type === 'choose') choose(next.action.index);
    else if (next.action.type === 'close') close();
    else setList(next.state);
  };

  if (activeCell === null || place === undefined || (prompt === undefined && !canOpen)) return <div ref={root} data-testid="dv-overlay" style={{ display: 'none' }} />;
  const view = { position: 'absolute' as const, left: props.headerWidth, top: props.headerHeight, width: Math.max(0, props.width - props.headerWidth), height: Math.max(0, props.height - props.headerHeight), overflow: 'hidden' as const, pointerEvents: 'none' as const, zIndex: 6 };
  const local = { x: place.x - props.headerWidth, y: place.y - props.headerHeight };
  // (the window follows the active option; a turn of the wheel moves it off, and the next key brings it back)
  const top = opened?.key === cellKey ? opened.top : undefined;
  const win = list === undefined ? undefined : top === undefined ? dropdownWindow(list.options.length, list.active) : dropdownWindow(list.options.length, -1, DV_VISIBLE_OPTIONS, top);
  const onWheel = (e: React.WheelEvent): void => {
    const shown = win as { start: number };
    setOpened({ key: cellKey, state: list, top: wheelStart((list as DropdownState).options.length, shown.start, e.deltaY) });
  };
  const idOf = (i: number): string => `dv-option-${i}`;
  return (
    <div ref={root} data-testid="dv-overlay" style={view}>
      {prompt !== undefined && list === undefined && (
        <div
          role="status"
          data-testid="dv-prompt"
          style={{ position: 'absolute', left: local.x, top: local.y + place.h + 2, maxWidth: 260, padding: '4px 8px', background: '#ffffe1', border: '1px solid #8a8a6a', font: '12px sans-serif', color: '#222', whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}
        >
          {prompt.title !== undefined && <div style={{ fontWeight: 600 }}>{prompt.title}</div>}
          {prompt.message !== undefined && <div>{prompt.message}</div>}
        </div>
      )}
      {canOpen && !editing && (
        <button
          type="button"
          tabIndex={-1}
          data-testid="dv-list-button"
          aria-label={listButtonLabel(name)}
          aria-haspopup="listbox"
          aria-expanded={list !== undefined}
          aria-controls="dv-listbox"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => (list === undefined ? open() : close())}
          style={{ position: 'absolute', left: local.x + place.w - BUTTON - 1, top: local.y + Math.max(0, Math.floor((place.h - BUTTON) / 2)), width: BUTTON, height: BUTTON, padding: 0, pointerEvents: 'auto', border: '1px solid #999', background: '#f3f3f3', cursor: 'pointer', font: '10px sans-serif', lineHeight: '14px' }}
        >
          <span aria-hidden="true">▾</span>
        </button>
      )}
      {list !== undefined && win !== undefined && (
        <div
          ref={box}
          id="dv-listbox"
          role="listbox"
          tabIndex={-1}
          data-testid="dv-listbox"
          aria-label={`Values for ${name}`}
          aria-activedescendant={list.active >= win.start && list.active < win.end ? idOf(list.active) : undefined}
          onKeyDown={onListKey}
          onWheel={onWheel}
          onBlur={(e) => {
            if (!e.currentTarget.contains(e.relatedTarget as Node | null)) setList(undefined);
          }}
          style={{ position: 'absolute', left: local.x, top: local.y + place.h, minWidth: place.w, maxWidth: 320, pointerEvents: 'auto', background: '#fff', border: '1px solid #888', boxShadow: '0 2px 6px rgba(0,0,0,.25)', font: '13px sans-serif', color: '#111', outline: 'none', overscrollBehavior: 'contain' }}
        >
          {list.options.slice(win.start, win.end).map((option, k) => {
            const i = win.start + k;
            return (
              <div
                key={i}
                id={idOf(i)}
                role="option"
                aria-selected={i === list.active}
                aria-setsize={list.options.length}
                aria-posinset={i + 1}
                data-testid="dv-option"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => choose(i)}
                style={{ height: ROW, lineHeight: `${ROW}px`, padding: '0 8px', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', cursor: 'pointer', background: i === list.active ? '#cfe3ff' : undefined }}
              >
                {option}
              </div>
            );
          })}
          {offered !== undefined && offered.truncated && (
            <div role="note" data-testid="dv-truncated" style={{ padding: '4px 8px', font: '11px sans-serif', color: '#555', maxWidth: 300, whiteSpace: 'normal' }}>
              {truncatedNote(offered.options.length, offered.total, offered.over)}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
