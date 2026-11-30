import React, { memo, useCallback, useState, useEffect } from 'react';
import { createPortal } from 'react-dom';
import { nextDefaultSheetName } from '@b32nio/spindle-sheets-core';
import { useWorkbook } from '../context/WorkbookContext';
import { focusInitial, focusTab, menuKeyAction, runMenuKey, stepIndex, tabKeyAction } from './menuKeys';
import { anchorOf, hideTab, popupStyle, tabColorStyle, tabMenu, unhideTab, visibleTabs, zoomOptions } from './sheetView';

interface SheetTabsProps {
  onSheetSelect?: (sheetId: string) => void;
  onSheetRename?: (sheetId: string, newName: string) => void;
  onSheetAdd?: () => void;
  onSheetDelete?: (sheetId: string) => void;
  /** Disables add/rename/delete; switching the active sheet still works. */
  readOnly?: boolean;
}

export const SheetTabs = memo(function SheetTabs({
  onSheetSelect,
  onSheetRename,
  onSheetAdd,
  onSheetDelete,
  readOnly = false,
}: SheetTabsProps) {
  const { workbook } = useWorkbook();
  const [editingSheetId, setEditingSheetId] = useState<string | null>(null);
  const [editingName, setEditingName] = useState('');
  const [, forceUpdate] = useState({});
  // the tab context menu: where it is and for which sheet
  const [menu, setMenu] = useState<{ sheetId: string; x: number; y: number } | null>(null);
  // roving tabindex: the tab that has focus is the strip's one tab stop (the active tab until focus moves)
  const [focusedSheetId, setFocusedSheetId] = useState<string | null>(null);
  const strip = React.useRef<HTMLDivElement>(null);
  // the tab to focus once the strip has re-rendered (after a menu action the tabs are not the ones that were there)
  const focusAfterRender = React.useRef<string | null>(null);

  // only the sheets that have a tab (hidden and very hidden ones do not)
  const sheets = visibleTabs(workbook);
  const activeSheetId = workbook.activeSheetId;
  const stopId = sheets.some((sheet) => sheet.id === focusedSheetId) ? focusedSheetId : activeSheetId;

  useEffect(() => {
    if (focusAfterRender.current === null) return;
    focusTab(strip.current, focusAfterRender.current);
    focusAfterRender.current = null;
  });

  // Force re-render when sheets change
  useEffect(() => {
    const handleSheetChange = () => {
      forceUpdate({});
    };
    
    // (hiding, showing and a reload of the document emit workbookChange)
    workbook.on('sheetAdd', handleSheetChange);
    workbook.on('sheetDelete', handleSheetChange);
    workbook.on('workbookChange', handleSheetChange);
    workbook.on('sheetRename', handleSheetChange);

    return () => {
      workbook.off('sheetAdd', handleSheetChange);
      workbook.off('sheetDelete', handleSheetChange);
      workbook.off('workbookChange', handleSheetChange);
      workbook.off('sheetRename', handleSheetChange);
    };
  }, [workbook]);

  const handleSheetClick = useCallback(
    (sheetId: string) => {
      if (sheetId !== activeSheetId) {
        workbook.setActiveSheet(sheetId);
        onSheetSelect?.(sheetId);
      }
    },
    [activeSheetId, workbook, onSheetSelect]
  );

  const handleSheetDoubleClick = useCallback(
    (sheetId: string, currentName: string) => {
      if (readOnly) return;
      setEditingSheetId(sheetId);
      setEditingName(currentName);
    },
    [readOnly]
  );

  const handleRenameSubmit = useCallback(
    (sheetId: string) => {
      if (!readOnly && editingName.trim() && editingName !== workbook.getSheet(sheetId).name) {
        // (a name another sheet has, in any case, is refused: the sheet keeps its name)
        const owner = workbook.getSheetIdByName(editingName.trim());
        if (owner === undefined || owner === sheetId) {
          workbook.renameSheet(sheetId, editingName.trim());
          onSheetRename?.(sheetId, editingName.trim());
        }
      }
      setEditingSheetId(null);
      setEditingName('');
    },
    [editingName, workbook, onSheetRename, readOnly]
  );

  const handleRenameKeyDown = useCallback(
    (e: React.KeyboardEvent, sheetId: string) => {
      if (e.key === 'Enter') {
        handleRenameSubmit(sheetId);
      } else if (e.key === 'Escape') {
        setEditingSheetId(null);
        setEditingName('');
      }
    },
    [handleRenameSubmit]
  );

  // `restoreFocus`: closed from the keyboard, so focus goes back to the tab the menu was opened for (a click outside keeps focus where it went)
  const closeMenu = useCallback((restoreFocus: boolean) => {
    if (restoreFocus && menu !== null) focusAfterRender.current = menu.sheetId;
    setMenu(null);
  }, [menu]);

  const handleTabKeyDown = useCallback(
    (e: React.KeyboardEvent<HTMLDivElement>, sheetId: string) => {
      // (keys typed in the rename box or on the delete button are theirs)
      if (e.target !== e.currentTarget) return;
      const action = tabKeyAction(e.key, e.shiftKey);
      if (action === null) return;
      e.preventDefault();
      if (action === 'activate') return handleSheetClick(sheetId);
      if (action === 'menu') {
        if (!readOnly) setMenu({ sheetId, ...anchorOf(e.currentTarget.getBoundingClientRect()) });
        return;
      }
      const target = sheets[stepIndex(action, sheets.findIndex((sheet) => sheet.id === sheetId), sheets.length)];
      focusTab(strip.current, target.id);
    },
    [sheets, readOnly, handleSheetClick]
  );

  const handleHide = useCallback(
    (sheetId: string) => {
      if (readOnly) return;
      hideTab(workbook, sheetId);
      focusAfterRender.current = workbook.activeSheetId;
      setMenu(null);
      forceUpdate({});
      onSheetSelect?.(workbook.activeSheetId);
    },
    [workbook, readOnly, onSheetSelect]
  );

  const handleUnhide = useCallback(
    (sheetId: string) => {
      if (readOnly) return;
      unhideTab(workbook, sheetId);
      if (menu !== null) focusAfterRender.current = menu.sheetId;
      setMenu(null);
      forceUpdate({});
    },
    [workbook, readOnly, menu]
  );

  const handleAddSheet = useCallback(() => {
    if (readOnly) return;
    const newSheet = workbook.addSheet(nextDefaultSheetName(workbook.getSheetNames()));
    workbook.setActiveSheet(newSheet.id);
    onSheetAdd?.();
  }, [workbook, onSheetAdd, readOnly]);

  const handleDeleteSheet = useCallback(
    (sheetId: string, e: React.MouseEvent) => {
      e.stopPropagation();
      if (readOnly) return;
      if (sheets.length > 1) {
        workbook.deleteSheet(sheetId);
        onSheetDelete?.(sheetId);
      }
    },
    [workbook, sheets.length, onSheetDelete, readOnly]
  );

  return (
    <div
      ref={strip}
      className="sheet-tabs"
      style={{
        display: 'flex',
        alignItems: 'center',
        gap: '4px',
        borderTop: '1px solid rgba(15, 23, 42, 0.06)',
        background: 'rgba(255, 255, 255, 0.55)',
        backdropFilter: 'blur(12px) saturate(180%)',
        WebkitBackdropFilter: 'blur(12px) saturate(180%)',
        overflowX: 'auto',
        overflowY: 'hidden',
        minHeight: '38px',
        height: '38px',
        flexShrink: 0,
        padding: '0 8px',
        position: 'relative',
        zIndex: 10,
        fontFamily: '"Inter", "SF Pro Display", -apple-system, BlinkMacSystemFont, sans-serif',
      }}
    >
      {sheets.map((sheet) => {
        const isActive = sheet.id === activeSheetId;
        const isEditing = editingSheetId === sheet.id;

        return (
          <div
            key={sheet.id}
            className="sheet-tab"
            data-sheet-id={sheet.id}
            data-tab-color={sheet.color}
            tabIndex={sheet.id === stopId ? 0 : -1}
            aria-current={isActive ? 'page' : undefined}
            onFocus={() => setFocusedSheetId(sheet.id)}
            onKeyDown={(e) => handleTabKeyDown(e, sheet.id)}
            style={{
              position: 'relative',
              padding: '6px 30px 6px 14px',
              backgroundColor: isActive ? '#ffffff' : 'transparent',
              cursor: 'pointer',
              userSelect: 'none',
              minWidth: '92px',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              fontSize: '13px',
              fontWeight: isActive ? 600 : 500,
              color: isActive ? '#6366f1' : '#64748b',
              borderRadius: '9px',
              border: isActive ? '1px solid rgba(99, 102, 241, 0.25)' : '1px solid transparent',
              transition: 'all 0.15s ease',
              boxShadow: isActive ? '0 2px 6px rgba(99, 102, 241, 0.16)' : 'none',
              ...tabColorStyle(sheet.color),
            }}
            onContextMenu={(e) => {
              e.preventDefault();
              if (!readOnly) setMenu({ sheetId: sheet.id, x: e.clientX, y: e.clientY });
            }}
            onClick={() => handleSheetClick(sheet.id)}
            onDoubleClick={() => handleSheetDoubleClick(sheet.id, sheet.name)}
            onMouseEnter={(e) => {
              if (!isActive) {
                e.currentTarget.style.backgroundColor = 'rgba(99, 102, 241, 0.08)';
              }
            }}
            onMouseLeave={(e) => {
              if (!isActive) {
                e.currentTarget.style.backgroundColor = 'transparent';
              }
            }}
          >
            {isEditing ? (
              <input
                type="text"
                value={editingName}
                onChange={(e) => setEditingName(e.target.value)}
                onBlur={() => handleRenameSubmit(sheet.id)}
                onKeyDown={(e) => handleRenameKeyDown(e, sheet.id)}
                onClick={(e) => e.stopPropagation()}
                style={{
                  border: '2px solid #6366f1',
                  outline: 'none',
                  padding: '4px 8px',
                  fontSize: '13px',
                  width: '100%',
                  maxWidth: '150px',
                  borderRadius: '7px',
                  backgroundColor: '#ffffff',
                  color: '#1e293b',
                  fontFamily: 'inherit',
                }}
                autoFocus
              />
            ) : (
              <>
                <span style={{ flex: 1, textAlign: 'center', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                  {sheet.name}
                </span>
                {sheets.length > 1 && !readOnly && (
                  <button
                    onClick={(e) => handleDeleteSheet(sheet.id, e)}
                    style={{
                      position: 'absolute',
                      right: '8px',
                      top: '50%',
                      transform: 'translateY(-50%)',
                      border: 'none',
                      background: 'transparent',
                      cursor: 'pointer',
                      fontSize: '15px',
                      color: '#94a3b8',
                      padding: '2px 6px',
                      lineHeight: 1,
                      borderRadius: '50%',
                      width: '18px',
                      height: '18px',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                      transition: 'all 0.15s ease',
                    }}
                    title="Delete sheet"
                    onMouseEnter={(e) => {
                      e.currentTarget.style.backgroundColor = '#ef4444';
                      e.currentTarget.style.color = '#ffffff';
                    }}
                    onMouseLeave={(e) => {
                      e.currentTarget.style.backgroundColor = 'transparent';
                      e.currentTarget.style.color = '#94a3b8';
                    }}
                  >
                    ×
                  </button>
                )}
              </>
            )}
          </div>
        );
      })}
      {menu && createPortal(<TabContextMenu menu={menu} onHide={handleHide} onUnhide={handleUnhide} onClose={closeMenu} />, document.body)}
      <ZoomControl readOnly={readOnly} />
      {!readOnly && <button
        onClick={handleAddSheet}
        style={{
          padding: '0',
          border: 'none',
          backgroundColor: 'transparent',
          cursor: 'pointer',
          fontSize: '20px',
          color: '#64748b',
          lineHeight: 1,
          borderRadius: '8px',
          transition: 'all 0.15s ease',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          minWidth: '30px',
          height: '30px',
          flexShrink: 0,
        }}
        title="Add new sheet"
        onMouseEnter={(e) => {
          e.currentTarget.style.backgroundColor = 'rgba(99, 102, 241, 0.08)';
          e.currentTarget.style.color = '#6366f1';
        }}
        onMouseLeave={(e) => {
          e.currentTarget.style.backgroundColor = 'transparent';
          e.currentTarget.style.color = '#64748b';
        }}
      >
        +
      </button>}
    </div>
  );
});


/** The menu of a sheet tab: Hide, and Unhide with the sheets that are hidden (a very hidden sheet is never listed). */
export function TabContextMenu({
  menu,
  onHide,
  onUnhide,
  onClose,
}: {
  menu: { sheetId: string; x: number; y: number };
  onHide: (sheetId: string) => void;
  onUnhide: (sheetId: string) => void;
  onClose: (restoreFocus: boolean) => void;
}) {
  const { workbook } = useWorkbook();
  const { canHide, hidden } = tabMenu(workbook);
  const ref = React.useRef<HTMLDivElement>(null);

  useDismiss(true, ref, null, onClose);
  useEffect(() => focusInitial(ref.current), []);

  const item = (label: string, onClick: () => void, disabled = false) => (
    <div
      key={label}
      role="menuitem"
      tabIndex={-1}
      aria-disabled={disabled}
      onClick={(e) => {
        e.stopPropagation();
        if (!disabled) onClick();
      }}
      style={{ padding: '6px 14px', fontSize: '12px', cursor: disabled ? 'default' : 'pointer', color: disabled ? '#999' : '#333', userSelect: 'none', whiteSpace: 'nowrap' }}
    >
      {label}
    </div>
  );

  return (
    <div
      ref={ref}
      role="menu"
      aria-label="Sheet tab menu"
      data-testid="sheet-tab-menu"
      tabIndex={-1}
      style={{ ...popupStyle(menu.x, menu.y), minWidth: '150px', outline: 'none' }}
      onClick={(e) => e.stopPropagation()}
      onKeyDown={(e) => onMenuKeyDown(e, ref.current, onClose)}
    >
      {item('Hide', () => onHide(menu.sheetId), !canHide)}
      {hidden.length > 0 && <div role="separator" style={{ height: '1px', backgroundColor: '#e0e0e0', margin: '4px 0' }} />}
      {hidden.map((h) => item(`Unhide ${h.name}`, () => onUnhide(h.id)))}
    </div>
  );
}

/** The zoom of the active sheet (10 to 400 percent): a button at the end of the tab strip that opens a menu of zoom steps (drawn in the page body: the strip clips and filters what is inside it). */
function ZoomControl({ readOnly }: { readOnly: boolean }) {
  const { workbook, updateWorkbook } = useWorkbook();
  const [anchor, setAnchor] = useState<{ x: number; y: number } | null>(null);
  const button = React.useRef<HTMLButtonElement>(null);
  const menu = React.useRef<HTMLDivElement>(null);
  const current = workbook.getSheet().getZoom();
  const close = useCallback((restoreFocus: boolean) => {
    setAnchor(null);
    if (restoreFocus) button.current?.focus();
  }, []);
  const open = anchor !== null;
  useDismiss(open, button, menu, close);
  useEffect(() => (open ? focusInitial(menu.current) : undefined), [open]);
  return (
    <div style={{ marginLeft: 'auto', flexShrink: 0 }}>
      <button
        ref={button}
        type="button"
        aria-label={`Zoom ${current}%`}
        aria-haspopup="menu"
        aria-expanded={anchor !== null}
        data-testid="sheet-zoom"
        disabled={readOnly}
        onClick={(e) => setAnchor(anchor === null ? anchorOf(e.currentTarget.getBoundingClientRect()) : null)}
        onKeyDown={(e) => {
          // (a menu button also opens its menu with the arrow keys)
          if (anchor === null && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
            e.preventDefault();
            setAnchor(anchorOf(e.currentTarget.getBoundingClientRect()));
          }
        }}
        style={{ fontSize: '12px', color: '#64748b', border: '1px solid rgba(15,23,42,0.1)', borderRadius: '6px', background: 'transparent', padding: '2px 8px', cursor: readOnly ? 'default' : 'pointer' }}
      >
        {current}%
      </button>
      {anchor !== null &&
        createPortal(
          <div ref={menu} role="menu" aria-label="Zoom levels" tabIndex={-1} onKeyDown={(e) => onMenuKeyDown(e, menu.current, close)} style={{ ...popupStyle(anchor.x, anchor.y), minWidth: '80px', outline: 'none' }}>
            {zoomOptions(current).map((z) => (
              <div
                key={z}
                role="menuitemradio"
                aria-checked={z === current}
                tabIndex={-1}
                onClick={() => {
                  updateWorkbook((wb) => wb.getSheet().setZoom(z));
                  close(true);
                }}
                style={{ padding: '4px 12px', fontSize: '12px', cursor: 'pointer', fontWeight: z === current ? 600 : 400, userSelect: 'none' }}
              >
                {z}%
              </div>
            ))}
          </div>,
          document.body
        )}
    </div>
  );
}

/** A key in an open menu: arrows, Home, End, Enter and Space act on its items; Tab closes it and goes on (focus is back on the trigger first). */
function onMenuKeyDown(e: React.KeyboardEvent, menu: HTMLElement | null, close: (restoreFocus: boolean) => void): void {
  const result = runMenuKey(e.key, menu, document.activeElement);
  if (result === 'handled') e.preventDefault();
  else if (result === 'leave') close(true);
}

/** Close a popup (`open`) on a press outside `inside` and `alsoInside` (focus stays where the press put it) or on Escape (focus goes back to the trigger). */
function useDismiss(open: boolean, inside: React.RefObject<HTMLElement | null>, alsoInside: React.RefObject<HTMLElement | null> | null, onClose: (restoreFocus: boolean) => void): void {
  // (ref objects keep their identity: a list built in the caller would be new each render and subscribe the listeners again each time)
  useEffect(() => {
    if (!open) return undefined;
    const outside = (e: MouseEvent) => {
      if (!inside.current?.contains(e.target as Node) && !alsoInside?.current?.contains(e.target as Node)) onClose(false);
    };
    const escape = (e: KeyboardEvent) => {
      if (menuKeyAction(e.key) === 'close') onClose(true);
    };
    document.addEventListener('mousedown', outside, true);
    document.addEventListener('keydown', escape, true);
    return () => {
      document.removeEventListener('mousedown', outside, true);
      document.removeEventListener('keydown', escape, true);
    };
  }, [open, inside, alsoInside, onClose]);
}
