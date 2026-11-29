import React, { memo, useCallback, useState, useEffect } from 'react';
import { createPortal } from 'react-dom';
import { useWorkbook } from '../context/WorkbookContext';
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

  // only the sheets that have a tab (hidden and very hidden ones do not)
  const sheets = visibleTabs(workbook);
  const activeSheetId = workbook.activeSheetId;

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
        workbook.renameSheet(sheetId, editingName.trim());
        onSheetRename?.(sheetId, editingName.trim());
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

  const closeMenu = useCallback(() => setMenu(null), []);

  const handleHide = useCallback(
    (sheetId: string) => {
      if (readOnly) return;
      hideTab(workbook, sheetId);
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
      setMenu(null);
      forceUpdate({});
    },
    [workbook, readOnly]
  );

  const handleAddSheet = useCallback(() => {
    if (readOnly) return;
    const newSheet = workbook.addSheet(`Sheet${sheets.length + 1}`);
    workbook.setActiveSheet(newSheet.id);
    onSheetAdd?.();
  }, [workbook, sheets.length, onSheetAdd, readOnly]);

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
  onClose: () => void;
}) {
  const { workbook } = useWorkbook();
  const { canHide, hidden } = tabMenu(workbook);
  const ref = React.useRef<HTMLDivElement>(null);

  useDismiss(true, [ref], onClose);

  const item = (label: string, onClick: () => void, disabled = false) => (
    <div
      key={label}
      role="menuitem"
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
      style={{ ...popupStyle(menu.x, menu.y), minWidth: '150px' }}
      onClick={(e) => e.stopPropagation()}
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
  const close = useCallback(() => setAnchor(null), []);
  useDismiss(anchor !== null, [button, menu], close);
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
        style={{ fontSize: '12px', color: '#64748b', border: '1px solid rgba(15,23,42,0.1)', borderRadius: '6px', background: 'transparent', padding: '2px 8px', cursor: readOnly ? 'default' : 'pointer' }}
      >
        {current}%
      </button>
      {anchor !== null &&
        createPortal(
          <div ref={menu} role="menu" aria-label="Zoom levels" style={{ ...popupStyle(anchor.x, anchor.y), minWidth: '80px' }}>
            {zoomOptions(current).map((z) => (
              <div
                key={z}
                role="menuitemradio"
                aria-checked={z === current}
                onClick={() => {
                  updateWorkbook((wb) => wb.getSheet().setZoom(z));
                  setAnchor(null);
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

/** Close a popup (`open`) on a press outside all of `refs` or on Escape. */
function useDismiss(open: boolean, refs: Array<React.RefObject<HTMLElement | null>>, onClose: () => void): void {
  useEffect(() => {
    if (!open) return undefined;
    const outside = (e: MouseEvent) => {
      if (!refs.some((r) => r.current?.contains(e.target as Node))) onClose();
    };
    const escape = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    document.addEventListener('mousedown', outside, true);
    document.addEventListener('keydown', escape, true);
    return () => {
      document.removeEventListener('mousedown', outside, true);
      document.removeEventListener('keydown', escape, true);
    };
  }, [open, refs, onClose]);
}
