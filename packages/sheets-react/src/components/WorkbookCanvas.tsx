import React, { memo, startTransition, useState, useCallback, useRef, useEffect, useMemo, useId } from 'react';
import { useWorkbook } from '../context/WorkbookContext';
import { CanvasGrid, type ContextMenuType } from './CanvasGrid';
import { EditOverlay, type EditOverlayRef } from './EditOverlay';
import { FormulaAutocomplete } from './FormulaAutocomplete';
import { FormulaSignatureHint } from './FormulaSignatureHint';
import { useFormulaAssist } from '../hooks/useFormulaAssist';
import { FormulaBar } from './FormulaBar';
import { Toolbar } from './Toolbar';
import { selectedFormatOf, styleShortcut, toggleStrikethrough, toggleUnderline, withBackgroundColor } from './styleToggles';
import { useImportConfirm, type FontSource, type ImportConfirmation } from '@b32nio/spindle-shared/react';
import type { ImportLossReport } from '@b32nio/spindle-shared';
import { SheetTabs } from './SheetTabs';
import { dateSystemOf, filterDisplayOf, floatingInputStart, layoutSize, zoomFactor, zoomTransform } from './sheetView';
import { CommentsPanel } from './CommentsPanel';
import { COMMENTS_PANEL_SELECTOR, openCommentsFromKey } from './commentsPanelText';
import { LinkBar } from './LinkBar';
import { FilterLimitNotice } from './FilterLimitNotice';
import { PreservedContentNotice } from './PreservedContentNotice';
import { DataValidationAlert } from './DataValidationAlert';
import { DataValidationNotice } from './DataValidationNotice';
import { useDvEntry } from './useDvEntry';
import { timeCellOf, writePicked } from './dvEntry';
import { nextLink } from './linkActions';
import { useLinkFollow } from './useLinkFollow';
import { ContextMenu } from './ContextMenu';
import { HeaderContextMenu } from './HeaderContextMenu';
import { FilterModal } from './FilterModal';
import { FormatCellsModal } from './FormatCellsModal';
import { FindReplaceModal, type FindReplaceState } from './FindReplaceModal';
import { NameManagerModal } from './NameManagerModal';
import { focusGridCanvas, referenceForSelection } from './nameManager';
import type { Cell, CellPosition, Range, Selection, CellFormat, ColumnFilter, CellStyle, SortOrder } from '@b32nio/spindle-sheets-core';
import { columnIndexToLabel } from '@b32nio/spindle-sheets-core';
import { parseDateString } from '@b32nio/spindle-sheets-core';
import { preloadXlsxImport } from '@b32nio/spindle-sheets-core';
import { filterLimitNotice } from '@b32nio/spindle-sheets-core';
import { findMatches, computeReplacement } from '@b32nio/spindle-sheets-core';
import { downloadFile } from '@b32nio/spindle-shared/react';
import {
  SHEETS_EXPORT_FORMATS,
  exportWorkbookFile,
  type SheetsExportFormat,
  type SheetsFileImportOptions,
} from '../file-io';
import { openFile } from '../openFlow';
import { resolveImportWorker, warmImportWorker } from '../defaultImportWorker';
import { createOpeningStore } from '../importProgress';
import { ImportProgressPanel } from './ImportProgressPanel';

export interface WorkbookCanvasProps {
  className?: string;
  style?: React.CSSProperties;
  width?: number;
  height?: number;
  rowHeight?: number;
  colWidth?: number;
  /** Disables all editing: cell edits, paste/cut, formatting, structural changes, and comments. */
  readOnly?: boolean;
  /**
   * Where the toolbar's font picker loads web fonts from. Default: the Spindle
   * font mirror (`https://fonts.b32n.io/css2`), falling back to system fonts if
   * unreachable. `{ kind: 'local' }` makes no font requests.
   */
  fontSource?: FontSource;
  /**
   * What Open does when the file contains things that cannot be imported (see `inspectWorkbookFile`):
   * `'dialog'` (default) asks "Import anyway / Cancel", `'never'` imports without asking, or pass
   * `(report, file) => boolean | Promise<boolean>` to ask with your own UI. Nothing is asked for a
   * file that loses nothing.
   */
  importConfirmation?: ImportConfirmation;
  /**
   * Show Open (.xlsx / .csv / .tsv, read from a local file input) and Download
   * (.xlsx, .csv, .tsv) in the toolbar. Opening a file replaces the whole
   * workbook. Default: false. Never shown in read-only mode (the toolbar is
   * hidden there; use `exportWorkbookFile` for a host-side download button).
   */
  fileActions?: boolean;
  /** Formats offered by the Download menu. Default: every format in `SHEETS_EXPORT_FORMATS`. */
  exportFormats?: readonly SheetsExportFormat[];
  /** Base name for downloaded files (no extension). Default: the workbook's name. */
  fileName?: string;
  /**
   * Limits of the XLSX reader over its defaults (`{ maxTotalCells: 20_000_000 }`...), for hosts that open workbooks bigger than the
   * defaults allow (5,000,000 cells, 1,000 sheets...). What a limit cuts is in the `loss` that `onFileOpened` gets, which names the
   * limit that raises it. Not used for `.csv`. Pass a stable reference (a constant or a memoized object): the open handler depends on it, so an
   * inline object re-creates the handler on every render.
   */
  importLimits?: SheetsFileImportOptions['limits'];
  /** The most cells the array formulas of one sheet may cover when an .xlsx opens (default 1,000,000; see `SheetsFileImportOptions`). Not used for `.csv`. */
  maxArrayCells?: SheetsFileImportOptions['maxArrayCells'];
  /** The most distinct cell formats (and number formats) an .xlsx import puts in the workbook (default 65,536; see `SheetsFileImportOptions`). Not used for `.csv`. */
  maxStyles?: SheetsFileImportOptions['maxStyles'];
  /**
   * Recalculate every formula the engine can evaluate when an .xlsx opens. Default `false`: the results saved in the file are
   * shown, and a formula is recalculated when a cell it refers to changes or it is edited. Formulas the engine cannot evaluate keep
   * their saved result either way (the formula bar says so). Not used for `.csv`.
   */
  recalculateOnLoad?: boolean;
  /**
   * The worker that opens an .xlsx off the page's thread (S20, L10): the loss scan and the read run in it, and the editor builds its model in slices of a few milliseconds, so a large file keeps the
   * page painting and answering, with a progress line and a Cancel button. **On by default**: with nothing given the editor makes its own worker (`dist/import-worker.js` of this package, found
   * by a bundler through `new Worker(new URL(..., import.meta.url))`; where there is no `Worker`, as on a server, the file is read on the page's thread), and a worker that cannot start falls back
   * to the page's thread by itself, with the same result. Pass your own factory to start the worker yourself (`() => new ImportWorker()` with Vite's `?worker` of
   * `@b32nio/spindle-sheets-core/import-worker`; it must be that script, or the loss scan stays on the page's thread), or `null` to read on the page's thread as before (the opt-out). See
   * `documentation/import-worker.md`. Pass a stable reference (see `importLimits`).
   */
  createImportWorker?: SheetsFileImportOptions['createWorker'] | null;
  /** The most memory, in bytes, an .xlsx import spends on cells (see `SheetsFileImportOptions`); what it cuts is in the `loss` of `onFileOpened`. Not used for `.csv`. */
  importMemoryBudget?: SheetsFileImportOptions['memoryBudget'];
  /** Called after a file was opened; `warnings` lists features the importer had to drop, and `loss` what the file holds that the editor cannot take, including what an import limit cut (`xlsx.package.sizeLimit`). */
  onFileOpened?: (info: { fileName: string; warnings: string[]; loss: ImportLossReport }) => void;
  /**
   * Called when a downloaded .xlsx does not hold everything: a spilled array formula result over the export's caps is written as its
   * first rows only (Excel recalculates the formula and spills it in full). `message` names the cell and the cut; called once for each
   * of the first 20, then once with the count of the others. The editor shows nothing of it by itself, so a host that wants its users
   * to know shows it. Pass a stable reference (see `importLimits`).
   */
  onExportWarning?: (message: string) => void;
  /** Called when opening or downloading fails (unsupported type, corrupt file, collab attached…). */
  onFileError?: (error: Error, action: 'open' | 'download') => void;
}

export const WorkbookCanvas = memo(function WorkbookCanvas({
  className,
  style,
  width = 800,
  height = 600,
  rowHeight = 20,
  colWidth = 100,
  readOnly = false,
  fontSource,
  importConfirmation,
  fileActions = false,
  exportFormats,
  fileName,
  importLimits,
  maxArrayCells,
  maxStyles,
  recalculateOnLoad,
  createImportWorker,
  importMemoryBudget,
  onFileOpened,
  onExportWarning,
  onFileError,
}: WorkbookCanvasProps) {
  const { workbook } = useWorkbook();
  const [activeCell, setActiveCell] = useState<CellPosition | null>(null);
  // Range shown in the name box (the active selection block).
  const [selectionRange, setSelectionRange] = useState<Range | null>(null);
  const [editingCell, setEditingCell] = useState<CellPosition | null>(null);
  const [editValue, setEditValue] = useState('');
  const [caret, setCaret] = useState(0);
  const [editingCellFormat, setEditingCellFormat] = useState<CellFormat | undefined>(undefined);
  const [dimensionVersion, setDimensionVersion] = useState(0);
  const [showComments, setShowComments] = useState(false);
  // the name manager: open, with the reference (the selection) a new name starts from
  const [nameManager, setNameManager] = useState<{ reference?: string } | null>(null);
  const [originalEditingSheetId, setOriginalEditingSheetId] = useState<string | null>(null);
  const canvasGridRef = useRef<HTMLDivElement>(null);
  const editOverlayRef = useRef<EditOverlayRef>(null);
  const floatingInputRef = useRef<HTMLInputElement>(null);
  const lastInsertRef = useRef<{ start: number; end: number } | null>(null);
  
  // Floating input position (for dragging)
  const [floatingInputPos, setFloatingInputPos] = useState<{ x: number; y: number } | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const dragStartRef = useRef<{ mouseX: number; mouseY: number; posX: number; posY: number } | null>(null);
  // Store the editing cell's visual position when editing starts (for floating input placement)
  const editingCellPosRef = useRef<{ x: number; y: number; width: number; height: number } | null>(null);
  
  // Context menu state
  const [contextMenu, setContextMenu] = useState<ContextMenuType | null>(null);

  // Filter modal state
  const [filterModal, setFilterModal] = useState<{
    isOpen: boolean;
    column: number;
    existingFilter?: ColumnFilter;
  } | null>(null);

  // Format cells modal state
  const [formatModal, setFormatModal] = useState<{
    isOpen: boolean;
    currentFormat?: CellFormat;
    sampleValue?: number;
  } | null>(null);

  // Find & replace state
  const [findReplace, setFindReplace] = useState<FindReplaceState & { isOpen: boolean }>({
    isOpen: false,
    query: '',
    replacement: '',
    matchCase: false,
    wholeCell: false,
    searchFormulas: false,
  });
  const [activeMatchIndex, setActiveMatchIndex] = useState(-1);
  // "Select + reveal a cell" function exposed by CanvasGrid.
  const navigateRef = useRef<((cell: CellPosition) => void) | null>(null);
  
  // the link of the active cell: the link bar, Alt+Enter, Ctrl/Cmd+click (S10)
  // what a data validation of the sheet says of a typed entry (S18): written as it is, or a question first
  const dvEntry = useDvEntry(workbook);
  const [formulaBarEpoch, setFormulaBarEpoch] = useState(0);
  const links = useLinkFollow(workbook, activeCell, navigateRef, () => setDimensionVersion((v) => v + 1));
  // (a stable function: the global key handler below is not subscribed again for every render)
  const followLinkKey = links.followFromKey;

  // Clipboard handlers from CanvasGrid
  const clipboardHandlersRef = useRef<{
    copy: () => void;
    cut: () => void;
    paste: (targetCell?: CellPosition) => Promise<void>;
  } | null>(null);
  
  // Check if we're editing a formula
  const isEditingFormula = editingCell !== null && editValue.startsWith('=');

  // Formula autocomplete + parameter help for the in-cell editor.
  const onFormulaAccept = useCallback((nextValue: string, nextCaret: number) => {
    setEditValue(nextValue);
    setCaret(nextCaret);
    editOverlayRef.current?.setSelection(nextCaret);
  }, []);
  const formulaAssist = useFormulaAssist({
    value: editValue,
    caret,
    enabled: isEditingFormula,
    onAccept: onFormulaAccept,
  });
  
  // Check if we're on a different sheet than where editing started
  // Use workbook.activeSheetId directly to get the current value immediately (not via state)
  const currentSheetId = workbook.activeSheetId;
  const isOnDifferentSheet = originalEditingSheetId !== null && currentSheetId !== originalEditingSheetId;
  
  // Calculate layout dimensions (needed for floating input positioning)
  const headerHeight = rowHeight;
  const toolbarHeight = 60;
  const formulaBarHeight = 32;
  const canvasAreaHeight = height - toolbarHeight - formulaBarHeight;
  const canvasAreaWidth = width;
  // the sheet's zoom as a scale factor (the grid is laid out at 1/zoom of the area and scaled by the page: see sheetView.ts)
  const zoom = zoomFactor(workbook.getSheet().getZoom());
  
  // Focus floating input when it appears, or EditOverlay when returning to original sheet
  // This effect runs when dimensionVersion changes (which happens after sheet switch)
  useEffect(() => {
    if (isEditingFormula) {
      if (isOnDifferentSheet) {
        // Focus floating input when on different sheet
        setTimeout(() => {
          if (floatingInputRef.current) {
            floatingInputRef.current.focus();
            const len = editValue.length;
            floatingInputRef.current.setSelectionRange(len, len);
          }
        }, 50);
        
        // Calculate initial position below the editing cell (if not already set): the cell is in grid pixels, this input is outside the zoom layer
        if (!floatingInputPos) {
          setFloatingInputPos(floatingInputStart(editingCellPosRef.current, zoom, { width: canvasAreaWidth, height: canvasAreaHeight }));
        }
      } else {
        // Focus EditOverlay when back on original sheet
        setTimeout(() => {
          if (editOverlayRef.current) {
            editOverlayRef.current.focus();
          }
        }, 50);
      }
    }
  }, [dimensionVersion, isOnDifferentSheet, isEditingFormula, editValue.length, floatingInputPos, canvasAreaWidth, canvasAreaHeight, zoom]);
  
  // Reset floating input position when editing ends
  useEffect(() => {
    if (!editingCell) {
      setFloatingInputPos(null);
      editingCellPosRef.current = null;
    }
  }, [editingCell]);
  
  // Handle floating input drag
  const handleFloatingDragStart = useCallback((e: React.MouseEvent) => {
    if (floatingInputPos) {
      e.preventDefault();
      setIsDragging(true);
      dragStartRef.current = {
        mouseX: e.clientX,
        mouseY: e.clientY,
        posX: floatingInputPos.x,
        posY: floatingInputPos.y,
      };
    }
  }, [floatingInputPos]);
  
  const handleFloatingDragMove = useCallback((e: MouseEvent) => {
    if (isDragging && dragStartRef.current) {
      const deltaX = e.clientX - dragStartRef.current.mouseX;
      const deltaY = e.clientY - dragStartRef.current.mouseY;
      setFloatingInputPos({
        x: dragStartRef.current.posX + deltaX,
        y: dragStartRef.current.posY + deltaY,
      });
    }
  }, [isDragging]);
  
  const handleFloatingDragEnd = useCallback(() => {
    setIsDragging(false);
    dragStartRef.current = null;
  }, []);
  
  // Add global mouse listeners for dragging
  useEffect(() => {
    if (isDragging) {
      window.addEventListener('mousemove', handleFloatingDragMove);
      window.addEventListener('mouseup', handleFloatingDragEnd);
      return () => {
        window.removeEventListener('mousemove', handleFloatingDragMove);
        window.removeEventListener('mouseup', handleFloatingDragEnd);
      };
    }
    return undefined;
  }, [isDragging, handleFloatingDragMove, handleFloatingDragEnd]);

  // Store a raw edited string into a cell: formula, blank, number, an
  // auto-detected date, or text. Shared by the in-cell editor and formula bar.
  const applyCellInput = useCallback(
    (sheetId: string | undefined, row: number, col: number, raw: string) => {
      if (raw.startsWith('=')) {
        workbook.setFormula(sheetId, row, col, raw);
        return;
      }
      if (raw === '') {
        workbook.setCellValue(sheetId, row, col, null);
        return;
      }
      const numValue = Number(raw);
      if (!isNaN(numValue) && raw.trim() !== '' && isFinite(numValue)) {
        workbook.setCellValue(sheetId, row, col, numValue);
        return;
      }
      // Recognise a typed date and store it as an Excel serial with a date
      // format — matching how Excel / Google Sheets auto-detect on entry.
      const dateSerial = parseDateString(raw, dateSystemOf(workbook));
      if (dateSerial !== null) {
        // Pick a display pattern matching the user's input style: slashes
        // round-trip as MM/DD/YYYY, dashes/dots as DD-MM-YYYY, ISO as YYYY-MM-DD.
        const trimmed = raw.trim();
        let dateFormat = 'MM/DD/YYYY';
        if (/^\d{4}[/.-]/.test(trimmed)) dateFormat = 'YYYY-MM-DD';
        else if (/^\d{1,2}[.-]/.test(trimmed)) dateFormat = 'DD-MM-YYYY';
        const existing = workbook.getCell(sheetId, row, col);
        // `format` is resolved into the pool by setCell (see applyFormatToSelection).
        const dateCell = {
          ...existing,
          value: dateSerial,
          formula: undefined,
          formulaAst: undefined,
          format: { type: 'date' as const, dateFormat },
        };
        workbook.batch(() => {
          workbook.setCell(sheetId, row, col, dateCell);
        });
        return;
      }
      // A typed time (`9:00`, `10:00 PM`) is a day fraction, the way a date is a serial.
      const held = workbook.getCell(sheetId, row, col);
      const timeCell = timeCellOf(held, held?.formatId ? workbook.getFormatPool().get(held.formatId) : undefined, raw);
      if (timeCell !== null) {
        workbook.batch(() => {
          workbook.setCell(sheetId, row, col, timeCell);
        });
        return;
      }
      workbook.setCellValue(sheetId, row, col, raw);
    },
    [workbook]
  );

  // Handle formula bar changes
  const handleFormulaChange = useCallback(
    (formula: string) => {
      if (activeCell) {
        const write = (): void => {
          applyCellInput(undefined, activeCell.row, activeCell.col, formula);
          // Trigger re-render to show updated cell value
          setDimensionVersion(v => v + 1);
        };
        // (an entry that a data validation asked about is written, or given up, after the bar lost the focus: the bar shows the cell again)
        const showCell = (): void => setFormulaBarEpoch(v => v + 1);
        if (dvEntry.guard(undefined, activeCell.row, activeCell.col, formula, () => { write(); showCell(); }, showCell, () => undefined)) write();
      }
    },
    [activeCell, applyCellInput, dvEntry]
  );

  // Cancel edit
  const cancelEdit = useCallback(() => {
    setEditingCell(null);
    setEditValue('');
    setEditingCellFormat(undefined);
    setOriginalEditingSheetId(null);
    lastInsertRef.current = null;
    
    // Refocus the canvas so keyboard navigation continues to work
    // Use preventScroll to avoid the UI jumping when focus changes
    requestAnimationFrame(() => {
      const canvas = canvasGridRef.current?.querySelector('canvas');
      canvas?.focus({ preventScroll: true });
    });
  }, []);

  // Commit edit and close editor
  // The value parameter comes from EditOverlay and is the most current value
  // moveToNextCell: after committing, move down (true / 'down', Enter), right
  // ('right', Tab) or left ('left', Shift+Tab).
  const commitEdit = useCallback((value?: string, moveToNextCell?: boolean | 'down' | 'right' | 'left', validated?: boolean) => {
    // Use passed value if provided, otherwise fall back to editValue state
    const valueToCommit = value !== undefined ? value : editValue;
    
    // Always save to the original editing sheet if we have one
    const targetSheetId = originalEditingSheetId || undefined;
    
    // Store the editing cell position before clearing state (needed for move to next cell)
    const currentEditingCell = editingCell;
    
    // A spilled cell is read-only — its content comes from the anchor formula.
    const isSpilled =
      currentEditingCell !== null &&
      workbook.isSpilledCell(targetSheetId, currentEditingCell.row, currentEditingCell.col);

    if (currentEditingCell && valueToCommit !== undefined && !isSpilled) {
      // a data validation that does not allow the entry asks first (S18): the editor stays open on the cell until it is answered, and the answer to write it comes back here
      const retry = (): void => commitEdit(valueToCommit, moveToNextCell, true);
      if (validated !== true && !dvEntry.guard(targetSheetId, currentEditingCell.row, currentEditingCell.col, valueToCommit, retry, cancelEdit, () => undefined)) return;
      applyCellInput(targetSheetId, currentEditingCell.row, currentEditingCell.col, valueToCommit);
      // Trigger re-render to show updated cell value
      setDimensionVersion(v => v + 1);
    }
    setEditingCell(null);
    setEditValue('');
    setEditingCellFormat(undefined);
    setOriginalEditingSheetId(null);
    lastInsertRef.current = null;
    
    // Move to the next cell (row below) if requested (Enter key behavior)
    if (moveToNextCell && currentEditingCell) {
      const sheet = workbook.getSheet(targetSheetId);
      const dir = moveToNextCell === true ? 'down' : moveToNextCell;
      const newRow = dir === 'down'
        ? Math.min(currentEditingCell.row + 1, sheet.rowCount - 1)
        : currentEditingCell.row;
      const newCol = dir === 'right'
        ? Math.min(currentEditingCell.col + 1, sheet.colCount - 1)
        : dir === 'left'
          ? Math.max(currentEditingCell.col - 1, 0)
          : currentEditingCell.col;
      const newCell = { row: newRow, col: newCol };
      
      setActiveCell(newCell);
      
      // Update selection to the new cell
      const newSelection: Selection = {
        ranges: [{
          startRow: newRow,
          endRow: newRow,
          startCol: newCol,
          endCol: newCol,
        }],
        activeCell: newCell,
      };
      workbook.setSelection(newSelection);
      setSelectionRange(newSelection.ranges[0]);
    }
    
    // Refocus the canvas so keyboard navigation continues to work
    // Use preventScroll to avoid the UI jumping when focus changes
    requestAnimationFrame(() => {
      const canvas = canvasGridRef.current?.querySelector('canvas');
      canvas?.focus({ preventScroll: true });
    });
  }, [editingCell, editValue, workbook, originalEditingSheetId, applyCellInput, dvEntry, cancelEdit]);

  // Handle active cell change from canvas
  const handleActiveCellChange = useCallback((cell: CellPosition | null) => {
    setActiveCell(cell);
    // Stop editing if cell changes - BUT NOT if we're editing a formula
    // During formula editing, clicking cells should insert references, not cancel editing
    if (editingCell && cell && (cell.row !== editingCell.row || cell.col !== editingCell.col)) {
      // Don't cancel if we're editing a formula (on any sheet)
      if (!isEditingFormula) {
        commitEdit();
      }
    }
  }, [editingCell, commitEdit, isEditingFormula]);

  // Handle cell edit start from canvas
  const handleCellEdit = useCallback((cell: CellPosition, value: string) => {
    if (readOnly) return;
    // A spilled cell is read-only — editing happens on the anchor formula.
    if (workbook.isSpilledCell(undefined, cell.row, cell.col)) return;

    // Get cell format for date/time picker detection
    const sheet = workbook.getSheet();
    const formatPool = workbook.getFormatPool();
    const cellData = sheet.getCell(cell.row, cell.col);
    const cellFormat = cellData?.formatId ? formatPool.get(cellData.formatId) : undefined;

    setEditingCell(cell);
    setEditValue(value);
    setCaret(value.length);
    setEditingCellFormat(cellFormat);
    // Track which sheet the edit started on (for cross-sheet formula references)
    setOriginalEditingSheetId(workbook.activeSheetId);
    lastInsertRef.current = null; // Clear any previous insert tracking
    
    // Store the cell's visual position for floating input placement
    let x = colWidth; // Start after row header
    for (let c = 0; c < cell.col; c++) {
      x += sheet.getColWidth(c);
    }
    let y = headerHeight; // Start after column header  
    for (let r = 0; r < cell.row; r++) {
      y += sheet.getRowHeight(r);
    }
    editingCellPosRef.current = {
      x,
      y,
      width: sheet.getColWidth(cell.col),
      height: sheet.getRowHeight(cell.row),
    };
  }, [workbook, colWidth, headerHeight, readOnly]);

  // Handle inserting cell reference into formula
  const handleInsertCellReference = useCallback((reference: string, isNewSelection?: boolean) => {
    if (isEditingFormula) {
      // If on the original sheet, use the EditOverlay's insertAtCursor
      if (!isOnDifferentSheet && editOverlayRef.current) {
        // For EditOverlay, pass !isNewSelection as replaceExisting (replace only if continuing drag)
        editOverlayRef.current.insertAtCursor(reference, !isNewSelection);
      } else if (isOnDifferentSheet && floatingInputRef.current) {
        // Use floating input for insertion when on different sheet
        const input = floatingInputRef.current;
        const currentValue = editValue;
        
        let start: number;
        let end: number;
        
        // If this is a new selection, clear the last insert ref and use cursor position
        if (isNewSelection) {
          lastInsertRef.current = null;
        }
        
        if (lastInsertRef.current) {
          // Replace the previously inserted reference (for drag)
          start = lastInsertRef.current.start;
          end = lastInsertRef.current.end;
        } else {
          // Insert at cursor position
          start = input.selectionStart ?? currentValue.length;
          end = input.selectionEnd ?? start;
        }
        
        // Create new value with inserted text
        const newValue = currentValue.slice(0, start) + reference + currentValue.slice(end);
        setEditValue(newValue);
        
        // Track the inserted reference position
        lastInsertRef.current = { start, end: start + reference.length };
        
        // Update cursor position
        requestAnimationFrame(() => {
          if (floatingInputRef.current) {
            const newCursorPos = start + reference.length;
            floatingInputRef.current.focus();
            // Don't move the caret back if the user already typed past the inserted reference.
            if (floatingInputRef.current.value === newValue) {
              floatingInputRef.current.setSelectionRange(newCursorPos, newCursorPos);
            }
          }
        });
      }
    }
  }, [isEditingFormula, isOnDifferentSheet, editValue]);

  // Handle selection change
  const handleSelectionChange = useCallback((selection: Selection) => {
    workbook.setSelection(selection);
    setSelectionRange(selection.ranges[0] ?? null);
  }, [workbook]);

  // Handle direct sort by direction (for context menu)
  // ---- File open / download (toolbar, opt-in via `fileActions`) ----
  const downloadFormats = useMemo(
    () => (exportFormats ? SHEETS_EXPORT_FORMATS.filter((f) => exportFormats.includes(f.id)) : SHEETS_EXPORT_FORMATS),
    [exportFormats]
  );

  const { decide: confirmImport, dialog: importDialog } = useImportConfirm(importConfirmation);

  // the reader is loaded, and the editor's own worker started once, when the toolbar offers Open (their modules are evaluated once, here, not in the middle of the first open of a big file)
  useEffect(() => {
    if (!fileActions) return;
    void preloadXlsxImport();
    warmImportWorker(createImportWorker);
  }, [fileActions, createImportWorker]);

  // what the person is told while a file opens, and the open that is running (one at a time: Cancel stops it)
  const openingStore = useMemo(() => createOpeningStore(), []);
  const openingRef = useRef<AbortController | null>(null);
  const handleCancelOpen = useCallback(() => openingRef.current?.abort(), []);
  // an open still running when the canvas goes away is stopped: the worker is not left to finish unobserved
  useEffect(() => () => openingRef.current?.abort(), []);

  const handleOpenFile = useCallback(async (file: File) => {
    if (openingRef.current !== null) return;
    const controller = (openingRef.current = new AbortController());
    // a host callback that throws must not leave Open or Cancel tied to this finished open
    try {
      await openFile({
        file,
        workbook,
        controller,
        confirm: confirmImport,
        // (the render that follows the swap of a big workbook is one task of the page's thread when the updates the swap makes are urgent: as transitions, React renders them in slices of a few milliseconds that the page's input and timers interleave with)
        options: { limits: importLimits, maxArrayCells, maxStyles, recalculateOnLoad, createWorker: resolveImportWorker(createImportWorker), memoryBudget: importMemoryBudget, applyChange: startTransition },
        show: openingStore.set,
        opened: (info) => {
          // setData swapped every sheet; drop any state pointing into the old one (as a transition, with the render of the swap: an urgent update here would render the whole editor at once)
          startTransition(() => {
            setActiveCell(null);
            setEditingCell(null);
            setDimensionVersion((v) => v + 1);
          });
          onFileOpened?.(info);
        },
        failed: (err) => onFileError?.(err, 'open'),
      });
    } finally {
      openingRef.current = null;
    }
  }, [workbook, onFileOpened, onFileError, confirmImport, importLimits, maxArrayCells, maxStyles, recalculateOnLoad, createImportWorker, importMemoryBudget, openingStore]);

  const handleDownload = useCallback(async (format: SheetsExportFormat) => {
    try {
      const file = await exportWorkbookFile(workbook, format, fileName, { onWarning: onExportWarning });
      downloadFile(file.data, file.fileName, file.mimeType);
    } catch (err) {
      onFileError?.(err instanceof Error ? err : new Error(String(err)), 'download');
    }
  }, [workbook, fileName, onFileError, onExportWarning]);

  const handleSortColumnByDirection = useCallback((column: number, direction: 'asc' | 'desc') => {
    // Sorting would scatter merged regions — refuse, matching Excel/Sheets.
    if (workbook.getSheet().getMergedRegions().length > 0) {
      window.alert('Cannot sort a sheet that contains merged cells. Unmerge them first.');
      return;
    }

    const sortOrder: SortOrder[] = [{ column, direction }];

    workbook.setSortOrder(sortOrder);
    workbook.sortSheet();

    // Trigger re-render to show updated sort indicators
    setDimensionVersion(v => v + 1);
  }, [workbook]);

  // Handle context menu open
  const handleContextMenu = useCallback((menu: ContextMenuType) => {
    if (readOnly) return;
    setContextMenu(menu);
  }, [readOnly]);

  // Handle context menu close
  const handleContextMenuClose = useCallback(() => {
    setContextMenu(null);
  }, []);

  // Handle clipboard handlers from CanvasGrid
  const handleClipboardReady = useCallback((handlers: {
    copy: () => void;
    cut: () => void;
    paste: (targetCell?: CellPosition) => Promise<void>;
  }) => {
    clipboardHandlersRef.current = handlers;
  }, []);

  // Find & replace -----------------------------------------------------------
  const handleNavigateReady = useCallback((navigate: (cell: CellPosition) => void) => {
    navigateRef.current = navigate;
  }, []);

  // dimensionVersion is a dep so matches refresh after edits and replacements.
  const findReplaceMatches = useMemo(() => {
    if (!findReplace.isOpen || !findReplace.query) return [];
    return findMatches(workbook.getSheet(), findReplace.query, {
      matchCase: findReplace.matchCase,
      wholeCell: findReplace.wholeCell,
      searchFormulas: findReplace.searchFormulas,
    });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [findReplace, workbook, dimensionVersion]);

  // A changed match set invalidates the current position.
  useEffect(() => {
    setActiveMatchIndex(-1);
  }, [findReplaceMatches]);

  const handleFindReplaceChange = useCallback((patch: Partial<FindReplaceState>) => {
    setFindReplace((fr) => ({ ...fr, ...patch }));
  }, []);

  const handleCloseFindReplace = useCallback(() => {
    setFindReplace((fr) => ({ ...fr, isOpen: false }));
  }, []);

  const handleFindNext = useCallback(() => {
    if (findReplaceMatches.length === 0) return;
    const next = (activeMatchIndex + 1) % findReplaceMatches.length;
    setActiveMatchIndex(next);
    const m = findReplaceMatches[next];
    navigateRef.current?.({ row: m.row, col: m.col });
  }, [findReplaceMatches, activeMatchIndex]);

  const handleFindPrev = useCallback(() => {
    const n = findReplaceMatches.length;
    if (n === 0) return;
    const prev = (activeMatchIndex - 1 + n) % n;
    setActiveMatchIndex(prev);
    const m = findReplaceMatches[prev];
    navigateRef.current?.({ row: m.row, col: m.col });
  }, [findReplaceMatches, activeMatchIndex]);

  const handleReplace = useCallback(() => {
    if (readOnly) return;
    if (!findReplace.query || findReplaceMatches.length === 0) return;
    const idx = activeMatchIndex >= 0 ? activeMatchIndex : 0;
    const m = findReplaceMatches[idx];
    if (!m) return;
    const result = computeReplacement(
      workbook.getSheet().getCell(m.row, m.col),
      findReplace.query,
      findReplace.replacement,
      {
        matchCase: findReplace.matchCase,
        wholeCell: findReplace.wholeCell,
        searchFormulas: findReplace.searchFormulas,
      }
    );
    if (result.kind === 'none') return;
    workbook.batch(() => {
      if (result.kind === 'value') {
        workbook.setCellValue(undefined, m.row, m.col, result.value);
      } else if (result.kind === 'formula') {
        workbook.setFormula(undefined, m.row, m.col, result.formula);
      }
    });
    setDimensionVersion((v) => v + 1);
  }, [findReplace, findReplaceMatches, activeMatchIndex, workbook, readOnly]);

  const handleReplaceAll = useCallback(() => {
    if (readOnly) return;
    if (!findReplace.query) return;
    const opts = {
      matchCase: findReplace.matchCase,
      wholeCell: findReplace.wholeCell,
      searchFormulas: findReplace.searchFormulas,
    };
    const sheet = workbook.getSheet();
    const matches = findMatches(sheet, findReplace.query, opts);
    if (matches.length === 0) return;
    workbook.batch(() => {
      for (const m of matches) {
        const result = computeReplacement(
          sheet.getCell(m.row, m.col),
          findReplace.query,
          findReplace.replacement,
          opts
        );
        if (result.kind === 'value') {
          workbook.setCellValue(undefined, m.row, m.col, result.value);
        } else if (result.kind === 'formula') {
          workbook.setFormula(undefined, m.row, m.col, result.formula);
        }
      }
    });
    setDimensionVersion((v) => v + 1);
  }, [findReplace, workbook, readOnly]);

  // Calculate edit overlay position
  const getEditOverlayPosition = useCallback(() => {
    if (!editingCell) return null;
    
    const sheet = workbook.getSheet();
    
    // Calculate x position
    let x = colWidth; // Start after row header
    for (let c = 0; c < editingCell.col; c++) {
      x += sheet.getColWidth(c);
    }
    
    // Calculate y position
    let y = headerHeight; // Start after column header
    for (let r = 0; r < editingCell.row; r++) {
      y += sheet.getRowHeight(r);
    }
    
    const cellWidth = sheet.getColWidth(editingCell.col);
    const cellHeight = sheet.getRowHeight(editingCell.row);
    
    return { x, y, width: cellWidth, height: cellHeight };
  }, [editingCell, workbook, colWidth, headerHeight]);

  // Helper function to apply style to selection
  const applyStyleToSelection = useCallback(
    (styleUpdater: (currentStyle: CellStyle) => CellStyle) => {
      if (readOnly) return;
      const selection = workbook.getSelection();
      if (selection.ranges.length > 0) {
        // Record history before style changes for undo/redo
        workbook.recordHistory();
        
        const stylePool = workbook.getStylePool();
        selection.ranges.forEach((range) => {
          const minRow = Math.min(range.startRow, range.endRow);
          const maxRow = Math.max(range.startRow, range.endRow);
          const minCol = Math.min(range.startCol, range.endCol);
          const maxCol = Math.max(range.startCol, range.endCol);
          for (let r = minRow; r <= maxRow; r++) {
            for (let c = minCol; c <= maxCol; c++) {
              const cell = workbook.getCell(undefined, r, c);
              const currentStyle = cell?.styleId ? stylePool.get(cell.styleId) : {};
              const newStyle = styleUpdater(currentStyle as CellStyle);
              const styleId = stylePool.getOrCreate(newStyle);
              workbook.setCell(undefined, r, c, { styleId });
            }
          }
        });
        // Trigger re-render
        setDimensionVersion(v => v + 1);
      }
    },
    [workbook, readOnly]
  );

  // Helper function to apply format to selection
  const applyFormatToSelection = useCallback(
    (format: CellFormat) => {
      if (readOnly) return;
      const selection = workbook.getSelection();
      if (selection.ranges.length > 0) {
        // Record history before format changes for undo/redo
        workbook.recordHistory();

        selection.ranges.forEach((range) => {
          const minRow = Math.min(range.startRow, range.endRow);
          const maxRow = Math.max(range.startRow, range.endRow);
          const minCol = Math.min(range.startCol, range.endCol);
          const maxCol = Math.max(range.startCol, range.endCol);
          for (let r = minRow; r <= maxRow; r++) {
            for (let c = minCol; c <= maxCol; c++) {
              const cell = workbook.getCell(undefined, r, c);
              // Drop the old pooled id: setCell keeps an existing formatId and
              // would silently ignore the new `format` (e.g. currency -> percent).
              const { formatId: _previousFormatId, ...cellWithoutFormat } = cell ?? {};
              const updatedCell: Partial<Cell> & { format?: CellFormat } = { ...cellWithoutFormat, format };

              // If applying date formatting to a string value, try to parse it as a date
              if (format.type && ['date', 'time', 'datetime'].includes(format.type) &&
                  cell && typeof cell.value === 'string') {
                const dateSerial = parseDateString(cell.value, dateSystemOf(workbook));
                if (dateSerial !== null) {
                  updatedCell.value = dateSerial;
                }
              }

              workbook.setCell(undefined, r, c, updatedCell);
            }
          }
        });
        // Trigger re-render
        setDimensionVersion(v => v + 1);
      }
    },
    [workbook, readOnly]
  );

  const editPosition = getEditOverlayPosition();
  
  // Container ref for checking if keyboard events are within the workbook
  const containerRef = useRef<HTMLDivElement>(null);

  // Track if the workbook was recently interacted with (for handling shortcuts when focus is on body)
  const wasRecentlyActiveRef = useRef(false);
  // (the ids inside the link bar: two editors on one page must not share them)
  const linkBarId = useId();
  
  // Mark as active when user interacts with the workbook
  const handleContainerInteraction = useCallback(() => {
    wasRecentlyActiveRef.current = true;
  }, []);
  
  // Global keyboard handler for all shortcuts
  // This ensures keyboard shortcuts work even when focus is on toolbar elements
  useEffect(() => {
    const handleGlobalKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement;
      const isCtrl = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();
      const shiftKey = e.shiftKey;
      
      // Check if target is within our container
      const isInContainer = containerRef.current?.contains(target);
      
      // Also handle when focus is on body/document AND workbook was recently active
      // This covers the case when toolbar buttons lose focus after being clicked
      const isOnBody = target === document.body || target === document.documentElement;
      const shouldHandle = isInContainer || (isOnBody && wasRecentlyActiveRef.current);
      
      if (!shouldHandle) {
        return;
      }

      // Never hijack keys while the user is typing in a text field — the
      // formula bar, comment composer, dialogs, etc. own their own input.
      // Without this, Backspace/Delete would clear grid cells instead of
      // deleting characters.
      if (
        target.tagName === 'INPUT' ||
        target.tagName === 'TEXTAREA' ||
        target.isContentEditable
      ) {
        return;
      }

      // Skip if we're editing a cell (let the editor handle it)
      // Exception: Ctrl+Z/Y should still work for undo/redo during editing in some cases
      if (editingCell) {
        // Only allow undo/redo shortcuts during editing
        if (isCtrl && (key === 'z' || key === 'y')) {
          // Let the edit overlay handle these
        }
        return;
      }
      
      // Alt+Enter follows the link of the active cell
      if (followLinkKey(e)) return;

      // Shift+F2 opens the comments panel without a mouse, at any width of the window (`openCommentsFromKey`)
      if (openCommentsFromKey(e, readOnly, containerRef.current?.querySelector<HTMLElement>(COMMENTS_PANEL_SELECTOR) ?? null, () => setShowComments(true))) return;

      // Handle modifier key shortcuts (Ctrl/Cmd + key)
      if (isCtrl) {
        switch (key) {
          case 'z':
            e.preventDefault();
            if (readOnly) break;
            if (shiftKey) {
              // Ctrl+Shift+Z to redo
              workbook.redo();
            } else {
              // Ctrl+Z to undo
              workbook.undo();
            }
            setDimensionVersion(v => v + 1);
            break;

          case 'y':
            // Ctrl+Y to redo
            e.preventDefault();
            if (readOnly) break;
            workbook.redo();
            setDimensionVersion(v => v + 1);
            break;

          case 'c':
            // Ctrl+C to copy
            e.preventDefault();
            clipboardHandlersRef.current?.copy();
            break;

          case 'v':
            // Ctrl+V to paste
            e.preventDefault();
            clipboardHandlersRef.current?.paste();
            break;

          case 'x':
            // Ctrl+X to cut
            e.preventDefault();
            if (readOnly) break;
            clipboardHandlersRef.current?.cut();
            setDimensionVersion(v => v + 1);
            break;
            
          case 'b':
          case 'i':
          case 'u':
            // Ctrl+B, Ctrl+I, Ctrl+U to toggle bold, italic, underline
            e.preventDefault();
            applyStyleToSelection(styleShortcut(key)!);
            break;
            
          case 'f3':
            // Ctrl+F3 to open the name manager (Excel's key)
            e.preventDefault();
            setNameManager({ reference: referenceForSelection(workbook, workbook.getSelection()) });
            break;

          case 'f':
            // Ctrl+F to open find & replace
            e.preventDefault();
            setFindReplace((fr) => ({ ...fr, isOpen: true }));
            break;

          case 'a':
            // Ctrl+A to select all - only if focus is in container (not body)
            if (isInContainer) {
              e.preventDefault();
              const sheet = workbook.getSheet();
              const newSelection: Selection = {
                ranges: [{
                  startRow: 0,
                  startCol: 0,
                  endRow: sheet.rowCount - 1,
                  endCol: sheet.colCount - 1,
                }],
                activeCell: { row: 0, col: 0 },
              };
              workbook.setSelection(newSelection);
              setDimensionVersion(v => v + 1);
            }
            break;
        }
        return;
      }
      
      // Handle Delete/Backspace to clear cells (non-modifier)
      if ((key === 'delete' || key === 'backspace') && !readOnly) {
        // Only handle if focus is explicitly in container (not when on body, to avoid conflicts)
        if (isInContainer) {
          const selection = workbook.getSelection();
          if (selection.ranges.length > 0) {
            e.preventDefault();
            workbook.batch(() => {
              selection.ranges.forEach((range) => {
                const minRow = Math.min(range.startRow, range.endRow);
                const maxRow = Math.max(range.startRow, range.endRow);
                const minCol = Math.min(range.startCol, range.endCol);
                const maxCol = Math.max(range.startCol, range.endCol);
                for (let r = minRow; r <= maxRow; r++) {
                  for (let c = minCol; c <= maxCol; c++) {
                    workbook.setCellValue(undefined, r, c, null);
                  }
                }
              });
            });
            setDimensionVersion(v => v + 1);
          }
        }
      }
    };
    
    // Reset "recently active" flag when focus moves outside the container
    const handleFocusOut = (e: FocusEvent) => {
      const relatedTarget = e.relatedTarget as HTMLElement | null;
      if (relatedTarget && !containerRef.current?.contains(relatedTarget)) {
        // Focus moved outside, but give a grace period for toolbar actions
        setTimeout(() => {
          if (!containerRef.current?.contains(document.activeElement)) {
            wasRecentlyActiveRef.current = false;
          }
        }, 100);
      }
    };
    
    const container = containerRef.current;
    
    document.addEventListener('keydown', handleGlobalKeyDown);
    container?.addEventListener('focusout', handleFocusOut);
    
    return () => {
      document.removeEventListener('keydown', handleGlobalKeyDown);
      container?.removeEventListener('focusout', handleFocusOut);
    };
  }, [workbook, editingCell, applyStyleToSelection, readOnly, followLinkKey]);

  return (
    <div
      ref={containerRef}
      className={className}
      style={{
        ...style,
        display: 'flex',
        flexDirection: 'column',
        width,
        height,
        border: '1px solid rgba(15, 23, 42, 0.08)',
        background: 'linear-gradient(180deg, #f8fafc 0%, #eef2f6 100%)',
        borderRadius: '14px',
        boxShadow: '0 1px 3px rgba(15, 23, 42, 0.04), 0 12px 32px -8px rgba(15, 23, 42, 0.12)',
        overflow: 'hidden',
        position: 'relative',
        fontFamily: '"Inter", "SF Pro Display", -apple-system, BlinkMacSystemFont, sans-serif',
      }}
      onMouseDown={handleContainerInteraction}
      onFocus={handleContainerInteraction}
    >
      {/* Toolbar — hidden entirely in read-only mode, since every action it exposes mutates the workbook */}
      {!readOnly && <Toolbar
        fontSource={fontSource}
        onOpenFile={fileActions ? handleOpenFile : undefined}
        onDownload={fileActions ? handleDownload : undefined}
        downloadFormats={downloadFormats}
        onUndo={() => {
          workbook.undo();
          setDimensionVersion(v => v + 1);
        }}
        onRedo={() => {
          workbook.redo();
          setDimensionVersion(v => v + 1);
        }}
        onFreezeRows={(rows) => {
          workbook.recordHistory();
          const sheet = workbook.getSheet();
          sheet.setFrozenRows(rows);
          setDimensionVersion(v => v + 1);
        }}
        onFreezeCols={(cols) => {
          workbook.recordHistory();
          const sheet = workbook.getSheet();
          sheet.setFrozenCols(cols);
          setDimensionVersion(v => v + 1);
        }}
        onUnfreeze={() => {
          workbook.recordHistory();
          const sheet = workbook.getSheet();
          sheet.clearFreeze();
          setDimensionVersion(v => v + 1);
        }}
        frozenRows={workbook.getSheet().getFrozenRows()}
        frozenCols={workbook.getSheet().getFrozenCols()}
        activeColumn={activeCell?.col}
        onSortColumn={handleSortColumnByDirection}
        onFilterColumn={(column) => {
          const sheet = workbook.getSheet();
          const existingFilter = sheet.getFilters().get(column);
          setFilterModal({
            isOpen: true,
            column,
            existingFilter,
          });
        }}
        onToggleComments={() => setShowComments((v) => !v)}
        commentsActive={showComments}
        onNameManager={() => setNameManager({ reference: referenceForSelection(workbook, workbook.getSelection()) })}
        onBold={() => applyStyleToSelection((s) => ({ ...s, bold: !s?.bold }))}
        onItalic={() => applyStyleToSelection((s) => ({ ...s, italic: !s?.italic }))}
        onUnderline={() => applyStyleToSelection(toggleUnderline)}
        onStrikethrough={() => applyStyleToSelection(toggleStrikethrough)}
        onFontFamily={(fontFamily) => applyStyleToSelection((s) => ({ ...s, fontFamily }))}
        onFontSize={(fontSize) => applyStyleToSelection((s) => ({ ...s, fontSize }))}
        onFontColor={(fontColor) => applyStyleToSelection((s) => ({ ...s, fontColor }))}
        onBackgroundColor={(backgroundColor) => applyStyleToSelection((s) => withBackgroundColor(s, backgroundColor))}
        onBorder={(border) => {
          applyStyleToSelection((s) => {
            const newStyle: CellStyle = { ...s };
            if (border === 'none') {
              delete newStyle.borderTop;
              delete newStyle.borderRight;
              delete newStyle.borderBottom;
              delete newStyle.borderLeft;
            } else if (border === 'all') {
              newStyle.borderTop = '1px solid #000000';
              newStyle.borderRight = '1px solid #000000';
              newStyle.borderBottom = '1px solid #000000';
              newStyle.borderLeft = '1px solid #000000';
            } else {
              const borderKey = `border${border.charAt(0).toUpperCase() + border.slice(1)}` as 'borderTop' | 'borderRight' | 'borderBottom' | 'borderLeft';
              newStyle[borderKey] = '1px solid #000000';
            }
            return newStyle;
          });
        }}
        onAlignLeft={() => applyStyleToSelection((s) => ({ ...s, textAlign: 'left' as const }))}
        onAlignCenter={() => applyStyleToSelection((s) => ({ ...s, textAlign: 'center' as const }))}
        onAlignRight={() => applyStyleToSelection((s) => ({ ...s, textAlign: 'right' as const }))}
        onVerticalAlign={(align) => applyStyleToSelection((s) => ({ ...s, verticalAlign: align }))}
        onTextWrap={() => applyStyleToSelection((s) => ({ ...s, textWrap: !s?.textWrap }))}
        onTextRotation={(angle) =>
          applyStyleToSelection((s) => ({ ...s, textRotation: angle }))
        }
        onFormatCurrency={() => applyFormatToSelection({ type: 'currency' })}
        onFormatPercentage={() => applyFormatToSelection({ type: 'percentage' })}
        onFormatNumber={() => applyFormatToSelection({ type: 'number' })}
        onMergeCells={() => {
          const sel = workbook.getSelection();
          if (sel.ranges.length === 0) return;
          const raw = sel.ranges[0];
          const range = {
            startRow: Math.min(raw.startRow, raw.endRow),
            endRow: Math.max(raw.startRow, raw.endRow),
            startCol: Math.min(raw.startCol, raw.endCol),
            endCol: Math.max(raw.startCol, raw.endCol),
          };
          const sheet = workbook.getSheet();
          // Toggle: unmerge if the selection touches a merge, else merge.
          const overlapsMerge = sheet.getMergedRegions().some((m) =>
            m.startRow <= range.endRow && m.endRow >= range.startRow &&
            m.startCol <= range.endCol && m.endCol >= range.startCol
          );
          if (overlapsMerge) {
            workbook.unmergeCells(range);
          } else {
            workbook.mergeCells(range);
          }
          setDimensionVersion(v => v + 1);
        }}
        onHyperlink={(url) => {
          const selection = workbook.getSelection();
          if (selection.ranges.length > 0) {
            // Record history before hyperlink change for undo/redo
            workbook.recordHistory();
            
            const range = selection.ranges[0];
            const minRow = Math.min(range.startRow, range.endRow);
            const minCol = Math.min(range.startCol, range.endCol);
            const cell = workbook.getCell(undefined, minRow, minCol);
            workbook.setCell(undefined, minRow, minCol, {
              ...cell,
              ...nextLink(url, cell),
            });
            setDimensionVersion(v => v + 1);
          }
        }}
        selectedFormat={
          activeCell
            ? selectedFormatOf(workbook.getCell(undefined, activeCell.row, activeCell.col), workbook.getStylePool(), workbook.getFormatPool())
            : undefined
        }
      />}

      {/* Formula Bar */}
      <FormulaBar key={formulaBarEpoch} activeCell={activeCell} selectionRange={selectionRange} onFormulaChange={handleFormulaChange} readOnly={readOnly} />

      {/* Canvas Grid Area */}
      <div
        ref={canvasGridRef}
        onClick={links.followFromClick}
        style={{
          position: 'relative',
          height: canvasAreaHeight,
          flexShrink: 0,
        }}
      >
        {/* The grid and what is placed on it (the cell editor and its hints) are laid out at the size the sheet's zoom asks for and scaled by the page */}
        <div
          data-testid="sheet-zoom-layer"
          data-zoom={Math.round(zoom * 100)}
          style={{
            position: 'absolute',
            left: 0,
            top: 0,
            width: layoutSize(canvasAreaWidth, zoom),
            height: layoutSize(canvasAreaHeight, zoom),
            transform: zoomTransform(zoom),
            transformOrigin: '0 0',
          }}
        >
        <CanvasGrid
          width={layoutSize(canvasAreaWidth, zoom)}
          height={layoutSize(canvasAreaHeight, zoom)}
          zoom={zoom}
          rowHeight={rowHeight}
          colWidth={colWidth}
          headerHeight={headerHeight}
          activeCell={activeCell}
          onActiveCellChange={handleActiveCellChange}
          onCellEdit={handleCellEdit}
          onSelectionChange={handleSelectionChange}
          onContentChange={() => setDimensionVersion(v => v + 1)}
          dimensionVersion={dimensionVersion}
          editValue={editValue}
          isEditingFormula={isEditingFormula}
          onInsertCellReference={handleInsertCellReference}
          editingCell={editingCell}
          originalEditingSheetId={originalEditingSheetId ?? undefined}
          onContextMenu={handleContextMenu}
          onClipboardReady={handleClipboardReady}
          onPickListValue={(cell, text) => {
            writePicked(workbook, (row, col, raw) => applyCellInput(undefined, row, col, raw), cell, text);
            setDimensionVersion((v) => v + 1);
          }}
          onNotice={dvEntry.tell}
          onNavigateReady={handleNavigateReady}
          readOnly={readOnly}
        />
        
        {/* Edit Overlay - only show when on the original sheet */}
        {editingCell && editPosition && !isOnDifferentSheet && (
          <EditOverlay
            ref={editOverlayRef}
            value={editValue}
            onChange={setEditValue}
            onCommit={commitEdit}
            onCancel={cancelEdit}
            x={editPosition.x}
            y={editPosition.y}
            width={editPosition.width}
            height={editPosition.height}
            isEditingFormula={isEditingFormula}
            cellFormat={editingCellFormat}
            dateSystem={dateSystemOf(workbook)}
            interceptKeyDown={formulaAssist.onKeyDown}
            onSelectionChange={setCaret}
          />
        )}

        {/* Formula autocomplete / parameter help, anchored below the editor */}
        {editingCell && editPosition && !isOnDifferentSheet && formulaAssist.mode === 'autocomplete' && (
          <FormulaAutocomplete
            suggestions={formulaAssist.suggestions}
            highlightedIndex={formulaAssist.highlightedIndex}
            top={editPosition.y + editPosition.height}
            left={editPosition.x}
            onHover={formulaAssist.setHighlightedIndex}
            onPick={formulaAssist.accept}
          />
        )}
        {editingCell &&
          editPosition &&
          !isOnDifferentSheet &&
          formulaAssist.mode === 'signature' &&
          formulaAssist.signature && (
            <FormulaSignatureHint
              doc={formulaAssist.signature.doc}
              activeArg={formulaAssist.signature.activeArg}
              top={editPosition.y + editPosition.height}
              left={editPosition.x}
            />
          )}
        
        </div>

        {/* Floating Formula Input - shown when editing formula on a different sheet */}
        {isEditingFormula && isOnDifferentSheet && editingCell && floatingInputPos && (
          <div
            className="floating-formula-input"
            style={{
              position: 'absolute',
              top: floatingInputPos.y,
              left: floatingInputPos.x,
              width: 280,
              zIndex: 1000,
              background: 'rgba(255, 255, 255, 0.98)',
              backdropFilter: 'blur(20px)',
              WebkitBackdropFilter: 'blur(20px)',
              border: '1px solid rgba(99, 102, 241, 0.35)',
              borderRadius: '12px',
              boxShadow:
                '0 10px 15px -3px rgba(15, 23, 42, 0.1), 0 20px 25px -5px rgba(15, 23, 42, 0.08), 0 0 0 1px rgba(15, 23, 42, 0.04)',
              overflow: 'hidden',
              fontFamily: '"Inter", "SF Pro Display", -apple-system, BlinkMacSystemFont, sans-serif',
            }}
          >
            {/* Drag handle */}
            <div
              onMouseDown={handleFloatingDragStart}
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                padding: '7px 12px',
                background: 'linear-gradient(135deg, #6366f1 0%, #818cf8 100%)',
                color: '#ffffff',
                cursor: isDragging ? 'grabbing' : 'grab',
                fontSize: '12px',
                fontWeight: 600,
                userSelect: 'none',
              }}
            >
              <span>
                {(() => {
                  const originalSheet = workbook.getSheet(originalEditingSheetId!);
                  return originalSheet?.name || 'Sheet';
                })()}!{columnIndexToLabel(editingCell.col)}{editingCell.row + 1}
              </span>
              <span style={{ opacity: 0.85, fontSize: '10px', fontWeight: 500 }}>⋮⋮ drag</span>
            </div>

            {/* Input area */}
            <div style={{ padding: '10px' }}>
              <input
                ref={floatingInputRef}
                type="text"
                value={editValue}
                onChange={(e) => {
                  lastInsertRef.current = null;
                  setEditValue(e.target.value);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    lastInsertRef.current = null;
                    commitEdit(e.currentTarget.value);
                    if (originalEditingSheetId) {
                      workbook.setActiveSheet(originalEditingSheetId);
                      setDimensionVersion(v => v + 1);
                    }
                  } else if (e.key === 'Escape') {
                    e.preventDefault();
                    lastInsertRef.current = null;
                    cancelEdit();
                    if (originalEditingSheetId) {
                      workbook.setActiveSheet(originalEditingSheetId);
                      setDimensionVersion(v => v + 1);
                    }
                  }
                }}
                onBlur={(e) => {
                  const relatedTarget = e.relatedTarget as HTMLElement;
                  if (relatedTarget?.tagName === 'CANVAS') {
                    setTimeout(() => {
                      if (floatingInputRef.current && isEditingFormula) {
                        floatingInputRef.current.focus();
                      }
                    }, 10);
                    return;
                  }
                  if (relatedTarget?.closest?.('.floating-formula-input')) {
                    return;
                  }
                }}
                onClick={(e) => e.stopPropagation()}
                onMouseDown={(e) => e.stopPropagation()}
                style={{
                  width: '100%',
                  border: '1px solid #6366f1',
                  borderRadius: '8px',
                  padding: '7px 10px',
                  fontSize: '13px',
                  outline: 'none',
                  boxSizing: 'border-box',
                  color: '#1e293b',
                  fontFamily: 'inherit',
                  boxShadow: '0 0 0 3px rgba(99, 102, 241, 0.12)',
                }}
                autoFocus
              />
              <div style={{ fontSize: '10px', color: '#94a3b8', marginTop: '6px' }}>
                Click cells to add. Enter ✓ | Esc ✗
              </div>
            </div>
          </div>
        )}
      </div>

      {/* The filter has more rows than the editor checks (always in the page, so a screen reader hears it when it appears) */}
      <FilterLimitNotice text={filterLimitNotice(workbook.getSheet())} />

      {/* What a data validation did that was not asked for (cells of a paste that were not written, a rule too big to check), and the question it asks about an entry it does not allow */}
      <DataValidationNotice text={dvEntry.notice} onDismiss={() => dvEntry.tell(undefined)} />
      {dvEntry.ask !== undefined && <DataValidationAlert ask={dvEntry.ask} onOutcome={dvEntry.answer} />}

      {/* What the workbook keeps as written and the editor does not show (drawings, pivot tables, page setup...): a button that lists it */}
      <PreservedContentNotice content={workbook.getPreservedContent()} activeSheetId={workbook.activeSheetId} />

      {/* The link of the selected cell, where it goes and a button that follows it */}
      {links.link !== undefined && !editingCell && <LinkBar link={links.link} message={links.message} idBase={`link-bar-${linkBarId}`} onFollow={links.follow} />}

      {/* Sheet Tabs */}
      <div style={{ 
        position: 'absolute', 
        bottom: '28px', 
        left: 0, 
        right: 0, 
        zIndex: 10 
      }}>
        <SheetTabs
          onSheetSelect={(sheetId) => {
            workbook.setActiveSheet(sheetId);
            setDimensionVersion(v => v + 1);
          }}
          readOnly={readOnly}
        />
      </div>

      {/* Comments panel — floating drawer above the sheet tabs */}
      {!readOnly && showComments && (
        <div
          style={{
            position: 'absolute',
            top: toolbarHeight + formulaBarHeight,
            right: 0,
            bottom: 66,
            width: 320,
            zIndex: 30,
          }}
        >
          <CommentsPanel activeCell={activeCell} onClose={() => { setShowComments(false); focusGridCanvas(canvasGridRef.current); }} />
        </div>
      )}

      {/* Cell Context Menu */}
      {contextMenu && contextMenu.type === 'cell' && (
        <ContextMenu
          x={contextMenu.x}
          y={contextMenu.y}
          onClose={handleContextMenuClose}
          onCopy={() => {
            clipboardHandlersRef.current?.copy();
            handleContextMenuClose();
          }}
          onPaste={() => {
            clipboardHandlersRef.current?.paste(contextMenu.cell);
            handleContextMenuClose();
          }}
          onCut={() => {
            clipboardHandlersRef.current?.cut();
            handleContextMenuClose();
          }}
          onDelete={() => {
            const selection = workbook.getSelection();
            if (selection.ranges.length > 0) {
              // Use batch to record single history entry for all deletions
              workbook.batch(() => {
                selection.ranges.forEach((range) => {
                  const minRow = Math.min(range.startRow, range.endRow);
                  const maxRow = Math.max(range.startRow, range.endRow);
                  const minCol = Math.min(range.startCol, range.endCol);
                  const maxCol = Math.max(range.startCol, range.endCol);
                  for (let r = minRow; r <= maxRow; r++) {
                    for (let c = minCol; c <= maxCol; c++) {
                      workbook.setCellValue(undefined, r, c, null);
                    }
                  }
                });
              });
              setDimensionVersion(v => v + 1);
            }
            handleContextMenuClose();
          }}
          onInsertRow={() => {
            const selection = workbook.getSelection();
            if (selection.ranges.length > 0) {
              workbook.recordHistory();
              const range = selection.ranges[0];
              const targetRow = Math.min(range.startRow, range.endRow);
              const sheet = workbook.getSheet();
              sheet.insertRows(targetRow, 1);
              setDimensionVersion(v => v + 1);
            }
            handleContextMenuClose();
          }}
          onInsertRowBelow={() => {
            const selection = workbook.getSelection();
            if (selection.ranges.length > 0) {
              workbook.recordHistory();
              const range = selection.ranges[0];
              const maxRow = Math.max(range.startRow, range.endRow);
              const sheet = workbook.getSheet();
              sheet.insertRows(maxRow + 1, 1);
              setDimensionVersion(v => v + 1);
            }
            handleContextMenuClose();
          }}
          onInsertColumn={() => {
            const selection = workbook.getSelection();
            if (selection.ranges.length > 0) {
              workbook.recordHistory();
              const range = selection.ranges[0];
              const targetCol = Math.min(range.startCol, range.endCol);
              const sheet = workbook.getSheet();
              sheet.insertCols(targetCol, 1);
              setDimensionVersion(v => v + 1);
            }
            handleContextMenuClose();
          }}
          onInsertColumnRight={() => {
            const selection = workbook.getSelection();
            if (selection.ranges.length > 0) {
              workbook.recordHistory();
              const range = selection.ranges[0];
              const maxCol = Math.max(range.startCol, range.endCol);
              const sheet = workbook.getSheet();
              sheet.insertCols(maxCol + 1, 1);
              setDimensionVersion(v => v + 1);
            }
            handleContextMenuClose();
          }}
          onDeleteRow={() => {
            const selection = workbook.getSelection();
            if (selection.ranges.length > 0) {
              workbook.recordHistory();
              const range = selection.ranges[0];
              const minRow = Math.min(range.startRow, range.endRow);
              const maxRow = Math.max(range.startRow, range.endRow);
              const sheet = workbook.getSheet();
              sheet.deleteRows(minRow, maxRow - minRow + 1);
              setDimensionVersion(v => v + 1);
            }
            handleContextMenuClose();
          }}
          onDeleteColumn={() => {
            const selection = workbook.getSelection();
            if (selection.ranges.length > 0) {
              workbook.recordHistory();
              const range = selection.ranges[0];
              const minCol = Math.min(range.startCol, range.endCol);
              const maxCol = Math.max(range.startCol, range.endCol);
              const sheet = workbook.getSheet();
              sheet.deleteCols(minCol, maxCol - minCol + 1);
              setDimensionVersion(v => v + 1);
            }
            handleContextMenuClose();
          }}
          onFormat={() => {
            // Get current format from selection
            const selection = workbook.getSelection();
            let currentFormat: CellFormat | undefined;
            let sampleValue = 1234.56;

            if (selection.ranges.length > 0) {
              // Get format from first cell in selection
              const range = selection.ranges[0];
              const cell = workbook.getCell(undefined, range.startRow, range.startCol);
              const formatPool = workbook.getFormatPool();
              currentFormat = cell?.formatId ? formatPool.get(cell.formatId) : undefined;

              // Get sample value from first cell
              if (cell?.value && typeof cell.value === 'number') {
                sampleValue = cell.value;
              }
            }

            setFormatModal({
              isOpen: true,
              currentFormat,
              sampleValue,
            });
            handleContextMenuClose();
          }}
          onComment={() => {
            setActiveCell(contextMenu.cell);
            setShowComments(true);
            handleContextMenuClose();
          }}
        />
      )}

      {/* Column Header Context Menu */}
      {contextMenu && contextMenu.type === 'column' && (
        <HeaderContextMenu
          x={contextMenu.x}
          y={contextMenu.y}
          type="column"
          onClose={handleContextMenuClose}
          isHidden={workbook.getSheet().isColHidden(contextMenu.index)}
          hasHiddenAdjacent={
            (contextMenu.index > 0 && workbook.getSheet().isColHidden(contextMenu.index - 1)) ||
            (contextMenu.index < workbook.getSheet().colCount - 1 && workbook.getSheet().isColHidden(contextMenu.index + 1))
          }
          onHide={() => {
            workbook.recordHistory();
            workbook.getSheet().hideCol(contextMenu.index);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
          onShow={() => {
            workbook.recordHistory();
            workbook.getSheet().showCol(contextMenu.index);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
          onUnhideAdjacent={() => {
            workbook.recordHistory();
            const sheet = workbook.getSheet();
            // Unhide columns around the selected column
            const startCol = Math.max(0, contextMenu.index - 1);
            const endCol = Math.min(sheet.colCount - 1, contextMenu.index + 1);
            sheet.showColsInRange(startCol, endCol);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
          onInsert={() => {
            workbook.recordHistory();
            workbook.getSheet().insertCols(contextMenu.index, 1);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
          onDelete={() => {
            workbook.recordHistory();
            workbook.getSheet().deleteCols(contextMenu.index, 1);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
          onSortAsc={() => {
            handleSortColumnByDirection(contextMenu.index, 'asc');
            handleContextMenuClose();
          }}
          onSortDesc={() => {
            handleSortColumnByDirection(contextMenu.index, 'desc');
            handleContextMenuClose();
          }}
          onFilter={() => {
            const sheet = workbook.getSheet();
            const existingFilter = sheet.getFilters().get(contextMenu.index);
            setFilterModal({
              isOpen: true,
              column: contextMenu.index,
              existingFilter,
            });
            handleContextMenuClose();
          }}
        />
      )}

      {/* Row Header Context Menu */}
      {contextMenu && contextMenu.type === 'row' && (
        <HeaderContextMenu
          x={contextMenu.x}
          y={contextMenu.y}
          type="row"
          onClose={handleContextMenuClose}
          isHidden={workbook.getSheet().isRowHidden(contextMenu.index)}
          hasHiddenAdjacent={
            (contextMenu.index > 0 && workbook.getSheet().isRowHidden(contextMenu.index - 1)) ||
            (contextMenu.index < workbook.getSheet().rowCount - 1 && workbook.getSheet().isRowHidden(contextMenu.index + 1))
          }
          onHide={() => {
            workbook.recordHistory();
            workbook.getSheet().hideRow(contextMenu.index);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
          onShow={() => {
            workbook.recordHistory();
            workbook.getSheet().showRow(contextMenu.index);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
          onUnhideAdjacent={() => {
            workbook.recordHistory();
            const sheet = workbook.getSheet();
            // Unhide rows around the selected row
            const startRow = Math.max(0, contextMenu.index - 1);
            const endRow = Math.min(sheet.rowCount - 1, contextMenu.index + 1);
            sheet.showRowsInRange(startRow, endRow);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
          onInsert={() => {
            workbook.recordHistory();
            workbook.getSheet().insertRows(contextMenu.index, 1);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
          onDelete={() => {
            workbook.recordHistory();
            workbook.getSheet().deleteRows(contextMenu.index, 1);
            setDimensionVersion(v => v + 1);
            handleContextMenuClose();
          }}
        />
      )}

      {/* Filter Modal */}
      {filterModal && (
        <FilterModal
          isOpen={filterModal.isOpen}
          sheet={workbook.getSheet()}
          column={filterModal.column}
          existingFilter={filterModal.existingFilter}
          display={filterDisplayOf(workbook)}
          onClose={() => setFilterModal(null)}
          onApply={(filter) => {
            workbook.setFilter(filter.column, filter);
            setDimensionVersion(v => v + 1);
            setFilterModal(null);
          }}
          onClear={() => {
            workbook.clearFilter(filterModal.column);
            setDimensionVersion(v => v + 1);
            setFilterModal(null);
          }}
        />
      )}

      {/* Format Cells Modal */}
      {formatModal && (
        <FormatCellsModal
          isOpen={formatModal.isOpen}
          currentFormat={formatModal.currentFormat}
          sampleValue={formatModal.sampleValue}
          dateSystem={dateSystemOf(workbook)}
          onClose={() => setFormatModal(null)}
          onApply={(format) => {
            applyFormatToSelection(format);
            setFormatModal(null);
          }}
        />
      )}

      {/* Find & Replace */}
      {findReplace.isOpen && (
        <FindReplaceModal
          query={findReplace.query}
          replacement={findReplace.replacement}
          matchCase={findReplace.matchCase}
          wholeCell={findReplace.wholeCell}
          searchFormulas={findReplace.searchFormulas}
          matchCount={findReplaceMatches.length}
          activeMatchIndex={activeMatchIndex}
          onChange={handleFindReplaceChange}
          onFindNext={handleFindNext}
          onFindPrev={handleFindPrev}
          onReplace={handleReplace}
          onReplaceAll={handleReplaceAll}
          onClose={handleCloseFindReplace}
        />
      )}
      {nameManager && <NameManagerModal workbook={workbook} initialReference={nameManager.reference} readOnly={readOnly} onClose={() => { setNameManager(null); setDimensionVersion((v) => v + 1); focusGridCanvas(canvasGridRef.current); }} />}
      {importDialog}
      {/* While a file opens (always in the page, so a screen reader hears it when it appears) */}
      <ImportProgressPanel store={openingStore} onCancel={handleCancelOpen} />
    </div>
  );
});

export default WorkbookCanvas;

