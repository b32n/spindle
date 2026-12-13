# React Components Reference

The sheets package provides a comprehensive set of React components for building spreadsheet interfaces.

## Core Components

### WorkbookCanvas

The main spreadsheet component that orchestrates all UI elements.

```typescript
interface WorkbookCanvasProps {
  className?: string;
  style?: React.CSSProperties;
  width?: number;
  height?: number;
  rowHeight?: number;
  colWidth?: number;
  readOnly?: boolean;          // disables all editing and hides the toolbar
  fileActions?: boolean;       // show Open (.xlsx/.csv/.tsv) and Download (XLSX, CSV, TSV) in the toolbar; default false
  exportFormats?: SheetsExportFormat[];   // formats offered by Download: 'xlsx' | 'csv' | 'csv-semicolon' | 'csv-quoted' | 'tsv'; default all five
  fileName?: string;           // base name for downloads; default: the workbook name
  importLimits?: Partial<ImportLimits>;  // XLSX reader limits over the defaults (see documentation/import-loss.md)
  maxArrayCells?: number;      // most cells the array formulas of one sheet may cover when an .xlsx opens; default 1,000,000
  maxStyles?: number;          // most distinct cell formats (and number formats) an .xlsx import keeps; default 65,536
  onFileOpened?: (info: { fileName: string; warnings: string[]; loss: ImportLossReport }) => void;
  onExportWarning?: (message: string) => void;  // what a downloaded .xlsx left out or changed (a formula over 8,192 characters written as its value: `xlsx.package.sizeLimit`, the sheet and the cell; a spilled array result over the export's caps); the editor shows nothing itself, and neither the demo nor the website set it
  onFileError?: (error: Error, action: 'open' | 'download') => void;
}

export const WorkbookCanvas = memo(function WorkbookCanvas(props: WorkbookCanvasProps) {
  // Main component logic
});
```

**Features:**
- Layout management for toolbar, formula bar, canvas, and sheet tabs
- State coordination between all sub-components
- Event handling and propagation
- Modal dialog management
- Clipboard operations
- Cell editing workflow

**Layout Structure:**
```jsx
<div className="workbook-canvas">
  <Toolbar />
  <FormulaBar />
  <div className="canvas-area">
    <CanvasGrid />
    <EditOverlay /> {/* When editing */}
  </div>
  <SheetTabs />
  {/* Modal dialogs */}
</div>
```

### CanvasGrid

Low-level canvas-based grid component that handles rendering and interaction.

```typescript
interface CanvasGridProps {
  width: number;
  height: number;
  rowHeight?: number;
  colWidth?: number;
  activeCell?: CellPosition | null;
  onActiveCellChange?: (cell: CellPosition | null) => void;
  onCellEdit?: (cell: CellPosition, value: string) => void;
  onSelectionChange?: (selection: Selection) => void;
  onScroll?: (scrollTop: number, scrollLeft: number) => void;
  dimensionVersion?: number;
  editValue?: string;
  onInsertCellReference?: (reference: string) => void;
  isEditingFormula?: boolean;
  editingCell?: CellPosition | null;
  onContextMenu?: (menu: ContextMenuType) => void;
  onClipboardReady?: (handlers: ClipboardHandlers) => void;
}

export const CanvasGrid = memo(function CanvasGrid(props: CanvasGridProps) {
  // Canvas rendering and interaction logic
});
```

**Features:**
- Canvas rendering integration
- Mouse event handling (click, double-click, drag)
- Keyboard navigation
- Scroll management
- Hit testing for mouse coordinates
- Formula range highlighting
- Context menu triggering
- Conditional formats (S17): `useCfPainter(workbook, sheet)` gives the grid the painter of the sheet's rules (`workbook.getCfPainter`: it resolves the format of the cells in view, read only, bounded per frame) and a version string that changes when what it gives could, so the canvas paints again; a sheet without rules has no painter, costs one undefined check, and does not render the grid again for the events of the workbook and its sheets (the hook renders again only when the sheet's rules appear or go, or the painter's version moves). The renderer lays the format over the cell's own style (fill or colour scale, data bar, icon, borders, number format). There is no toolbar control and no manager: the rules come from an opened file (`documentation/sheets/conditional-formatting.md`)
- Data validation (S18): `DataValidationOverlay` (inside `CanvasGrid`) shows the button and the listbox of the active cell's list and its prompt as DOM over the canvas (`dvDropdown.ts` is its logic as data: keys, window, type-ahead, where the cell is); `useDvEntry(workbook)` judges an entry typed in the cell editor or the formula bar (`dvEntry.ts`) and holds the question (`DataValidationAlert`, a modal alert dialog with the buttons of the rule's error style) until it is answered; `judgePasted` judges the text of a paste from outside the grid cell by cell, and `DataValidationNotice` tells what it left out and the rules that were too big to check. There is no toolbar control and no manager: the rules come from an opened file (`documentation/sheets/data-validation.md`)

**Canvas Integration:**
```typescript
const canvasRef = useRef<HTMLCanvasElement>(null);
const rendererRef = useRef<CanvasRenderer | null>(null);

// Initialize canvas renderer
useEffect(() => {
  rendererRef.current = new CanvasRenderer({
    canvas: canvasRef.current!,
    defaultRowHeight: rowHeight,
    defaultColWidth: colWidth,
  });
}, []);

// Update render state
useEffect(() => {
  const renderState: RenderState = {
    cells: sheet.cells,
    styles: workbook.stylePool.getAllStyles(),
    // ... other state
  };
  rendererRef.current?.updateRenderState(renderState);
}, [workbook, activeCell]);
```

### EditOverlay

DOM-based input overlay for cell editing positioned over the canvas.

```typescript
interface EditOverlayProps {
  cell: CellPosition;
  value: string;
  onChange: (value: string) => void;
  onCommit: (value: string) => void;
  onCancel: () => void;
  x: number;
  y: number;
  width: number;
  height: number;
  minWidth?: number;
  fontSize?: number;
  fontFamily?: string;
  isEditingFormula?: boolean;
  cellFormat?: CellFormat;
}

interface EditOverlayRef {
  insertAtCursor: (text: string, replaceExisting?: boolean) => void;
  getCursorPosition: () => number;
  focus: () => void;
}

export const EditOverlay = memo(forwardRef<EditOverlayRef, EditOverlayProps>(
  function EditOverlay(props, ref) {
    // DOM input overlay logic
  }
));
```

**Features:**
- Positioned DOM input over canvas cell
- Formula editing with syntax highlighting
- Cell reference insertion
- Keyboard navigation (Enter, Escape, Tab)
- Auto-sizing based on content
- Format-aware input (dates, numbers)

## UI Components

### Toolbar

Formatting and action toolbar at the top of the spreadsheet.

```typescript
interface ToolbarProps {
  // Text formatting
  onBold?: () => void;
  onItalic?: () => void;
  onUnderline?: () => void;
  onStrikethrough?: () => void;

  // Font properties
  onFontFamily?: (fontFamily: string) => void;
  onFontSize?: (fontSize: number) => void;
  onFontColor?: (color: string) => void;
  onBackgroundColor?: (color: string) => void;

  // Alignment
  onAlignLeft?: () => void;
  onAlignCenter?: () => void;
  onAlignRight?: () => void;
  onVerticalAlign?: (align: 'top' | 'middle' | 'bottom') => void;

  // Cell formatting
  onTextWrap?: () => void;
  onBorder?: (border: string) => void;
  onMergeCells?: () => void;
  onHyperlink?: (url: string) => void;

  // Data formatting
  onFormatCurrency?: () => void;
  onFormatPercentage?: () => void;
  onFormatNumber?: () => void;

  // History
  onUndo?: () => void;
  onRedo?: () => void;

  // Freeze panes
  onFreezeRows?: (rows: number) => void;
  onFreezeCols?: (cols: number) => void;
  onUnfreeze?: () => void;

  // Current selection state
  selectedFormat?: {
    bold?: boolean;
    italic?: boolean;
    fontFamily?: string;
    fontSize?: number;
    // ... other format properties
  };
  frozenRows?: number;
  frozenCols?: number;
}

export const Toolbar = memo(function Toolbar(props: ToolbarProps) {
  // Toolbar implementation
});
```

**Features:**
- Text formatting controls (bold, italic, underline)
- Font selection (family, size, color)
- Cell formatting (borders, background, alignment)
- Data formatting (currency, percentage, number)
- Freeze pane controls
- Undo/redo buttons
- Hyperlink insertion
- Merge cells functionality

**State Synchronization:**
The toolbar reflects the current selection's formatting and updates the workbook when controls are used.

### FormulaBar

Formula input bar that shows and allows editing of cell formulas/values.

```typescript
interface FormulaBarProps {
  activeCell: CellPosition | null;
  value?: string;
  onChange?: (value: string) => void;
  onCommit?: (value: string) => void;
  onCancel?: () => void;
  onFormulaChange?: (formula: string) => void;
}

export const FormulaBar = memo(function FormulaBar(props: FormulaBarProps) {
  // Formula bar implementation
});
```

**Features:**
- Displays current cell value or formula
- Allows direct editing of formulas
- Shows cell reference (e.g., "A1")
- Formula validation and syntax highlighting
- Integration with cell editing workflow

**Editing Workflow:**
```typescript
// When cell is selected, show its value/formula
useEffect(() => {
  if (activeCell) {
    const cell = workbook.getCell(activeCell.row, activeCell.col);
    const displayValue = cell?.formula || cell?.value?.toString() || '';
    setInputValue(displayValue);
  }
}, [activeCell]);

// When user edits in formula bar
const handleInputChange = (value: string) => {
  setInputValue(value);
  onFormulaChange?.(value);
};
```

**Saved-value note and theming:** next to a formula the engine cannot evaluate (a cached-only cell, see `documentation/import-loss.md`), the bar shows a short note that the value is the one saved in the file and is not updated when the cells it uses change. Its colours come from three CSS variables a host can set on the editor or any ancestor (for a dark theme, say):

| Variable | Default | Used for |
|---|---|---|
| `--spindle-note-fg` | `#92400e` | text |
| `--spindle-note-bg` | `#fef3c7` | background |
| `--spindle-note-border` | `#b45309` | 1px border |

The defaults give a text/background contrast of about 6.4:1 (at least 4.5:1 is required of the text; the border is about 4.5:1 against the background, 3:1 is required of it). A host's own pair should keep at least 4.5:1 for the text.

### SheetTabs

Sheet navigation and management component.

```typescript
interface SheetTabsProps {
  sheets?: Sheet[];
  activeSheetId?: string;
  onSheetSelect?: (sheetId: string) => void;
  onSheetRename?: (sheetId: string, newName: string) => void;
  onSheetAdd?: () => void;
  onSheetDelete?: (sheetId: string) => void;
}

export const SheetTabs = memo(function SheetTabs(props: SheetTabsProps) {
  // Sheet tabs implementation
});
```

**Features:**
- Visual sheet tabs with active sheet indication
- Sheet creation (+ button): the first unused `SheetN` over every sheet, hidden ones too (sheet names are unique without regard to case: `addSheet` suffixes a taken name with ` (2)`, `renameSheet` throws for one, and a load or a collaborator's change that repeats a name gives the later sheet of the order the suffix)
- Sheet deletion (the × on a tab; the last sheet with a tab cannot be deleted)
- Sheet renaming (double-click); a name another sheet has, in any case, is refused and the sheet keeps its name
- Hidden sheets have no tab (a `veryHidden` one is never listed); the right-click menu of a tab has **Hide** (not offered on the only tab) and **Unhide <name>** for each hidden sheet
- The sheet's tab colour is drawn as a bar along the bottom of its tab
- A zoom control (10 to 400 percent) at the end of the strip sets the active sheet's zoom; `WorkbookCanvas` lays the grid out at 1/zoom of its area and scales it by the page (the canvas is drawn at the zoomed pixel ratio, pointer positions are read in the grid's own pixels: `components/sheetView.ts`; the backing store is the size of the area on screen times the device ratio at every zoom, and its ratio is cut back only past 16 million pixels or 16384 on a side, the limits of the platforms: a 2560 x 1250 area at a device ratio of 2 keeps its ratio of 2)
- Drag and drop reordering (future feature)

**Sheet Management:**
```typescript
const handleSheetAdd = useCallback(() => {
  updateWorkbook(wb => {
    wb.addSheet(nextDefaultSheetName(wb.getSheetNames()));
  });
}, [updateWorkbook]);

const handleSheetDelete = useCallback((sheetId: string) => {
  updateWorkbook(wb => {
    wb.deleteSheet(sheetId);
  });
}, [updateWorkbook]);
```

## Context Menus

### ContextMenu

Right-click context menu for cells, rows, and columns.

```typescript
interface ContextMenuProps {
  x: number;
  y: number;
  onClose: () => void;

  // Clipboard operations
  onCopy?: () => void;
  onCut?: () => void;
  onPaste?: () => void;

  // Cell operations
  onDelete?: () => void;
  onClear?: () => void;

  // Row/Column operations
  onInsertRow?: () => void;
  onInsertRowBelow?: () => void;
  onInsertColumn?: () => void;
  onInsertColumnRight?: () => void;
  onDeleteRow?: () => void;
  onDeleteColumn?: () => void;

  // Formatting
  onFormat?: () => void;
}

export const ContextMenu = memo(function ContextMenu(props: ContextMenuProps) {
  // Context menu implementation
});
```

**Context-Aware Options:**
- **Cell context**: Copy, cut, paste, delete, clear, format
- **Row context**: Insert row above/below, delete row
- **Column context**: Insert column left/right, delete column

**Positioning:**
```typescript
const menuStyle: React.CSSProperties = {
  position: 'fixed',
  left: x,
  top: y,
  zIndex: 1000,
  // Ensure menu stays within viewport
  maxHeight: window.innerHeight - y - 10,
  overflowY: 'auto',
};
```

### HeaderContextMenu

Specialized context menu for row and column headers.

```typescript
interface HeaderContextMenuProps {
  type: 'row' | 'column';
  index: number;
  x: number;
  y: number;
  onClose: () => void;
  onDelete?: () => void;
  onInsert?: () => void;
  onResize?: (size: number) => void;
}

export const HeaderContextMenu = memo(function HeaderContextMenu(props: HeaderContextMenuProps) {
  // Header-specific context menu
});
```

**Features:**
- Row/column specific operations
- Resize options
- Insert/delete operations

## Modal Components

### LinkBar

Where the link of the selected cell goes (S10): the target, the tooltip and a button that follows it (`Open …` for an address, `Go to …` for a place in the workbook). It is a labelled group in the page, so a keyboard reaches it with Tab and a screen reader names it; the tooltip is text, not a hover. A message that follows a failed jump (a sheet or name that is not there) is a `role="status"` region. The same link is followed from the grid with Alt+Enter or Ctrl/Cmd+click (`linkActions.ts`: `followCellLink`, `followLinkFromKey`, `isLinkClick`, and `useLinkFollow`). An external link opens through an anchor with `rel="noopener noreferrer"` (`target="_blank"` for http and https); only `http`, `https`, `mailto` and `tel` addresses ever reach it. A linked cell is drawn blue and underlined unless its own style sets a colour or a decoration.

### FilterModal

Advanced filtering dialog for columns.

```typescript
interface FilterModalProps {
  isOpen: boolean;
  sheet: Sheet;
  column: number;
  existingFilter?: ColumnFilter;
  onClose: () => void;
  onApply: (filter: ColumnFilter) => void;
  onClear: () => void;
}

export const FilterModal = memo(function FilterModal(props: FilterModalProps) {
  // Filter modal implementation
});
```

**Features:**
- Filter by condition (equals, contains, greater than, etc.)
- Custom value lists
- Date range filtering
- Number range filtering
- Text pattern matching

**Filter Types:**
```typescript
const TEXT_FILTER_OPTIONS = [
  { value: 'equals', label: 'Equals' },
  { value: 'contains', label: 'Contains' },
  { value: 'startsWith', label: 'Starts with' },
  // ... more options
];

const NUMBER_FILTER_OPTIONS = [
  { value: 'greaterThan', label: 'Greater than' },
  { value: 'lessThan', label: 'Less than' },
  { value: 'between', label: 'Between' },
  // ... more options
];
```

### FormatCellsModal

Cell formatting dialog.

```typescript
interface FormatCellsModalProps {
  isOpen: boolean;
  currentFormat?: CellFormat;
  sampleValue?: number;
  onClose: () => void;
  onApply: (format: CellFormat) => void;
}

export const FormatCellsModal = memo(function FormatCellsModal(props: FormatCellsModalProps) {
  // Format cells modal implementation
});
```

**Features:**
- Number formatting (decimal places, separators)
- Currency formatting (symbol, position)
- Date/time formatting patterns
- Custom format strings
- Preview of formatted values

### HyperlinkModal

Hyperlink insertion dialog.

```typescript
interface HyperlinkModalProps {
  isOpen: boolean;
  initialUrl?: string;
  onClose: () => void;
  onApply: (url: string, text?: string) => void;
}

export const HyperlinkModal = memo(function HyperlinkModal(props: HyperlinkModalProps) {
  // Hyperlink modal implementation
});
```

**Features:**
- URL validation
- Link text customization
- Preview of hyperlink
- Edit existing hyperlinks

### CommentsPanel (S9 keyboard and names)

The comments panel (toolbar button, the cell's context menu, or **Shift+F2 on the grid**, which works at any width of the window: below about 1,900 px the toolbar button is in the "More tools" menu, which Tab does not enter; Shift+F2 again puts the keyboard in the panel when it is open; `openCommentsFromKey`; the Comments button's tooltip names the chord, as the app has no shortcut list or help; the chord is ignored while a cell or the formula bar is being edited, because the focus moving to the panel would end the edit (an input commits on blur) and a key for comments must not do that: press Escape or Enter first) is a labelled region (`role="complementary"`, "Comments"): the "This cell" / "All" and the Open / Resolved / All choices are groups of buttons with `aria-pressed`, each thread is an `article` named by `threadLabel` ("Comment thread on C4, 2 comments, resolved, started by Reviewer One"), the icon buttons have names (`Close comments`, `Resolve thread`, `Reopen thread`, `Delete thread`, `Delete comment by Ann`), the delete button of a comment is shown while it has the focus, Escape closes the panel (unless the @-mention list used it) and the grid gets the keyboard back. A thread draws its first 50 comments and a "Show 50 more comments" button (a native button, so the keyboard reaches it) adds a page at a time (`visibleComments`: a thread can hold thousands). A comment with no date (a note of a file) shows no time. The words are in `commentsPanelText.ts`, tested directly; imported notes and threads are the editor's `threads` (`WorkbookImpl.importThreads`).

### NameManagerModal

The name manager (defined names, S8): a listbox of the names (hidden ones are kept but not listed), with New, Edit, Delete and Close, and a form (name, scope, refers
to, comment). Opened by the toolbar's Name manager button (`onNameManager`) or Ctrl/Cmd+F3, on the New form with the selection as the reference. Keyboard: arrows, Home and
End move in the list, Enter edits, Delete deletes, Enter in the form saves, Escape leaves the form and then closes the dialog, Tab stays inside; the dialog stops every key
from reaching the grid's shortcuts, and closing it gives the keyboard back to the grid (`focusGridCanvas`: typing then edits the selected cell). The page holds at most 200 rows (`MAX_NAME_ROWS`): with more than eight names a filter box (words, any case, in the name, definition, comment or sheet) narrows the list and a status line says how many names there are; the list is made again only when a name changes, never on a keystroke in the form or the filter. A name kept as text only shows `not calculated` (with the reason on hover) and can be renamed or commented; changing its definition is checked like a new one. A refused save is an `alert` tied to the field (`aria-invalid`, `aria-describedby`). What it does is in `nameManager.ts` (`nameRows`,
`saveName`, `removeName`, `selectionReference`). The name box (in `FormulaBar`) shows the name of exactly the selected block, as Excel does; it is not an input yet.

## Utility Components

### FormulaReferenceOverlay

Shows cell references when editing formulas.

```typescript
interface FormulaReferenceOverlayProps {
  ranges: FormulaRangeHighlight[];
  viewport: Viewport;
  // ... positioning props
}

export const FormulaReferenceOverlay = memo(function FormulaReferenceOverlay(props: FormulaReferenceOverlayProps) {
  // Formula reference highlighting
});
```

**Features:**
- Visual highlighting of referenced ranges
- Color-coded reference groups
- Dynamic updates during formula editing

## Component Architecture Patterns

### Memoization

All components use `React.memo` for performance:

```typescript
export const WorkbookCanvas = memo(function WorkbookCanvas(props) {
  // Component logic
});
```

### Context Usage

Components access workbook state through context:

```typescript
const { workbook, updateWorkbook } = useWorkbook();

// Read state
const sheets = workbook.sheets;

// Update state
updateWorkbook(wb => {
  wb.setCellValue(undefined, row, col, value);
});
```

### Ref-Based Communication

Performance-critical communication uses refs:

```typescript
const editOverlayRef = useRef<EditOverlayRef>(null);

// Direct method calls
editOverlayRef.current?.insertAtCursor(reference);
```

### Event-Driven Updates

Components subscribe to workbook events for reactive updates:

```typescript
useEffect(() => {
  const handleCellChange = () => {
    // Trigger re-render
    setUpdateTrigger(prev => prev + 1);
  };

  workbook.on('cellChange', handleCellChange);
  return () => workbook.off('cellChange', handleCellChange);
}, [workbook]);
```

The component library provides a complete, performant React interface for spreadsheet functionality with consistent patterns and comprehensive features.
