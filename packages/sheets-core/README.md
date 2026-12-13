# @b32nio/spindle-sheets-core

Core spreadsheet engine for Spindle Sheets. Zero React dependencies.

## Features

- Sparse cell storage (Map-based)
- Range operations
- Formula dependency graph
- Style pooling for memory efficiency
- Event system with batching
- TypeScript strict mode

## Usage

```typescript
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';

const workbook = new WorkbookImpl('workbook_1', 'My Workbook');
const sheet = workbook.getSheet();

workbook.setCellValue(undefined, 0, 0, 'Hello');
workbook.setCellValue(undefined, 0, 1, 'World');
```

## Import / export (CSV, XLSX)

```typescript
import { exportToCSV, importFromCSV, exportToXlsx, importFromXlsx } from '@b32nio/spindle-sheets-core';

const csv = exportToCSV(workbook);                 // active sheet, or pass a sheet id
importFromCSV(csv, workbook.getSheet());           // into an existing sheet

const bytes = await exportToXlsx(workbook);        // Uint8Array (.xlsx), all sheets
// Replaces the workbook's entire contents with the file's.
const { warnings } = await importFromXlsx(bytes, workbook);
```

XLSX carries values, formulas, styles, number formats, merges, column widths,
row heights, hidden rows/columns, freeze panes, hyperlinks, conditional formatting and data validation (the rules and their
ranges and formulas follow inserts, deletes and sorts, and are written back; `Sheet.getConditionalFormats()` and
`Sheet.getDataValidations()` have them where they are now; `Workbook.getDvChecker()` judges an entry and offers a list); charts are drawn read only from their cached values. The format-level readers/writers
live in `@b32nio/spindle-shared/export/csv` and `@b32nio/spindle-io/xlsx` (a dependency of this package, loaded on first
Open/Download). Everything runs locally.

## Performance

- Cells are stored sparsely: only non-empty cells are kept
- Formulas recalculate through a dependency graph
- Cells share style objects through a style pool

These are design choices; no benchmark is published.

