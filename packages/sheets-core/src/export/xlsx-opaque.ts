import type { ImportLossItem, SpreadsheetExportInput, SpreadsheetImportResult, SpreadsheetSheet, XlsxOpaqueDropped } from '@b32nio/spindle-shared/export/xlsx';
import type { OpaquePart } from '@b32nio/spindle-shared/opaque';
import { anchorSheetOpaque, resolveSheetOpaque } from '../opaque';
import type { SheetImpl } from '../sheet';
import type { WorkbookData } from '../types';
import type { WorkbookImpl } from '../workbook';

// ---------------------------------------------------------------------------
// Opaque content in the XLSX adapter (S15): what the reader kept goes into the workbook (the graph of parts, the bytes by hash, each sheet's elements
// anchored by id), and what the workbook keeps goes back to the writer, with the anchors at the places they are now. What the reader left out is turned
// into loss items here (`xlsx.package.invalidParts`).
// ---------------------------------------------------------------------------

/** The part of `WorkbookData` the kept content fills, from a read file; nothing when the file keeps none. */
export function opaqueOfResult(result: SpreadsheetImportResult): Pick<WorkbookData, 'opaque' | 'opaqueParts'> {
  const kept = result.opaque?.workbook;
  if (kept === undefined || (kept.parts.length === 0 && kept.fragments.length === 0 && kept.rels.length === 0)) return {};
  // (the reader always gives the bytes with the graph)
  return { opaque: kept, opaqueParts: result.opaqueParts as OpaquePart[] };
}

/** Give each sheet of a workbook just loaded from `result` the elements the file kept for it, anchored to its rows and columns. `sheetIds[i]` is the id of `result.sheets[i]`. */
export function anchorSheets(workbook: WorkbookImpl, sheetIds: readonly string[], result: SpreadsheetImportResult): void {
  result.sheets.forEach((sheet, i) => {
    if (sheet.opaque === undefined) return;
    const impl = workbook.getSheet(sheetIds[i]) as SheetImpl;
    impl.setOpaque(anchorSheetOpaque(impl, sheet.opaque));
  });
}

/** A sheet's kept content with its anchors where they are now, for the writer. */
export function opaqueOfSheet(sheet: SheetImpl): Pick<SpreadsheetSheet, 'opaque'> {
  return sheet.config.opaque === undefined ? {} : { opaque: resolveSheetOpaque(sheet, sheet.config.opaque) };
}

/** What the workbook keeps, for the writer (the elements of each sheet go with the sheets). */
export function opaqueOfWorkbook(workbook: WorkbookImpl): Pick<SpreadsheetExportInput, 'opaque' | 'opaqueParts'> {
  if (workbook.opaque === undefined && workbook.opaqueParts.size === 0) return {};
  return {
    opaque: { workbook: workbook.opaque ?? { parts: [], fragments: [], rels: [] } },
    opaqueParts: [...workbook.opaqueParts.values()],
  };
}

const REASONS: Record<XlsxOpaqueDropped['reason'], { label: string; effect: string }> = {
  invalid: {
    label: 'kept content left out because it is not valid',
    effect: 'lost: left out of the workbook (a part or element the file has that names something that is not in the package, an unsafe address, markup that is not well-formed, or a part two elements claim); it is not saved back',
  },
  'never-kept': {
    label: 'kept content left out because it needs a macro, ActiveX control or data connection',
    effect: 'lost: left out of the workbook (executable content and data connections are never kept, and what depends on them is not kept without them); it is not saved back',
  },
  orphan: {
    label: 'part(s) that no relationship names',
    effect: 'lost: not kept (a drawing, chart, image, table, pivot table, link, control or custom XML part that nothing in the workbook points at); it is not saved back',
  },
  conflict: {
    label: 'form controls and embedded objects left out because the sheet has notes',
    effect: 'lost: left out of the workbook (the sheet’s notes are written in the same legacy drawing as the controls, and the editor writes that drawing itself); they are not saved back',
  },
};

/** The first few places an item names. */
const MAX_WHERE = 5;

/** One loss item for each reason something kept was left out (`xlsx.package.invalidParts`): how many, and the first few places. */
export function opaqueDroppedItems(dropped: readonly XlsxOpaqueDropped[] | undefined): ImportLossItem[] {
  const items: ImportLossItem[] = [];
  for (const reason of Object.keys(REASONS) as Array<XlsxOpaqueDropped['reason']>) {
    const mine = (dropped ?? []).filter((d) => d.reason === reason);
    if (mine.length === 0) continue;
    const where: string[] = [];
    for (const d of mine) if (where.length < MAX_WHERE) where.push(`${d.what} of ${d.where}`);
    items.push({ id: 'xlsx.package.invalidParts', label: REASONS[reason].label, count: mine.reduce((n, d) => n + (d.count ?? 1), 0), where, effect: REASONS[reason].effect, state: 'lost' });
  }
  return items;
}
