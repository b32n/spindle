import type { Page } from '@playwright/test';

export interface DumpedCell {
  value: unknown;
  formula?: string;
  /** An imported formula the engine cannot evaluate: kept as the file's text and saved result (S4). */
  cachedOnly?: true;
  /** Extent of an array formula (S4). */
  arraySpan?: { rows: number; cols: number; spill?: true };
  style?: Record<string, unknown>;
  /** Number-format descriptor from the workbook format pool. */
  format?: Record<string, unknown>;
  /** The cell's link: an address, or `{ url | location, tooltip? }` (S10). */
  hyperlink?: string | { url?: string; location?: string; tooltip?: string };
}
/** The default format of a column or a row: its style (fill pattern, border styles and colours, ...) and number format, `undefined` when it has none (S6). */
export type DumpedLineFormat =
  { style?: Record<string, unknown>; format?: Record<string, unknown> } | undefined;
export interface DumpedSheet {
  name: string;
  /** A1-keyed cells that have a value, formula, style or format. */
  cells: Record<string, DumpedCell>;
  /** 0-based [startRow, startCol, endRow, endCol]. */
  merges: Array<[number, number, number, number]>;
  frozen: { rows: number; cols: number };
  colWidths: number[];
  /** The sheet's own default column width and row height; `undefined` when it uses the editor's (S6). */
  defaults: { colWidth?: number; rowHeight?: number };
  /** Default formats of the first `cols` columns and `rows` rows (S6). */
  colFormats: DumpedLineFormat[];
  rowFormats: DumpedLineFormat[];
  /** Sheet properties (S7): state, tab colour, zoom, grid lines, right-to-left and whether the workbook is in the 1904 date system; the defaults are `visible`, none, 100, true, false, false. */
  properties: {
    visibility: string;
    tabColor?: string;
    zoom: number;
    showGridLines: boolean;
    rtl: boolean;
    date1904: boolean;
  };
  /** The workbook's defined names (S8; the same list on every sheet): name, the name of the sheet it is local to, what it refers to. */
  names: Array<{ name: string; scope?: string; refersTo: string; hidden?: true; comment?: string }>;
  /** The sheet's filter (S10): its range as A1 text (header row first), the filtered columns with their criteria (a multi-select's values sorted), the sort order, and the rows hidden among the first `rows` (1-based): by hand or by the filters. */
  filter: {
    range?: string;
    incomplete?: true;
    columns: Array<{ column: string; criteria: unknown }>;
    sortOrder: Array<{ column: string; direction: string }>;
    sortRange?: string;
    hiddenRows: number[];
  };
  /** The conditional format rules (S17) where they are now, in the order the sheet holds them: the rule without its id, its stable-id ranges and its stable-id anchor (the cell it is at, as `[row, col]`, is `anchor`), a formula tree as `true`; absent when the sheet has none, so a dump of a file without is as before. */
  conditionalFormats?: Array<{
    ranges: Array<[number, number, number, number]>;
    anchor: [number, number];
    rule: Record<string, unknown>;
  }>;
  /** The data validation rules (S18) where they are now, in the order of their ids: the rule without its id, its ranges and the cell its formulas are relative to; and the attributes of the file's list when it has them. */
  dataValidations?: Array<{
    ranges: Array<[number, number, number, number]>;
    anchor: [number, number];
    rule: Record<string, unknown>;
  }>;
  dataValidationSettings?: Record<string, unknown>;
  /** The comment threads (S9) in the order the sheet holds them: A1 address of the cell, state, and each comment's author and text. */
  threads: Array<{ cell: string; status: string; comments: Array<[string, string]> }>;
}

/** Read every sheet of the demo's workbook (model, not pixels) for the first `rows` x `cols` cells. */
export async function dumpWorkbook(page: Page, rows = 12, cols = 8): Promise<DumpedSheet[]> {
  return page.evaluate(
    ([R, C]) => {
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const wb = (window as any).__spindle.workbook;
      const label = (c: number) => String.fromCharCode(65 + c);
      const lineOf = (line: { styleId?: string; formatId?: string } | undefined) =>
        line && {
          style: line.styleId ? wb.getStylePool().get(line.styleId) : undefined,
          format: line.formatId ? wb.getFormatPool().get(line.formatId) : undefined,
        };
      const { FilterManager } = (window as any).__spindle;
      const rangeText = (
        r: { startRow: number; startCol: number; endRow: number; endCol: number } | undefined
      ) => r && `${label(r.startCol)}${r.startRow + 1}:${label(r.endCol)}${r.endRow + 1}`;
      const data = wb.getData();
      const names = (data.names ?? []).map(
        (n: {
          name: string;
          scope?: string;
          refersTo: string;
          hidden?: true;
          comment?: string;
        }) => ({
          ...n,
          scope: n.scope === undefined ? undefined : wb.getSheet(n.scope).name,
        })
      );
      return data.sheets.map((sd: { id: string; name: string }) => {
        const sheet = wb.getSheet(sd.id);
        const cells: Record<string, DumpedCell> = {};
        for (let r = 0; r < R; r++) {
          for (let c = 0; c < C; c++) {
            const cell = wb.getCell(sd.id, r, c);
            if (!cell) continue;
            const out: DumpedCell = {
              value: wb.getCellCalculatedValue(sd.id, r, c) ?? cell.value ?? null,
            };
            if (cell.formula) out.formula = cell.formula;
            if (cell.cachedOnly) out.cachedOnly = true;
            if (cell.arraySpan) out.arraySpan = cell.arraySpan;
            if (cell.hyperlink) out.hyperlink = cell.hyperlink;
            if (cell.styleId) out.style = wb.getStylePool().get(cell.styleId);
            if (cell.formatId) out.format = wb.getFormatPool().get(cell.formatId);
            if (out.value !== null || out.formula || out.style || out.format || out.hyperlink)
              cells[`${label(c)}${r + 1}`] = out;
          }
        }
        return {
          name: sd.name,
          cells,
          merges: sheet
            .getMergedRegions()
            .map((m: { startRow: number; startCol: number; endRow: number; endCol: number }) => [
              m.startRow,
              m.startCol,
              m.endRow,
              m.endCol,
            ]),
          frozen: { rows: sheet.getFrozenRows(), cols: sheet.getFrozenCols() },
          colWidths: Array.from({ length: C }, (_, c) => sheet.getColWidth(c)),
          defaults: {
            colWidth: sheet.config.defaultColWidth,
            rowHeight: sheet.config.defaultRowHeight,
          },
          colFormats: Array.from({ length: C }, (_, c) => lineOf(sheet.getColFormat(c))),
          rowFormats: Array.from({ length: R }, (_, r) => lineOf(sheet.getRowFormat(r))),
          properties: {
            visibility: sheet.getVisibility(),
            tabColor: sheet.getTabColor(),
            zoom: sheet.getZoom(),
            showGridLines: sheet.getShowGridLines(),
            rtl: sheet.isRtl(),
            date1904: wb.date1904,
          },
          names,
          filter: (() => {
            const filters = sheet.getFilters();
            const hidden = FilterManager.getHiddenRows(sheet, filters, {
              formats: wb.getFormatPool(),
              dateSystem: wb.date1904 ? 1904 : 1900,
            });
            const af = sheet.getAutoFilter();
            return {
              range: rangeText(af?.range),
              ...(af?.incomplete ? { incomplete: true } : {}),
              columns: [...filters.entries()]
                .sort((a: [number, unknown], b: [number, unknown]) => a[0] - b[0])
                .map(
                  ([col, f]: [number, { criteria: { type: string; values?: Set<unknown> } }]) => ({
                    column: label(col),
                    criteria:
                      f.criteria.type === 'custom'
                        ? {
                            type: 'custom',
                            values: [...(f.criteria.values as Set<unknown>)].map(String).sort(),
                          }
                        : f.criteria,
                  })
                ),
              sortOrder: sheet.getSortOrder().map((o: { column: number; direction: string }) => ({
                column: label(o.column),
                direction: o.direction,
              })),
              sortRange: rangeText(sheet.getSortRegion()),
              hiddenRows: Array.from({ length: R }, (_, r) => r)
                .filter((r) => sheet.isRowHidden(r) || hidden.has(r))
                .map((r) => r + 1),
            };
          })(),
          ...(sheet.getConditionalFormats().length === 0
            ? {}
            : {
                conditionalFormats: sheet.getConditionalFormats().map(
                  ({
                    rule,
                    ranges,
                    anchor,
                  }: {
                    rule: { id: string; ranges: unknown; anchor?: unknown };
                    anchor: { row: number; col: number };
                    ranges: Array<{
                      startRow: number;
                      startCol: number;
                      endRow: number;
                      endCol: number;
                    }>;
                  }) => {
                    // (the anchor is the ids of a cell, which are not the same after a load: the cell it is at)
                    const { id: _id, ranges: _ranges, anchor: _anchor, ...rest } = rule;
                    return {
                      ranges: ranges.map((r) => [r.startRow, r.startCol, r.endRow, r.endCol]),
                      anchor: [anchor.row, anchor.col],
                      // (a tree of stable ids is not the same text after a load: only whether the engine has one)
                      rule: JSON.parse(JSON.stringify(rest, (k, v) => (k === 'ast' ? true : v))),
                    };
                  }
                ),
              }),
          ...(sheet.getDataValidations().length === 0
            ? {}
            : {
                dataValidations: sheet.getDataValidations().map(
                  ({
                    rule,
                    ranges,
                    anchor,
                  }: {
                    rule: { id: string; ranges: unknown; anchor?: unknown };
                    anchor: { row: number; col: number };
                    ranges: Array<{
                      startRow: number;
                      startCol: number;
                      endRow: number;
                      endCol: number;
                    }>;
                  }) => {
                    // (the anchor is the ids of a cell, which are not the same after a load: the cell it is at)
                    const { id: _id, ranges: _ranges, anchor: _anchor, ...rest } = rule;
                    return {
                      ranges: ranges.map((r) => [r.startRow, r.startCol, r.endRow, r.endCol]),
                      anchor: [anchor.row, anchor.col],
                      // (a tree of stable ids is not the same text after a load: only whether the engine has one)
                      rule: JSON.parse(JSON.stringify(rest, (k, v) => (k === 'ast' ? true : v))),
                    };
                  }
                ),
              }),
          ...(sheet.getDvSettings() === undefined
            ? {}
            : { dataValidationSettings: sheet.getDvSettings() }),
          threads: sheet.comments
            .getThreads()
            .map(
              (t: {
                anchor: { rowId: string; colId: string };
                status: string;
                comments: Array<{ authorName: string; body: string }>;
              }) => ({
                cell: `${label(sheet.getColIndex(t.anchor.colId))}${sheet.getRowIndex(t.anchor.rowId) + 1}`,
                status: t.status,
                comments: t.comments.map((c) => [c.authorName, c.body]),
              })
            ),
        };
      });
    },
    [rows, cols] as const
  );
}
