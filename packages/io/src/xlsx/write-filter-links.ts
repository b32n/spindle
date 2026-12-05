import type {
  SpreadsheetAutoFilter,
  SpreadsheetCell,
  SpreadsheetDateGroup,
  SpreadsheetFilterColumn,
  SpreadsheetMergedRange,
  SpreadsheetSheet,
  SpreadsheetSortState,
} from '@b32nio/spindle-shared/export/xlsx';
import { writableLink } from './links';
import { columnLetters, MAX_COL, MAX_ROW } from './read/cell-ref';
import { MAX_FILTER_TEXT, MAX_SORT_CONDITIONS } from './read/autofilter';
import { NOT_XML } from './xml';
import { REL_TYPE, type Relationships } from './write/package';
import { int, validRange } from './write/overlap';
import { xmlAttr } from './write/xml';

// ---------------------------------------------------------------------------
// `autoFilter` (with its criteria and the sort of it), the sheet's `sortState` and `hyperlinks` (S10), made as children of the worksheet
// (the sheet writer puts them where ECMA-376 gives them, CT_Worksheet order). Everything is checked again, as the editor can hold what a peer or a hostile
// document put there: a range must be inside the sheet, a criteria must be one the format has with values in range, a link must pass the same
// check as on import (`writableLink`), and at most `MAX_LINKS` links are written per sheet (Excel's own limit). What cannot be written is
// left out and counted, so the file keeps to what the file format holds.
// ---------------------------------------------------------------------------

export const MAX_LINKS = 65_530;

/** What was left out, for the writer's warnings. */
export interface FilterLinkReport {
  /** Links not written (not valid, or past the limit). */
  links: number;
  /** Filter columns, sort conditions or whole filters not written. */
  filters: number;
  /** The first `MAX_NAMED_FILTERS` filter columns by an Excel 2010 icon set, not written: the sheet (as named in the file) and the column's header cell. */
  x14Icons: { sheet: string; ref: string; iconSet: string }[];
  /** How many filter columns by an Excel 2010 icon set were not written (the named ones and the rest). */
  x14IconsTotal: number;
}

/** The id the import reports a filter the editor cannot apply under, and the export's warning for a filter it cannot write starts with. */
export const AUTO_FILTER_ID = 'xlsx.autoFilter';
export const MAX_NAMED_FILTERS = 10;
/** The icon sets Excel 2010 added: the file format's base `iconFilter` (ST_IconSetType, 17 sets) does not have them, and the x14 `iconFilter` of Microsoft's schema (which does have them) has no `ext` container (uri, parent) on the box or in a fixture to write it in, so no column by one is written. */
const X14_ICON_SETS: ReadonlySet<string> = new Set(['3Stars', '3Triangles', '5Boxes']);

const refOf = (r: SpreadsheetMergedRange): string => `${columnLetters(r.startCol)}${r.startRow + 1}:${columnLetters(r.endCol)}${r.endRow + 1}`;

const OPERATORS: ReadonlySet<string> = new Set(['equal', 'lessThan', 'lessThanOrEqual', 'notEqual', 'greaterThanOrEqual', 'greaterThan']);
const GROUPS = ['year', 'month', 'day', 'hour', 'minute', 'second'] as const;
const FIELD_RANGE: Record<string, [number, number]> = { month: [1, 12], day: [1, 31], hour: [0, 23], minute: [0, 59], second: [0, 59] };

const textOk = (v: unknown): v is string => typeof v === 'string' && v.length <= MAX_FILTER_TEXT && !NOT_XML.test(v);

function dateGroupXml(g: SpreadsheetDateGroup): string | undefined {
  if (typeof g !== 'object' || g === null || !int(g.year, 1, 9999) || !GROUPS.includes(g.grouping)) return undefined;
  let out = `<dateGroupItem year="${g.year}"`;
  const upTo = GROUPS.indexOf(g.grouping);
  for (let i = 1; i <= upTo; i++) {
    const name = GROUPS[i] as 'month';
    const [min, max] = FIELD_RANGE[name];
    const v = g[name];
    if (!int(v, min, max)) return undefined;
    out += ` ${name}="${v}"`;
  }
  return `${out} dateTimeGrouping="${g.grouping}"/>`;
}

/** The `filterColumn` of one column, or `undefined` when its criteria cannot be written (a colour filter has no style to point to, and is not written). */
function columnXml(column: SpreadsheetFilterColumn, range: SpreadsheetMergedRange): string | undefined {
  if (typeof column !== 'object' || column === null || !int(column.column, range.startCol, range.endCol)) return undefined;
  const c = column.criteria;
  if (typeof c !== 'object' || c === null) return undefined;
  let inner: string | undefined;
  if (c.kind === 'values') {
    if (!Array.isArray(c.values) || !c.values.every(textOk)) return undefined;
    const groups = (c.dateGroups ?? []).map(dateGroupXml);
    if (groups.includes(undefined)) return undefined;
    inner = `<filters${c.blank === true ? ' blank="1"' : ''}>${c.values.map((v) => `<filter val="${xmlAttr(v)}"/>`).join('')}${groups.join('')}</filters>`;
  } else if (c.kind === 'custom') {
    if (!Array.isArray(c.items) || c.items.length < 1 || c.items.length > 2 || !c.items.every((i) => i && OPERATORS.has(i.operator) && textOk(i.value))) return undefined;
    inner = `<customFilters${c.and === true ? ' and="1"' : ''}>${c.items.map((i) => `<customFilter${i.operator === 'equal' ? '' : ` operator="${i.operator}"`} val="${xmlAttr(i.value)}"/>`).join('')}</customFilters>`;
  } else if (c.kind === 'top10') {
    if (typeof c.value !== 'number' || !Number.isFinite(c.value) || c.value <= 0) return undefined;
    inner = `<top10${c.top === false ? ' top="0"' : ''}${c.percent === true ? ' percent="1"' : ''} val="${c.value}"/>`;
  } else if (c.kind === 'dynamic') {
    if (typeof c.type !== 'string' || !/^(?:null|aboveAverage|belowAverage|tomorrow|today|yesterday|(?:next|this|last)(?:Week|Month|Quarter|Year)|yearToDate|Q[1-4]|M(?:[1-9]|1[0-2]))$/.test(c.type)) return undefined;
    const nums = [c.value, c.maxValue];
    if (nums.some((n) => n !== undefined && (typeof n !== 'number' || !Number.isFinite(n)))) return undefined;
    inner = `<dynamicFilter type="${c.type}"${c.value === undefined ? '' : ` val="${c.value}"`}${c.maxValue === undefined ? '' : ` maxVal="${c.maxValue}"`}/>`;
  } else if (c.kind === 'icon') {
    // the 17 sets of ST_IconSetType (the three of Excel 2010 are left out and reported by `filterXml`, never written into `iconFilter`)
    if (typeof c.iconSet !== 'string' || !/^(?:3(?:Arrows|ArrowsGray|Flags|TrafficLights1|TrafficLights2|Signs|Symbols|Symbols2)|4(?:Arrows|ArrowsGray|RedToBlack|Rating|TrafficLights)|5(?:Arrows|ArrowsGray|Rating|Quarters))$/.test(c.iconSet) || !int(c.iconId, 0, 4)) return undefined;
    inner = `<iconFilter iconSet="${c.iconSet}" iconId="${c.iconId}"/>`;
  }
  if (inner === undefined) return undefined;
  return `<filterColumn colId="${column.column - range.startCol}"${column.hiddenButton === true ? ' hiddenButton="1"' : ''}>${inner}</filterColumn>`;
}

/** The `sortState` for the conditions the editor keeps (by value), `undefined` when none can be written. `dropped` counts the others. */
function sortXml(sort: SpreadsheetSortState | undefined, dropped: { n: number }): string | undefined {
  if (sort === undefined || typeof sort !== 'object' || sort === null || !validRange(sort.range) || !Array.isArray(sort.conditions)) return undefined;
  // a sort across columns, by colour or icon or by a custom list needs parts the editor does not keep
  if (sort.columnSort === true) {
    dropped.n++;
    return undefined;
  }
  const out: string[] = [];
  for (const cond of sort.conditions.slice(0, MAX_SORT_CONDITIONS)) {
    if (!cond || cond.sortBy !== undefined || cond.customList === true || !int(cond.column, sort.range.startCol, sort.range.endCol)) {
      dropped.n++;
      continue;
    }
    const col = columnLetters(cond.column);
    out.push(`<sortCondition${cond.descending === true ? ' descending="1"' : ''} ref="${col}${sort.range.startRow + 1}:${col}${sort.range.endRow + 1}"/>`);
  }
  if (out.length === 0) return undefined;
  return `<sortState${sort.caseSensitive === true ? ' caseSensitive="1"' : ''} ref="${refOf(sort.range)}">${out.join('')}</sortState>`;
}

/** The `autoFilter` element (with the sort of its range inside) and the sheet-level `sortState`. */
export function filterXml(sheet: SpreadsheetSheet, report: FilterLinkReport, sheetName: string = sheet.name): { autoFilter?: string; sortState?: string } {
  const filter: SpreadsheetAutoFilter | undefined = sheet.autoFilter;
  const dropped = { n: 0 };
  let sort = sortXml(sheet.sortState, dropped);
  let autoFilter: string | undefined;
  if (filter !== undefined) {
    if (typeof filter !== 'object' || filter === null || !validRange(filter.range) || !Array.isArray(filter.columns)) report.filters++;
    else {
      const seen = new Set<number>();
      const columns: string[] = [];
      for (const column of filter.columns) {
        // a column by an icon set of Excel 2010: named in the warning (sheet and header cell), not written
        if (column?.criteria?.kind === 'icon' && X14_ICON_SETS.has(column.criteria.iconSet) && int(column.column, filter.range.startCol, filter.range.endCol)) {
          report.x14IconsTotal++;
          if (report.x14Icons.length < MAX_NAMED_FILTERS) report.x14Icons.push({ sheet: sheetName, ref: `${columnLetters(column.column)}${filter.range.startRow + 1}`, iconSet: column.criteria.iconSet });
          continue;
        }
        const xml = columnXml(column, filter.range);
        if (xml === undefined || seen.has(column.column)) report.filters++;
        else {
          seen.add(column.column);
          columns.push(xml);
        }
      }
      columns.sort((a, b) => Number(/colId="(\d+)"/.exec(a)?.[1]) - Number(/colId="(\d+)"/.exec(b)?.[1]));
      // the sort of the filter's range goes inside it: the range as it is, or its data rows (Excel's `sortState ref` leaves the header row out)
      const inside =
        sort !== undefined &&
        sheet.sortState !== undefined &&
        validRange(sheet.sortState.range) &&
        (refOf(sheet.sortState.range) === refOf(filter.range) || refOf(sheet.sortState.range) === refOf({ ...filter.range, startRow: filter.range.startRow + 1 }));
      autoFilter = `<autoFilter ref="${refOf(filter.range)}">${columns.join('')}${inside ? (sort as string) : ''}</autoFilter>`;
      if (inside) sort = undefined;
    }
  }
  report.filters += dropped.n;
  return { ...(autoFilter === undefined ? {} : { autoFilter }), ...(sort === undefined ? {} : { sortState: sort }) };
}

/** The links of a sheet that can be written: `[address of the cell, link]`, in row order, at most {@link MAX_LINKS}. */
export function linksOf(cells: ReadonlyMap<string, SpreadsheetCell>, report: FilterLinkReport): Array<{ ref: string; url?: string; location?: string; tooltip?: string }> {
  const found: Array<{ row: number; col: number; link: { url?: string; location?: string; tooltip?: string } }> = [];
  for (const [key, cell] of cells) {
    if (cell.hyperlink === undefined) continue;
    const i = key.indexOf(':');
    const row = Number(key.slice(0, i));
    const col = Number(key.slice(i + 1));
    const link = writableLink(cell.hyperlink);
    if (link === undefined || !int(row, 0, MAX_ROW - 1) || !int(col, 0, MAX_COL - 1)) report.links++;
    else found.push({ row, col, link });
  }
  found.sort((a, b) => a.row - b.row || a.col - b.col);
  if (found.length > MAX_LINKS) {
    report.links += found.length - MAX_LINKS;
    found.length = MAX_LINKS;
  }
  return found.map(({ row, col, link }) => ({ ref: `${columnLetters(col)}${row + 1}`, ...link }));
}

/**
 * The filter, the sort and the links of a sheet as the children of `worksheet` that hold them (`autoFilter`, `sortState`, `hyperlinks`),
 * and the relationships (`rels` of the sheet) the links name: one per distinct external address. The package writer puts each child where
 * ECMA-376 has it. Nothing is returned for a part the sheet does not have.
 */
export function filtersAndLinks(sheet: SpreadsheetSheet, rels: Relationships, report: FilterLinkReport, sheetName: string = sheet.name): { autoFilter?: string; sortState?: string; hyperlinks?: string } {
  const { autoFilter, sortState } = filterXml(sheet, report, sheetName);
  const links = linksOf(sheet.cells, report);
  const out: { autoFilter?: string; sortState?: string; hyperlinks?: string } = {};
  if (autoFilter !== undefined) out.autoFilter = autoFilter;
  if (sortState !== undefined) out.sortState = sortState;
  if (links.length > 0) {
    const ids = new Map<string, string>();
    const items = links.map((l) => {
      let id: string | undefined;
      if (l.url !== undefined) {
        id = ids.get(l.url);
        if (id === undefined) {
          id = rels.add(`${REL_TYPE}/hyperlink`, l.url, true);
          ids.set(l.url, id);
        }
      }
      return `<hyperlink ref="${l.ref}"${id === undefined ? '' : ` r:id="${id}"`}${l.location === undefined ? '' : ` location="${xmlAttr(l.location)}"`}${l.tooltip === undefined ? '' : ` tooltip="${xmlAttr(l.tooltip)}"`}/>`;
    });
    out.hyperlinks = `<hyperlinks>${items.join('')}</hyperlinks>`;
  }
  return out;
}

/** The writer's warnings about what could not be written. */
export function filterLinkWarnings(report: FilterLinkReport): string[] {
  const out: string[] = [];
  if (report.links > 0) out.push(`${report.links} hyperlink(s) were not written: an address other than http, https, mailto or tel, a location that is not valid, or more than ${MAX_LINKS} on a sheet.`);
  // a filter by an icon set of Excel 2010: each of the first few is named (id, sheet, header cell), the rest counted, every line with the id the import reports filters under
  for (const f of report.x14Icons) out.push(`${AUTO_FILTER_ID}: the filter by the icon set "${f.iconSet}" on the column with header cell ${f.ref} of the sheet "${f.sheet.slice(0, 64)}" was not written: the file format's iconFilter has no such set (it is one of Excel 2010) and no form for it in a filter is written; the rows it hid stay hidden.`);
  if (report.x14IconsTotal > report.x14Icons.length) out.push(`${AUTO_FILTER_ID}: ${report.x14IconsTotal - report.x14Icons.length} more filter(s) by an icon set of Excel 2010 were not written (the first ${report.x14Icons.length} are named above).`);
  if (report.filters > 0) out.push(`${report.filters} filter column(s) or sort condition(s) were not written (a colour filter, a sort by colour or by a custom list, or a setting the file format cannot hold).`);
  return out;
}
