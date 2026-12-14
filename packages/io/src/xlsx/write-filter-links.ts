import type {
  SpreadsheetAutoFilter,
  SpreadsheetCell,
  SpreadsheetDateGroup,
  SpreadsheetFilterColumn,
  SpreadsheetMergedRange,
  SpreadsheetSheet,
  SpreadsheetSortCondition,
  SpreadsheetSortState,
} from '@b32nio/spindle-shared/export/xlsx';
import { writableLink } from './links';
import { columnLetters, MAX_COL, MAX_ROW } from './read/cell-ref';
import { maxIconId, MAX_FILTER_TEXT, MAX_SORT_CONDITIONS, NS_MC } from './read/autofilter';
import { NOT_XML, NS_X14 } from './xml';
import { REL_TYPE, type Relationships } from './write/package';
import { int, validRange } from './write/overlap';
import { xmlAttr } from './write/xml';
import type { StyleTable } from './write/styles';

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
}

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

/** The 17 sets of ST_IconSetType, the only ones the base (ECMA-376) `iconFilter` may hold. */
const BASE_ICON_SET = /^(?:3(?:Arrows|ArrowsGray|Flags|TrafficLights1|TrafficLights2|Signs|Symbols|Symbols2)|4(?:Arrows|ArrowsGray|RedToBlack|Rating|TrafficLights)|5(?:Arrows|ArrowsGray|Rating|Quarters))$/;

/**
 * A filter by an icon set the base `iconFilter` does not have (`3Stars`, `3Triangles` and `5Boxes`, the sets Excel 2010 added, and `NoIcons`,
 * "No icon set": [MS-XLSX] ST_IconSetType (x14) lists them), in the form [MS-XLSX] 2.2.4 (Worksheet extensions) gives: the `filterColumn` holds an
 * `mc:AlternateContent` ([ISO/IEC 29500-3] 7.5) whose `mc:Choice` Requires the x14 namespace and holds the x14 `iconFilter` (2.4.29, CT_IconFilter),
 * and whose `mc:Fallback` holds `customFilters` (18.3.2.3), what a reader that does not know x14 uses. The Fallback is the writer's choice of
 * content (the specification names only the element): a comparison "not equal to the empty text". `NoIcons` is not a filter (CT_IconFilter: "If
 * iconSet is 'NoIcons', this value MUST be 0 and this record does not specify a filter and MUST be ignored."), so it is written as the Choice alone:
 * a Fallback would be a real filter for a reader that does not know x14 (the owner's ruling of 2026-12-05; `mc:Fallback` is optional in markup
 * compatibility, [ISO/IEC 29500-3] 7.5, and the schema check accepts a Choice alone). The namespaces are declared on the element,
 * so the sheet's root needs no change. Not saved by Excel; see `fixtures/xlsx/real-app-checks.md` (the `NoIcons` form is UNVERIFIED there).
 */
function x14IconFilter(iconSet: string, iconId: number): string {
  const choice = `<mc:Choice Requires="x14"><x14:iconFilter iconSet="${iconSet}" iconId="${iconId}"/></mc:Choice>`;
  const fallback = iconSet === 'NoIcons' ? '' : '<mc:Fallback><customFilters><customFilter operator="notEqual" val=""/></customFilters></mc:Fallback>';
  return `<mc:AlternateContent xmlns:mc="${NS_MC}" xmlns:x14="${NS_X14}">${choice}${fallback}</mc:AlternateContent>`;
}

const COLOUR = /^#[0-9a-fA-F]{6}$/;

/**
 * The `dxfId` of a differential format of one colour (the fill of a cell, or the colour of its font) for a colour filter or a sort by colour: `''` when the file named no colour (the
 * element is written without `dxfId`, which the schema allows: no style is made up), `undefined` when the colour is not one or the workbook holds `MAX_DXFS` already.
 */
function colourDxf(styles: StyleTable, color: unknown, fill: boolean): string | undefined {
  if (color === undefined) return '';
  if (typeof color !== 'string' || !COLOUR.test(color)) return undefined;
  const id = styles.addDxf({ style: fill ? { backgroundColor: color } : { fontColor: color } });
  return typeof id === 'number' ? ` dxfId="${id}"` : undefined;
}

/** The `filterColumn` of one column, or `undefined` when its criteria cannot be written. */
function columnXml(column: SpreadsheetFilterColumn, range: SpreadsheetMergedRange, styles: StyleTable): string | undefined {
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
  } else if (c.kind === 'color') {
    const dxf = colourDxf(styles, c.color, c.cellColor !== false);
    if (dxf === undefined) return undefined;
    inner = `<colorFilter${dxf}${c.cellColor === false ? ' cellColor="0"' : ''}/>`;
  } else if (c.kind === 'icon') {
    // only the ids a set has are written (the reader takes any unsigned int, as the schema types it)
    const last = typeof c.iconSet === 'string' ? maxIconId(c.iconSet) : undefined;
    if (last === undefined || !int(c.iconId, 0, last)) return undefined;
    inner = BASE_ICON_SET.test(c.iconSet) ? `<iconFilter iconSet="${c.iconSet}" iconId="${c.iconId}"/>` : x14IconFilter(c.iconSet, c.iconId);
  }
  if (inner === undefined) return undefined;
  return `<filterColumn colId="${column.column - range.startCol}"${column.hiddenButton === true ? ' hiddenButton="1"' : ''}>${inner}</filterColumn>`;
}

const SORT_BY: ReadonlySet<string> = new Set(['cellColor', 'fontColor', 'icon']);

/** The attributes of a sort condition beyond its range: what it sorts by (a colour of a differential format, an icon, a custom list), `undefined` when they cannot be written. */
function sortKindAttrs(cond: SpreadsheetSortCondition, styles: StyleTable): string | undefined {
  let out = '';
  if (cond.sortBy !== undefined) {
    if (typeof cond.sortBy !== 'string' || !SORT_BY.has(cond.sortBy)) return undefined;
    out += ` sortBy="${cond.sortBy}"`;
    if (cond.sortBy === 'icon') {
      if (cond.iconSet !== undefined) {
        // (the base attribute holds the sets of the base schema only: an x14 set (`3Stars`...) has no place in a sort condition)
        const last = typeof cond.iconSet === 'string' && BASE_ICON_SET.test(cond.iconSet) ? maxIconId(cond.iconSet) : undefined;
        if (last === undefined || !int(cond.iconId, 0, last)) return undefined;
        out += ` iconSet="${cond.iconSet}" iconId="${cond.iconId}"`;
      }
    } else {
      const dxf = colourDxf(styles, cond.color, cond.sortBy === 'cellColor');
      if (dxf === undefined) return undefined;
      out += dxf;
    }
  }
  if (cond.customList !== undefined) {
    if (!textOk(cond.customList) || cond.customList === '') return undefined;
    out += ` customList="${xmlAttr(cond.customList)}"`;
  }
  return out;
}

/** The `sortState` for the conditions that can be written (by value, by colour, by icon or by a custom list), `undefined` when none can be. `dropped` counts the others. */
function sortXml(sort: SpreadsheetSortState | undefined, dropped: { n: number }, styles: StyleTable): string | undefined {
  if (sort === undefined || typeof sort !== 'object' || sort === null || !validRange(sort.range) || !Array.isArray(sort.conditions)) return undefined;
  // a sort across columns needs a range of its own for each condition, which the editor does not keep
  if (sort.columnSort === true) {
    dropped.n++;
    return undefined;
  }
  const out: string[] = [];
  for (const cond of sort.conditions.slice(0, MAX_SORT_CONDITIONS)) {
    const kind = cond && int(cond.column, sort.range.startCol, sort.range.endCol) ? sortKindAttrs(cond, styles) : undefined;
    if (kind === undefined) {
      dropped.n++;
      continue;
    }
    const col = columnLetters(cond.column);
    out.push(`<sortCondition${cond.descending === true ? ' descending="1"' : ''} ref="${col}${sort.range.startRow + 1}:${col}${sort.range.endRow + 1}"${kind}/>`);
  }
  if (out.length === 0) return undefined;
  return `<sortState${sort.caseSensitive === true ? ' caseSensitive="1"' : ''} ref="${refOf(sort.range)}">${out.join('')}</sortState>`;
}

/** The `autoFilter` element (with the sort of its range inside) and the sheet-level `sortState`. */
export function filterXml(sheet: SpreadsheetSheet, report: FilterLinkReport, styles: StyleTable): { autoFilter?: string; sortState?: string } {
  const filter: SpreadsheetAutoFilter | undefined = sheet.autoFilter;
  const dropped = { n: 0 };
  let sort = sortXml(sheet.sortState, dropped, styles);
  let autoFilter: string | undefined;
  if (filter !== undefined) {
    if (typeof filter !== 'object' || filter === null || !validRange(filter.range) || !Array.isArray(filter.columns)) report.filters++;
    else {
      const seen = new Set<number>();
      const columns: string[] = [];
      for (const column of filter.columns) {
        const xml = columnXml(column, filter.range, styles);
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
export function filtersAndLinks(sheet: SpreadsheetSheet, rels: Relationships, report: FilterLinkReport, styles: StyleTable): { autoFilter?: string; sortState?: string; hyperlinks?: string } {
  const { autoFilter, sortState } = filterXml(sheet, report, styles);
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
  if (report.filters > 0) out.push(`${report.filters} filter column(s) or sort condition(s) were not written (a sort across columns, or a setting the file format cannot hold).`);
  return out;
}
