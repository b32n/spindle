import type JSZip from 'jszip';
import type {
  SpreadsheetAutoFilter,
  SpreadsheetCell,
  SpreadsheetDateGroup,
  SpreadsheetFilterColumn,
  SpreadsheetSheet,
  SpreadsheetSortState,
} from '@b32nio/spindle-shared/export/xlsx';
import { writableLink } from './links';
import { columnLetters, MAX_COL, MAX_ROW } from './read/cell-ref';
import { MAX_FILTER_TEXT, MAX_SORT_CONDITIONS } from './read/autofilter';
import { NOT_XML } from './xml';

// ---------------------------------------------------------------------------
// `autoFilter` (with its criteria and the sort of it), the sheet's `sortState` and `hyperlinks` (S10), added to the sheets exceljs wrote,
// in the places ECMA-376 gives them (CT_Worksheet order). Everything is checked again, as the editor can hold what a peer or a hostile
// document put there: a range must be inside the sheet, a criteria must be one the format has with values in range, a link must pass the same
// check as on import (`writableLink`), and at most `MAX_LINKS` links are written per sheet (Excel's own limit). What cannot be written is
// left out and counted, so the file is never one Excel would repair.
// ---------------------------------------------------------------------------

export const MAX_LINKS = 65_530;
const REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const R_NS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

const attr = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/\t/g, '&#9;').replace(/\n/g, '&#10;').replace(/\r/g, '&#13;');

/** What was left out, for the writer's warnings. */
export interface FilterLinkReport {
  /** Links not written (not valid, or past the limit). */
  links: number;
  /** Filter columns, sort conditions or whole filters not written. */
  filters: number;
}

const int = (n: unknown, min: number, max: number): n is number => typeof n === 'number' && Number.isInteger(n) && n >= min && n <= max;

interface Range {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

function validRange(r: unknown): r is Range {
  if (typeof r !== 'object' || r === null) return false;
  const { startRow, startCol, endRow, endCol } = r as Range;
  return int(startRow, 0, MAX_ROW - 1) && int(endRow, 0, MAX_ROW - 1) && int(startCol, 0, MAX_COL - 1) && int(endCol, 0, MAX_COL - 1) && startRow <= endRow && startCol <= endCol;
}

const refOf = (r: Range): string => `${columnLetters(r.startCol)}${r.startRow + 1}:${columnLetters(r.endCol)}${r.endRow + 1}`;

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
function columnXml(column: SpreadsheetFilterColumn, range: Range): string | undefined {
  if (typeof column !== 'object' || column === null || !int(column.column, range.startCol, range.endCol)) return undefined;
  const c = column.criteria;
  if (typeof c !== 'object' || c === null) return undefined;
  let inner: string | undefined;
  if (c.kind === 'values') {
    if (!Array.isArray(c.values) || !c.values.every(textOk)) return undefined;
    const groups = (c.dateGroups ?? []).map(dateGroupXml);
    if (groups.includes(undefined)) return undefined;
    inner = `<filters${c.blank === true ? ' blank="1"' : ''}>${c.values.map((v) => `<filter val="${attr(v)}"/>`).join('')}${groups.join('')}</filters>`;
  } else if (c.kind === 'custom') {
    if (!Array.isArray(c.items) || c.items.length < 1 || c.items.length > 2 || !c.items.every((i) => i && OPERATORS.has(i.operator) && textOk(i.value))) return undefined;
    inner = `<customFilters${c.and === true ? ' and="1"' : ''}>${c.items.map((i) => `<customFilter${i.operator === 'equal' ? '' : ` operator="${i.operator}"`} val="${attr(i.value)}"/>`).join('')}</customFilters>`;
  } else if (c.kind === 'top10') {
    if (typeof c.value !== 'number' || !Number.isFinite(c.value) || c.value <= 0) return undefined;
    inner = `<top10${c.top === false ? ' top="0"' : ''}${c.percent === true ? ' percent="1"' : ''} val="${c.value}"/>`;
  } else if (c.kind === 'dynamic') {
    if (typeof c.type !== 'string' || !/^(?:null|aboveAverage|belowAverage|tomorrow|today|yesterday|(?:next|this|last)(?:Week|Month|Quarter|Year)|yearToDate|Q[1-4]|M(?:[1-9]|1[0-2]))$/.test(c.type)) return undefined;
    const nums = [c.value, c.maxValue];
    if (nums.some((n) => n !== undefined && (typeof n !== 'number' || !Number.isFinite(n)))) return undefined;
    inner = `<dynamicFilter type="${c.type}"${c.value === undefined ? '' : ` val="${c.value}"`}${c.maxValue === undefined ? '' : ` maxVal="${c.maxValue}"`}/>`;
  } else if (c.kind === 'icon') {
    if (typeof c.iconSet !== 'string' || !/^(?:3(?:Arrows|ArrowsGray|Flags|TrafficLights1|TrafficLights2|Signs|Symbols|Symbols2|Stars|Triangles)|4(?:Arrows|ArrowsGray|RedToBlack|Rating|TrafficLights)|5(?:Arrows|ArrowsGray|Rating|Quarters|Boxes))$/.test(c.iconSet) || !int(c.iconId, 0, 4)) return undefined;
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
export function filterXml(sheet: SpreadsheetSheet, report: FilterLinkReport): { autoFilter?: string; sortState?: string } {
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

const AFTER_HYPERLINKS = ['<printOptions', '<pageMargins', '<pageSetup', '<headerFooter', '<rowBreaks', '<colBreaks', '<customProperties', '<cellWatches', '<ignoredErrors', '<smartTags', '<drawing', '<legacyDrawing', '<legacyDrawingHF', '<drawingHF', '<picture', '<oleObjects', '<controls', '<webPublishItems', '<tableParts', '<extLst'];
const AFTER_SORT = ['<dataConsolidate', '<customSheetViews', '<mergeCells', '<phoneticPr', '<conditionalFormatting', '<dataValidations', '<hyperlinks', ...AFTER_HYPERLINKS];
const AFTER_AUTOFILTER = ['<sortState', ...AFTER_SORT];

/** `xml` with `element` put before the first of the top-level elements named in `successors` (the schema's later siblings), else at the end. */
function insertBefore(xml: string, element: string, successors: readonly string[]): string {
  const from = Math.max(xml.indexOf('</sheetData>'), 0);
  let at = xml.lastIndexOf('</worksheet>');
  for (const marker of successors) {
    const found = xml.indexOf(marker, from);
    if (found >= 0 && found < at) at = found;
  }
  return xml.slice(0, at) + element + xml.slice(at);
}

/**
 * Add the filter, sort and links of each sheet to the package (`part` names the part exceljs wrote for it). Sheets without any are not
 * touched. The relationships of the sheet gain one per distinct external address.
 */
export async function addFiltersAndLinks(zip: JSZip, sheets: ReadonlyArray<{ part: string; sheet: SpreadsheetSheet }>): Promise<FilterLinkReport> {
  const report: FilterLinkReport = { links: 0, filters: 0 };
  for (const { part, sheet } of sheets) {
    const { autoFilter, sortState } = filterXml(sheet, report);
    const links = linksOf(sheet.cells, report);
    if (autoFilter === undefined && sortState === undefined && links.length === 0) continue;
    let xml = await (zip.file(part) as JSZip.JSZipObject).async('string');
    if (links.length > 0) {
      const relsPart = part.replace(/([^/]+)$/, '_rels/$1.rels');
      const existing = zip.file(relsPart);
      let rels = existing === null ? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>' : await existing.async('string');
      const ids = new Map<string, string>();
      const added: string[] = [];
      const items = links.map((l) => {
        let id: string | undefined;
        if (l.url !== undefined) {
          id = ids.get(l.url);
          if (id === undefined) {
            id = `rIdLink${ids.size + 1}`;
            ids.set(l.url, id);
            added.push(`<Relationship Id="${id}" Type="${REL_TYPE}/hyperlink" Target="${attr(l.url)}" TargetMode="External"/>`);
          }
        }
        return `<hyperlink ref="${l.ref}"${id === undefined ? '' : ` r:id="${id}"`}${l.location === undefined ? '' : ` location="${attr(l.location)}"`}${l.tooltip === undefined ? '' : ` tooltip="${attr(l.tooltip)}"`}/>`;
      });
      if (added.length > 0) {
        rels = rels.replace('</Relationships>', `${added.join('')}</Relationships>`);
        zip.file(relsPart, rels);
        if (!xml.includes('xmlns:r=')) xml = xml.replace(/<worksheet\b/, `<worksheet ${R_NS}`);
      }
      xml = insertBefore(xml, `<hyperlinks>${items.join('')}</hyperlinks>`, AFTER_HYPERLINKS);
    }
    if (sortState !== undefined) xml = insertBefore(xml, sortState, AFTER_SORT);
    if (autoFilter !== undefined) xml = insertBefore(xml, autoFilter, AFTER_AUTOFILTER);
    zip.file(part, xml);
  }
  return report;
}

/** The writer's warnings about what could not be written. */
export function filterLinkWarnings(report: FilterLinkReport): string[] {
  const out: string[] = [];
  if (report.links > 0) out.push(`${report.links} hyperlink(s) were not written: an address other than http, https, mailto or tel, a location that is not valid, or more than ${MAX_LINKS} on a sheet.`);
  if (report.filters > 0) out.push(`${report.filters} filter column(s) or sort condition(s) were not written (a colour filter, a sort by colour or by a custom list, or a setting the file format cannot hold).`);
  return out;
}
