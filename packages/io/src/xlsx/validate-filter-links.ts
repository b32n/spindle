import { cleanLocation } from '@b32nio/spindle-shared';
import { checkLinkAddress } from './links';
import { MAX_COL, MAX_ROW, parseRangeRef } from './read/cell-ref';
import { MAX_LINKS } from './write-filter-links';
import { descendants, type XmlElement } from './xml';

// ---------------------------------------------------------------------------
// The structural check of what the writer produces for filters, sorts and links (S10), part of the package validator (`validate-package.ts`).
// Not a validation against the ECMA-376 schema files (none is in the repository): it checks the element order of `autoFilter`
// (`filterColumn`s, then `sortState`), the single criteria element of each column with the values the enumerations allow, the `ref`s, the
// `colId` against the filter's width, the sort conditions, and each hyperlink against its relationship (external, an allowed address) or its location.
// ---------------------------------------------------------------------------

export interface SheetRelationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

const attr = (el: XmlElement, name: string): string => el.attrs[name] ?? '';
const CRITERIA = new Set(['filters', 'top10', 'customFilters', 'dynamicFilter', 'colorFilter', 'iconFilter']);
const OPERATORS = new Set(['equal', 'lessThan', 'lessThanOrEqual', 'notEqual', 'greaterThanOrEqual', 'greaterThan']);
const SORT_BY = new Set(['value', 'cellColor', 'fontColor', 'icon']);
const DYNAMIC = /^(?:null|aboveAverage|belowAverage|tomorrow|today|yesterday|(?:next|this|last)(?:Week|Month|Quarter|Year)|yearToDate|Q[1-4]|M(?:[1-9]|1[0-2]))$/;
const ICON_SET = /^(?:3(?:Arrows|ArrowsGray|Flags|TrafficLights1|TrafficLights2|Signs|Symbols|Symbols2)|4(?:Arrows|ArrowsGray|RedToBlack|Rating|TrafficLights)|5(?:Arrows|ArrowsGray|Rating|Quarters))$/;
const X14_ICON_SET = /^(?:3Stars|3Triangles|5Boxes|NoIcons)$/;

/** Whether `id` is one an icon set has (0 to the number in its name less one; `NoIcons` has 0 only), as the writer writes it. */
const iconIdOk = (set: string, id: string): boolean => /^(?:0|[1-9]\d?)$/.test(id) && Number(id) <= (set === 'NoIcons' ? 0 : Number(set[0]) - 1);
const BOOLEAN = new Set(['0', '1', 'true', 'false']);
const GROUPS = ['year', 'month', 'day', 'hour', 'minute', 'second'];
const FIELD: Record<string, [number, number]> = { year: [1, 9999], month: [1, 12], day: [1, 31], hour: [0, 23], minute: [0, 59], second: [0, 59] };
const isInt = (v: string): boolean => /^\d{1,9}$/.test(v);

function checkSort(part: string, sort: XmlElement, problems: string[]): void {
  const range = parseRangeRef(attr(sort, 'ref'));
  if (range === undefined) {
    problems.push(`${part}: <sortState ref="${attr(sort, 'ref')}"> is not a range`);
    return;
  }
  const conditions = sort.children.filter((c) => c.name === 'sortCondition');
  if (conditions.length !== sort.children.length) problems.push(`${part}: <sortState> has a child that is not a sortCondition`);
  if (conditions.length < 1 || conditions.length > 64) problems.push(`${part}: <sortState> has ${conditions.length} conditions (1 to 64)`);
  for (const c of conditions) {
    const r = parseRangeRef(attr(c, 'ref'));
    if (r === undefined || r.startCol !== r.endCol || r.startCol < range.startCol || r.startCol > range.endCol) problems.push(`${part}: sortCondition ref="${attr(c, 'ref')}" is not one column of the sort range`);
    if (c.attrs.sortBy !== undefined && !SORT_BY.has(c.attrs.sortBy)) problems.push(`${part}: sortBy="${c.attrs.sortBy}" is not a sort kind`);
    if (c.attrs.dxfId !== undefined && !isInt(c.attrs.dxfId)) problems.push(`${part}: sortCondition dxfId="${c.attrs.dxfId}" is not a number`);
    // (a sort by icon names its set and id together, from the sets of the base schema)
    if ((c.attrs.iconSet !== undefined || c.attrs.iconId !== undefined) && (!ICON_SET.test(attr(c, 'iconSet')) || !iconIdOk(attr(c, 'iconSet'), attr(c, 'iconId')))) problems.push(`${part}: sortCondition iconSet="${attr(c, 'iconSet')}" iconId="${attr(c, 'iconId')}" is not an icon`);
    if ((c.attrs.customList ?? '').length > 255) problems.push(`${part}: a sortCondition customList is over 255 characters`);
  }
}

function checkColumn(part: string, col: XmlElement, width: number, seen: Set<number>, problems: string[]): void {
  const id = attr(col, 'colId');
  if (!isInt(id) || Number(id) >= width) problems.push(`${part}: filterColumn colId="${id}" is not a column of the filter (${width} wide)`);
  else if (seen.has(Number(id))) problems.push(`${part}: two filterColumns for colId ${id}`);
  else seen.add(Number(id));
  const kids = col.children.filter((c) => c.name !== 'extLst');
  // an icon filter by an Excel 2010 set: [MS-XLSX] 2.2.4, an AlternateContent with the x14 iconFilter in its Choice and customFilters in its Fallback
  if (kids.length === 1 && kids[0].name === 'AlternateContent' && kids[0].ns === 'mc') {
    checkAlternate(part, id, kids[0], problems);
    return;
  }
  if (kids.length !== 1 || !CRITERIA.has(kids[0].name)) {
    problems.push(`${part}: filterColumn ${id} has not exactly one criteria element (${kids.map((k) => k.name).join(', ')})`);
    return;
  }
  checkCriteria(part, kids[0], problems);
}

function checkAlternate(part: string, id: string, ac: XmlElement, problems: string[]): void {
  const names = ac.children.map((k) => (k.ns === 'mc' ? k.name : `${k.ns}:${k.name}`));
  const choice = ac.children[0];
  const icon = choice?.children ?? [];
  // `NoIcons` is not a filter: its Choice stands alone (a Fallback would be a filter for a reader that does not know x14); the other sets have both
  const noIcons = icon.length === 1 && icon[0].ns === 'x14' && attr(icon[0], 'iconSet') === 'NoIcons';
  if (names.join() !== (noIcons ? 'Choice' : 'Choice,Fallback')) {
    problems.push(`${part}: the AlternateContent of filterColumn ${id} must hold ${noIcons ? 'one Choice alone (NoIcons is not a filter)' : 'one Choice and then one Fallback'} (${names.join(', ')})`);
    return;
  }
  if ((choice.attrs.Requires ?? '') === '') problems.push(`${part}: the Choice of filterColumn ${id} has no Requires`);
  if (icon.length !== 1 || icon[0].name !== 'iconFilter' || icon[0].ns !== 'x14') problems.push(`${part}: the Choice of filterColumn ${id} must hold one x14 iconFilter`);
  else if (!(ICON_SET.test(attr(icon[0], 'iconSet')) || X14_ICON_SET.test(attr(icon[0], 'iconSet'))) || !iconIdOk(attr(icon[0], 'iconSet'), attr(icon[0], 'iconId'))) problems.push(`${part}: x14 iconFilter iconSet="${attr(icon[0], 'iconSet')}" iconId="${attr(icon[0], 'iconId')}" is not an icon`);
  if (noIcons) return;
  const fall = ac.children[1].children;
  if (fall.length !== 1 || fall[0].name !== 'customFilters' || fall[0].ns !== 'main') problems.push(`${part}: the Fallback of filterColumn ${id} must hold one customFilters`);
  else checkCriteria(part, fall[0], problems);
}

function checkCriteria(part: string, c: XmlElement, problems: string[]): void {
  if (c.name === 'filters') {
    for (const f of c.children) {
      if (f.name === 'filter') {
        if (f.attrs.val === undefined || f.attrs.val.length > 255) problems.push(`${part}: a filter val is missing or over 255 characters`);
      } else if (f.name === 'dateGroupItem') {
        const grouping = attr(f, 'dateTimeGrouping');
        const upTo = GROUPS.indexOf(grouping);
        if (upTo < 0) problems.push(`${part}: dateTimeGrouping="${grouping}" is not a grouping`);
        for (const name of GROUPS.slice(0, Math.max(upTo + 1, 0))) {
          const v = attr(f, name);
          if (!isInt(v) || Number(v) < FIELD[name][0] || Number(v) > FIELD[name][1]) problems.push(`${part}: dateGroupItem ${name}="${v}" is out of range`);
        }
      } else problems.push(`${part}: <${f.name}> in filters`);
    }
  } else if (c.name === 'customFilters') {
    const items = c.children;
    if (items.length < 1 || items.length > 2 || items.some((i) => i.name !== 'customFilter')) problems.push(`${part}: customFilters has ${items.length} children (one or two customFilter)`);
    for (const i of items) {
      if (i.attrs.operator !== undefined && !OPERATORS.has(i.attrs.operator)) problems.push(`${part}: operator="${i.attrs.operator}" is not a filter operator`);
      if ((i.attrs.val ?? '').length > 255) problems.push(`${part}: a customFilter val is over 255 characters`);
    }
  } else if (c.name === 'top10') {
    if (!(Number(attr(c, 'val')) > 0)) problems.push(`${part}: top10 val="${attr(c, 'val')}" is not a positive number`);
  } else if (c.name === 'dynamicFilter') {
    if (!DYNAMIC.test(attr(c, 'type'))) problems.push(`${part}: dynamicFilter type="${attr(c, 'type')}" is not a dynamic filter type`);
  } else if (c.name === 'iconFilter') {
    if (!ICON_SET.test(attr(c, 'iconSet')) || !iconIdOk(attr(c, 'iconSet'), attr(c, 'iconId'))) problems.push(`${part}: iconFilter iconSet="${attr(c, 'iconSet')}" iconId="${attr(c, 'iconId')}" is not an icon`);
  } else if (c.name === 'colorFilter') {
    // (the `dxfId` is optional; a number it has is the index of a `dxf` of styles.xml, which the package validator checks against that part)
    if (c.attrs.dxfId !== undefined && !isInt(c.attrs.dxfId)) problems.push(`${part}: colorFilter dxfId="${c.attrs.dxfId}" is not a number`);
    if (c.attrs.cellColor !== undefined && !BOOLEAN.has(c.attrs.cellColor)) problems.push(`${part}: colorFilter cellColor="${c.attrs.cellColor}" is not a boolean`);
  }
}

/** Check the filter, sort and links of one worksheet (`root`); `rels` are the relationships of the sheet. */
export function checkFiltersAndLinks(part: string, root: XmlElement, rels: readonly SheetRelationship[], problems: string[]): void {
  const filters = root.children.filter((c) => c.name === 'autoFilter');
  const sorts = root.children.filter((c) => c.name === 'sortState');
  if (filters.length > 1) problems.push(`${part}: more than one <autoFilter>`);
  if (sorts.length > 1) problems.push(`${part}: more than one <sortState>`);
  for (const filter of filters.slice(0, 1)) {
    const range = parseRangeRef(attr(filter, 'ref'));
    if (range === undefined) problems.push(`${part}: <autoFilter ref="${attr(filter, 'ref')}"> is not a range`);
    const order = filter.children.map((c) => c.name);
    const firstSort = order.indexOf('sortState');
    if (firstSort >= 0 && order.slice(firstSort).some((n) => n === 'filterColumn')) problems.push(`${part}: autoFilter has a filterColumn after its sortState`);
    if (order.filter((n) => n === 'sortState').length > 1) problems.push(`${part}: autoFilter has two sortStates`);
    const seen = new Set<number>();
    for (const c of filter.children) {
      if (c.name === 'filterColumn') {
        if (range !== undefined) checkColumn(part, c, range.endCol - range.startCol + 1, seen, problems);
      } else if (c.name === 'sortState') checkSort(part, c, problems);
      else if (c.name !== 'extLst') problems.push(`${part}: <${c.name}> in autoFilter`);
    }
    if (sorts.length > 0 && firstSort >= 0) problems.push(`${part}: a sortState in the autoFilter and one of the sheet`);
  }
  for (const sort of sorts.slice(0, 1)) checkSort(part, sort, problems);

  const links = root.children.filter((c) => c.name === 'hyperlinks');
  if (links.length > 1) problems.push(`${part}: more than one <hyperlinks>`);
  const refs = new Set<string>();
  // (by id in one table: a sheet has up to 65,530 links, and a search in the list for each would be quadratic)
  const relById = new Map(rels.map((r) => [r.id, r] as const));
  for (const list of links.slice(0, 1)) {
    const items = list.children;
    if (items.length < 1 || items.length > MAX_LINKS) problems.push(`${part}: <hyperlinks> has ${items.length} links (1 to ${MAX_LINKS})`);
    for (const h of items) {
      if (h.name !== 'hyperlink') {
        problems.push(`${part}: <${h.name}> in hyperlinks`);
        continue;
      }
      const ref = attr(h, 'ref');
      const range = parseRangeRef(ref);
      if (range === undefined || range.endRow >= MAX_ROW || range.endCol >= MAX_COL) problems.push(`${part}: hyperlink ref="${ref}" is not a range`);
      if (refs.has(ref)) problems.push(`${part}: two hyperlinks on ${ref}`);
      refs.add(ref);
      const id = h.rattrs?.id;
      const location = h.attrs.location;
      if (id === undefined && location === undefined) problems.push(`${part}: hyperlink ${ref} has neither r:id nor location`);
      if (id !== undefined) {
        const rel = relById.get(id);
        if (rel === undefined || !rel.type.endsWith('/hyperlink') || !rel.external) problems.push(`${part}: hyperlink ${ref} names ${id}, which is not an external hyperlink relationship of the sheet`);
        else {
          const checked = checkLinkAddress(rel.target);
          if (!checked.ok) problems.push(`${part}: hyperlink ${ref} points at an address that is not http, https, mailto or tel`);
          else if (checked.encoded) problems.push(`${part}: hyperlink ${ref} has a blank in its mailto or tel address (the writer writes it as %20)`);
        }
      }
      if (location !== undefined && cleanLocation(location) === undefined) problems.push(`${part}: hyperlink ${ref} has a location that is not valid`);
      if ((h.attrs.tooltip ?? '').length > 255) problems.push(`${part}: hyperlink ${ref} has a tooltip over 255 characters`);
    }
  }
}

/** The `dxfId` of a colour filter or of a sort condition against the differential formats of the styles part (`dxfCount`): one it names must be one the part has. */
export function checkFilterDxfs(part: string, root: XmlElement, dxfCount: number, problems: string[]): void {
  for (const name of ['colorFilter', 'sortCondition']) {
    for (const el of descendants(root, name, 'main')) {
      const id = el.attrs.dxfId;
      if (id !== undefined && isInt(id) && !(Number(id) < dxfCount)) problems.push(`${part}: ${name} dxfId="${id}" but the styles part has ${dxfCount} differential formats`);
    }
  }
}
