import JSZip from 'jszip';
import { scanXml } from './read/sax';
import { decodeStringEscapes } from './read/shared-strings';
import { parseXml, NOT_XML, type XmlElement } from './xml';
import { checkFilterDxfs, checkFiltersAndLinks } from './validate-filter-links';
import { checkConditionalFormatting } from './validate-conditional-format';
import { checkDataValidations } from './validate-data-validation';
import { checkSchema } from './schema/check-schema';
import { declaredEntrySize, DEFAULT_IMPORT_LIMITS, isUnsafePartName } from '../common/safe-zip';
import { unsafeBytes } from './opaque/closure';
import { safeExternalTarget } from './opaque/policy';

// ---------------------------------------------------------------------------
// The structural validator of an XLSX package (A4 of the fidelity plan): one check over the whole package, run by every test of the writer
// on every package it makes and by every fixture round trip. It is NOT a run of the ECMA-376 schema files (they are not in the
// repository): its attribute and child checks come from a list made from them; it checks what the file format forbids and CI cannot otherwise see (nothing here has been run in Excel),
//   - the zip: no two entries with one name (read from the central directory, which a zip library would hide);
//   - every XML part is well-formed (balanced) and holds no character XML cannot hold;
//   - [Content_Types].xml: an Override or a Default for every part, every Override names a part that is there, and the types of the
//     parts of the workbook, sheets, styles, strings, metadata, comments, threaded comments and persons are the right ones;
//   - every .rels part: unique ids, every internal target is a part of the package; the package relationships name the workbook; every
//     part is the target of a relationship (no part nothing names);
//   - workbook.xml: its children in the order of the schema; sheets with a legal name (1 to 31 characters, none of `[ ] : * ? / \`, no
//     apostrophe at either end, not "History", unique without regard to case), unique sheet ids, relationships that name a worksheet part;
//     at least one sheet visible, the active tab one of them; defined names with a sheet that exists and unique in their scope; calcPr;
//   - styles.xml: counts that match the lists, every format pointing at a font, fill, border and number format that exists, the two fills
//     every file starts with, at most 64,000 formats, unique number format ids;
//   - sharedStrings.xml: `count` and `uniqueCount` as written;
//   - each worksheet: its children in the order of CT_Worksheet; rows and cells in order and unique, each style and string index in its
//     table, only the cell types of the format, formulas and texts within Excel's limits, sizes within Excel's ranges, merged ranges
//     and array ranges that do not overlap, columns in order, one selected tab in the workbook, `cm` only with the metadata part;
//   - the notes of each sheet (comments parts and VML drawings) and its threaded comments (ids, parents, persons, the placeholder note);
//   - the filter, the sort and the links of each worksheet (`validate-filter-links.ts`);
//   - docProps: well-formed, and the package does not claim to have been written by Excel.
//   - every XML part against the allow-list made from the ECMA-376 schemas (`schema/`): each element one its parent may hold, each attribute one
//     its element may carry, the required ones present, every value one the schema allows for it. (Order and counts are the checks above.)
//   It is still NOT the schema itself: the xsd:sequence order, the number of occurrences and the references between parts are checked by the code here.
// Part of the test support, not of the build.
// ---------------------------------------------------------------------------

const MAX_ROW = 1_048_576;
const MAX_COL = 16_384;
const MAX_TEXT = 32_767;
const MAIN = 'main';

/** The children of `worksheet`, in the order the schema (CT_Worksheet) gives them. */
const WORKSHEET_ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios',
  'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations',
  'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches',
  'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls',
  'webPublishItems', 'tableParts', 'extLst',
];

/** The children of `workbook`, in the order of CT_Workbook. */
const WORKBOOK_ORDER = [
  'fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'functionGroups', 'externalReferences', 'definedNames',
  'calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst',
];

const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const COMMENTS_TYPE = `${CT}.comments+xml`;
const VML_TYPE = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const EXPECTED_TYPES: ReadonlyArray<[RegExp, string]> = [
  [/^xl\/workbook\.xml$/, `${CT}.sheet.main+xml`],
  [/^xl\/worksheets\/sheet\d+\.xml$/, `${CT}.worksheet+xml`],
  [/^xl\/styles\.xml$/, `${CT}.styles+xml`],
  [/^xl\/sharedStrings\.xml$/, `${CT}.sharedStrings+xml`],
  [/^xl\/metadata\.xml$/, `${CT}.sheetMetadata+xml`],
  [/^xl\/comments\d+\.xml$/, COMMENTS_TYPE],
  [/^xl\/threadedComments\/threadedComment\d+\.xml$/, 'application/vnd.ms-excel.threadedcomments+xml'],
  [/^xl\/persons\/person\.xml$/, 'application/vnd.ms-excel.person+xml'],
  [/^docProps\/core\.xml$/, 'application/vnd.openxmlformats-package.core-properties+xml'],
  [/^docProps\/app\.xml$/, 'application/vnd.openxmlformats-officedocument.extended-properties+xml'],
];
/** The schema root each kind of XML part must have (`schema/check-schema.ts` checks the part's elements and attributes against the schema from it). */
const SCHEMA_ROOTS: ReadonlyArray<[RegExp, string]> = [
  [/^\[Content_Types\]\.xml$/, 'ct:Types'],
  [/\.rels$/, 'rel:Relationships'],
  [/^xl\/workbook\.xml$/, 'm:workbook'],
  [/^xl\/worksheets\/[^/]+\.xml$/, 'm:worksheet'],
  [/^xl\/styles\.xml$/, 'm:styleSheet'],
  [/^xl\/sharedStrings\.xml$/, 'm:sst'],
  [/^xl\/comments[^/]*\.xml$/, 'm:comments'],
  [/^xl\/metadata\.xml$/, 'm:metadata'],
  [/^xl\/threadedComments\/[^/]+\.xml$/, 'tc:ThreadedComments'],
  [/^xl\/persons\/person\.xml$/, 'tc:personList'],
  [/\.vml$/, 'vml'],
  [/^docProps\/app\.xml$/, 'ep:Properties'],
  [/^docProps\/core\.xml$/, 'cp:coreProperties'],
];
const SHEET_NAME_FORBIDDEN = /[[\]:*?/\\]/;
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;
const CELL_TYPES = new Set(['n', 's', 'b', 'e', 'str', 'inlineStr', 'd']);
const ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#UNKNOWN!', '#CONNECT!', '#PYTHON!', '#BUSY!']);

/** The entry names of a zip, duplicates included, from its central directory. */
export function zipEntryNames(bytes: Uint8Array): string[] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (end >= 0 && view.getUint32(end, true) !== 0x06054b50) end--;
  if (end < 0) return [];
  const count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  const names: string[] = [];
  const decoder = new TextDecoder();
  for (let i = 0; i < count && view.getUint32(at, true) === 0x02014b50; i++) {
    const nameLength = view.getUint16(at + 28, true);
    const extraLength = view.getUint16(at + 30, true);
    const commentLength = view.getUint16(at + 32, true);
    names.push(decoder.decode(bytes.subarray(at + 46, at + 46 + nameLength)));
    at += 46 + nameLength + extraLength + commentLength;
  }
  return names;
}

/** The DOS dates of a zip's entries, from its central directory (for the check that the writer's bytes carry no clock). */
export function zipEntryDates(bytes: Uint8Array): Set<string> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (end >= 0 && view.getUint32(end, true) !== 0x06054b50) end--;
  const dates = new Set<string>();
  if (end < 0) return dates;
  const count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  for (let i = 0; i < count && view.getUint32(at, true) === 0x02014b50; i++) {
    dates.add(`${view.getUint16(at + 14, true)}:${view.getUint16(at + 12, true)}`);
    at += 46 + view.getUint16(at + 28, true) + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
  }
  return dates;
}

/** An attribute's value, `''` when it is not there. */
const attr = (el: XmlElement, name: string): string => el.attrs[name] ?? '';

const dirOf = (part: string): string => part.slice(0, part.lastIndexOf('/') + 1);

/** A relationship target resolved against the folder of the part it belongs to, or `undefined` when it leaves the package. */
function resolve(relsPart: string, target: string): string | undefined {
  const base = dirOf(relsPart).replace(/_rels\/$/, '');
  const segments = target.startsWith('/') ? [] : base.split('/').filter(Boolean);
  for (const segment of target.split('/')) {
    if (segment === '..') {
      if (segments.pop() === undefined) return undefined;
    } else if (segment !== '.' && segment !== '') segments.push(segment);
  }
  return segments.join('/');
}

/** A1 reference to a 0-based cell, or `undefined` when it is not one within the sheet limits. */
function cellOf(ref: string): { row: number; col: number } | undefined {
  const m = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(ref);
  if (m === null) return undefined;
  let col = 0;
  for (const c of m[1]) col = col * 26 + (c.charCodeAt(0) - 64);
  const row = Number(m[2]);
  return col >= 1 && col <= MAX_COL && row <= MAX_ROW ? { row: row - 1, col: col - 1 } : undefined;
}

interface Box {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

/** `A1` or `A1:C3` as a box, or `undefined` when it is not one in the sheet. */
function boxOf(ref: string): Box | undefined {
  const [a, b, ...rest] = ref.split(':');
  if (rest.length > 0) return undefined;
  const s = cellOf(a);
  const e = b === undefined ? s : cellOf(b);
  if (s === undefined || e === undefined || s.row > e.row || s.col > e.col) return undefined;
  return { startRow: s.row, startCol: s.col, endRow: e.row, endCol: e.col };
}

/** The pairs of boxes that overlap (all pairs: the validator is for the small packages of tests, not for a million merges). */
function overlapping(boxes: ReadonlyArray<{ ref: string; box: Box }>): string[] {
  const out: string[] = [];
  for (let i = 0; i < boxes.length; i++) {
    for (let j = i + 1; j < boxes.length; j++) {
      const a = boxes[i].box;
      const b = boxes[j].box;
      if (a.startRow <= b.endRow && b.startRow <= a.endRow && a.startCol <= b.endCol && b.startCol <= a.endCol) out.push(`${boxes[i].ref} and ${boxes[j].ref}`);
    }
  }
  return out;
}

/** The text of an element and of everything below it that is `t` (comment text) and not phonetic. */
function commentText(el: XmlElement): string {
  let out = '';
  const visit = (e: XmlElement): void => {
    if (e.name === 'rPh') return;
    if (e.name === 't') out += e.text;
    for (const c of e.children) visit(c);
  };
  visit(el);
  return out;
}

const int = (v: string | undefined): number => (v !== undefined && /^\d{1,10}$/.test(v) ? Number(v) : NaN);

interface Relationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

interface Context {
  problems: string[];
  parts: string[];
  texts: Map<string, string>;
  rels: Map<string, Relationship[]>;
  overrides: Map<string, string>;
  defaults: Map<string, string>;
}

/** An attribute as written in a start tag, `name="value"` or `name='value'` (the element's own name has no `=` after it). */
const WRITTEN_ATTRIBUTE = /\s([^\s=/>]+)\s*=\s*(?:"[^"]*"|'[^']*')/g;

function checkZipAndTypes(names: string[], zip: JSZip, c: Context): Promise<void> {
  return (async () => {
    const seen = new Set<string>();
    for (const name of names) {
      if (seen.has(name)) c.problems.push(`part ${name} is in the package twice`);
      seen.add(name);
      if (name.endsWith('/')) c.problems.push(`${name} is a folder entry (a package has parts only)`);
    }
    c.parts.push(...Object.keys(zip.files).filter((n) => !zip.files[n].dir));
    for (const part of c.parts) {
      if (!/\.(xml|rels|vml)$/i.test(part)) continue;
      const text = await zip.files[part].async('string');
      c.texts.set(part, text);
      if (NOT_XML.test(text)) c.problems.push(`${part} holds a character XML cannot hold`);
      // a DOCTYPE or an entity declaration has no place in a part (the reader refuses them too)
      if (/<!DOCTYPE|<!ENTITY/i.test(text)) c.problems.push(`${part} holds a DOCTYPE or an entity declaration`);
      const repeated = new Set<string>();
      const wellFormed = scanXml(text, {
        // the scanner keeps one value of an attribute that is written twice, which is not well-formed XML: look at the tag as written
        open: (name, _attrs, _selfClosing, start, end) => {
          const names = new Set<string>();
          for (const m of text.slice(start, end).matchAll(WRITTEN_ATTRIBUTE)) {
            if (names.has(m[1]) && repeated.size < 5) repeated.add(`${name} ${m[1]}`);
            names.add(m[1]);
          }
        },
        close: () => undefined,
      });
      if (!wellFormed) c.problems.push(`${part} is not well-formed`);
      for (const r of repeated) c.problems.push(`${part} is not well-formed: <${r}> is written twice on one element`);
    }
    const types = parseXml(c.texts.get('[Content_Types].xml') ?? '');
    if (types === null) c.problems.push('[Content_Types].xml is missing or not XML');
    else {
      for (const t of types.children) {
        if (t.name === 'Default') c.defaults.set(attr(t, 'Extension').toLowerCase(), attr(t, 'ContentType'));
        else if (t.name === 'Override') {
          const name = attr(t, 'PartName').replace(/^\//, '');
          if (c.overrides.has(name)) c.problems.push(`[Content_Types].xml has two Overrides for ${name}`);
          if (!seen.has(name)) c.problems.push(`[Content_Types].xml has an Override for ${name}, which is not a part of the package`);
          c.overrides.set(name, attr(t, 'ContentType'));
        }
      }
    }
    for (const part of c.parts) {
      if (part === '[Content_Types].xml') continue;
      const extension = part.slice(part.lastIndexOf('.') + 1).toLowerCase();
      if (!c.overrides.has(part) && !c.defaults.has(extension)) c.problems.push(`${part} has no content type`);
      for (const [pattern, type] of EXPECTED_TYPES) if (pattern.test(part) && c.overrides.get(part) !== type) c.problems.push(`${part} has the content type "${c.overrides.get(part) ?? ''}", not "${type}"`);
    }
  })();
}

function checkRelationships(c: Context): void {
  const partSet = new Set(c.parts);
  for (const [part, text] of c.texts) {
    if (!part.endsWith('.rels')) continue;
    const root = parseXml(text);
    const list: Relationship[] = [];
    const ids = new Set<string>();
    for (const r of root === null ? [] : root.children) {
      if (r.name !== 'Relationship') continue;
      const id = attr(r, 'Id');
      if (id === '' || ids.has(id)) c.problems.push(`${part}: relationship id "${id}" is empty or used twice`);
      ids.add(id);
      const external = r.attrs.TargetMode === 'External';
      const target = attr(r, 'Target');
      const resolved = external ? target : resolve(part, target);
      if (!external && (resolved === undefined || !partSet.has(resolved))) c.problems.push(`${part}: relationship ${id} points at ${target}, which is not a part of the package`);
      list.push({ id, type: attr(r, 'Type'), target: resolved ?? '', external });
    }
    c.rels.set(part, list);
  }
  // the package relationships name the workbook, and every part is named by some relationship
  const root = c.rels.get('_rels/.rels') ?? [];
  const book = root.find((r) => r.type.endsWith('/officeDocument'));
  if (book === undefined || book.target !== 'xl/workbook.xml') c.problems.push('_rels/.rels does not name xl/workbook.xml as the officeDocument');
  const named = new Set<string>();
  for (const list of c.rels.values()) for (const r of list) if (!r.external) named.add(r.target);
  for (const part of c.parts) {
    if (part === '[Content_Types].xml' || part.endsWith('.rels')) continue;
    if (!named.has(part)) c.problems.push(`${part} is named by no relationship`);
  }
}

/** The names of the visible sheets, for the checks of the sheets: `{ name, part }` in workbook order. */
interface BookSheet {
  name: string;
  part: string | undefined;
  hidden: boolean;
}

function checkWorkbook(c: Context): BookSheet[] {
  const root = parseXml(c.texts.get('xl/workbook.xml') ?? '');
  if (root === null || root.name !== 'workbook') {
    c.problems.push('xl/workbook.xml is not a workbook');
    return [];
  }
  let last = -1;
  for (const child of root.children) {
    const at = WORKBOOK_ORDER.indexOf(child.name);
    if (at < 0) c.problems.push(`xl/workbook.xml: <${child.name}> is not a child of workbook`);
    else if (at < last) c.problems.push(`xl/workbook.xml: <${child.name}> is out of order (after <${WORKBOOK_ORDER[last]}>)`);
    last = Math.max(last, at);
  }
  const rels = c.rels.get('xl/_rels/workbook.xml.rels') ?? [];
  const sheets: BookSheet[] = [];
  const ids = new Set<string>();
  const folded = new Set<string>();
  for (const s of root.children.find((x) => x.name === 'sheets')?.children ?? []) {
    const name = attr(s, 'name');
    if (name.length < 1 || name.length > 31 || SHEET_NAME_FORBIDDEN.test(name) || name.startsWith("'") || name.endsWith("'") || name.toUpperCase() === 'HISTORY') c.problems.push(`sheet name "${name}" is not one Excel accepts`);
    if (folded.has(name.toUpperCase())) c.problems.push(`sheet name "${name}" is used twice (names do not differ by case)`);
    folded.add(name.toUpperCase());
    const id = attr(s, 'sheetId');
    if (!(int(id) >= 1) || ids.has(id)) c.problems.push(`sheetId "${id}" is not a positive integer or is used twice`);
    ids.add(id);
    const state = s.attrs.state;
    if (state !== undefined && !['visible', 'hidden', 'veryHidden'].includes(state)) c.problems.push(`sheet "${name}" has the state "${state}"`);
    const rel = rels.find((r) => r.id === s.rattrs?.id);
    if (rel === undefined || !rel.type.endsWith('/worksheet')) c.problems.push(`sheet "${name}" names ${s.rattrs?.id ?? 'no relationship'}, which is not a worksheet relationship of the workbook`);
    sheets.push({ name, part: rel?.target, hidden: state === 'hidden' || state === 'veryHidden' });
  }
  if (sheets.length === 0) c.problems.push('xl/workbook.xml has no sheet');
  else if (sheets.every((s) => s.hidden)) c.problems.push('every sheet of the workbook is hidden');
  const view = root.children.find((x) => x.name === 'bookViews')?.children[0];
  const tab = view?.attrs.activeTab === undefined ? 0 : int(view.attrs.activeTab);
  if (!(tab < sheets.length) || sheets[tab]?.hidden) c.problems.push(`the active tab ${view?.attrs.activeTab ?? 0} is not a visible sheet`);
  const scopes = new Set<string>();
  for (const n of root.children.find((x) => x.name === 'definedNames')?.children ?? []) {
    const local = n.attrs.localSheetId;
    if (local !== undefined && !(int(local) < sheets.length)) c.problems.push(`defined name "${attr(n, 'name')}" is local to sheet ${local}, which is not in the workbook`);
    const key = `${local ?? ''}:${attr(n, 'name').toUpperCase()}`;
    if (scopes.has(key)) c.problems.push(`defined name "${attr(n, 'name')}" is defined twice in its scope`);
    scopes.add(key);
    if (n.text.trim() === '') c.problems.push(`defined name "${attr(n, 'name')}" refers to nothing`);
  }
  const calc = root.children.find((x) => x.name === 'calcPr');
  if (calc !== undefined && !/^\d+$/.test(attr(calc, 'calcId'))) c.problems.push('calcPr has no calcId');
  return sheets;
}

interface StyleCounts {
  formats: number;
  /** The differential formats the styles part has (what a `dxfId` points into). */
  dxfs: number;
}

function checkStyles(c: Context): StyleCounts {
  const root = parseXml(c.texts.get('xl/styles.xml') ?? '');
  if (root === null || root.name !== 'styleSheet') {
    c.problems.push('xl/styles.xml is not a styleSheet');
    return { formats: 1, dxfs: 0 };
  }
  const group = (name: string): XmlElement | undefined => root.children.find((x) => x.name === name);
  for (const name of ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs']) {
    const g = group(name);
    if (g !== undefined && g.attrs.count !== undefined && int(g.attrs.count) !== g.children.length) c.problems.push(`styles: ${name} count="${g.attrs.count}" but it has ${g.children.length} children`);
  }
  const fonts = group('fonts')?.children.length ?? 0;
  const fills = group('fills')?.children ?? [];
  const borders = group('borders')?.children.length ?? 0;
  const xfs = group('cellXfs')?.children ?? [];
  if (fills.length < 2 || fills[0].children[0]?.attrs.patternType !== 'none' || fills[1].children[0]?.attrs.patternType !== 'gray125') c.problems.push('styles: the first two fills are not none and gray125');
  const formatIds = new Set<number>();
  for (const f of group('numFmts')?.children ?? []) {
    const id = int(attr(f, 'numFmtId'));
    if (!(id >= 164) || formatIds.has(id)) c.problems.push(`styles: numFmtId "${attr(f, 'numFmtId')}" is not a custom id (164 up) or is used twice`);
    formatIds.add(id);
    if (attr(f, 'formatCode').length > 255) c.problems.push('styles: a number format code is over 255 characters');
  }
  if (formatIds.size > 200) c.problems.push(`styles: ${formatIds.size} custom number formats (Excel keeps 200)`);
  if (xfs.length === 0 || xfs.length > 64_000) c.problems.push(`styles: ${xfs.length} cell formats (1 to 64,000)`);
  xfs.forEach((xf, i) => {
    if (!(int(attr(xf, 'fontId')) < fonts)) c.problems.push(`styles: cell format ${i} has fontId "${attr(xf, 'fontId')}" (${fonts} fonts)`);
    if (!(int(attr(xf, 'fillId')) < fills.length)) c.problems.push(`styles: cell format ${i} has fillId "${attr(xf, 'fillId')}" (${fills.length} fills)`);
    if (!(int(attr(xf, 'borderId')) < borders)) c.problems.push(`styles: cell format ${i} has borderId "${attr(xf, 'borderId')}" (${borders} borders)`);
    const n = int(attr(xf, 'numFmtId'));
    if (!(n < 164 || formatIds.has(n))) c.problems.push(`styles: cell format ${i} has numFmtId "${attr(xf, 'numFmtId')}", which no numFmt defines`);
  });
  return { formats: xfs.length, dxfs: group('dxfs')?.children.length ?? 0 };
}

function checkStrings(c: Context): number {
  const text = c.texts.get('xl/sharedStrings.xml');
  if (text === undefined) return 0;
  const root = parseXml(text);
  if (root === null || root.name !== 'sst') {
    c.problems.push('xl/sharedStrings.xml is not an sst');
    return 0;
  }
  const items = root.children.filter((x) => x.name === 'si');
  if (items.length !== root.children.length) c.problems.push('sharedStrings: a child that is not an si');
  if (root.attrs.uniqueCount !== undefined && int(root.attrs.uniqueCount) !== items.length) c.problems.push(`sharedStrings: uniqueCount="${root.attrs.uniqueCount}" but ${items.length} items`);
  for (const si of items) if (decodeStringEscapes(commentText(si)).length > MAX_TEXT) c.problems.push(`sharedStrings: an item is over ${MAX_TEXT} characters`);
  return items.length;
}

/** What the sheets' cells name, counted over the package (for the check of `sharedStrings` `count`). */
interface SheetFacts {
  stringRefs: number;
  selected: number;
  dynamic: boolean;
  autoFilter: string | undefined;
}

/** Check `sheetData` as a stream (a sheet can be hundreds of megabytes): rows and cells in order, indexes inside their tables, types and limits. */
function checkSheetData(part: string, xml: string, formats: number, strings: number, hasMetadata: boolean, problems: string[], facts: SheetFacts): Box[] {
  let depth = 0;
  let lastRow = 0;
  let lastCol = -1;
  let row = 0;
  let cell: { type: string; ref: string; hasValue: boolean; isFormula: boolean } | undefined;
  let inValue = false;
  let value = '';
  let inFormula = false;
  let formula = '';
  let formulaAttrs: Readonly<Record<string, string>> = {};
  const arrays: Box[] = [];
  let first = true;
  const total = { problems: 0 };
  const bad = (message: string): void => {
    if (total.problems++ < 20) problems.push(`${part}: ${message}`);
  };
  const wellFormed = scanXml(xml, {
    open(name, a) {
      depth++;
      if (name === 'row' && depth === 2) {
        row = int(a.r);
        if (!(row >= 1 && row <= MAX_ROW) || row <= lastRow) bad(`row r="${a.r ?? ''}" is not after row ${lastRow}`);
        lastRow = row;
        lastCol = -1;
        if (a.s !== undefined && !(int(a.s) < formats)) bad(`row ${row} has s="${a.s}" (${formats} formats)`);
        if (a.ht !== undefined && !(Number(a.ht) >= 0 && Number(a.ht) <= 409.5)) bad(`row ${row} has ht="${a.ht}" (0 to 409.5)`);
      } else if (name === 'c' && depth === 3) {
        const at = cellOf(a.r ?? '');
        if (at === undefined || at.row + 1 !== row) bad(`cell r="${a.r ?? ''}" is not a cell of row ${row}`);
        else if (at.col <= lastCol) bad(`cell ${a.r} is not after the column ${lastCol + 1} of its row`);
        else lastCol = at.col;
        const type = a.t ?? 'n';
        if (!CELL_TYPES.has(type)) bad(`cell ${a.r} has the type t="${type}"`);
        if (a.s !== undefined && !(int(a.s) < formats)) bad(`cell ${a.r} has s="${a.s}" (${formats} formats)`);
        if (a.cm !== undefined && (!hasMetadata || a.cm !== '1')) bad(`cell ${a.r} has cm="${a.cm}" without the metadata part`);
        if (a.cm !== undefined) facts.dynamic = true;
        cell = { type, ref: a.r ?? '', hasValue: false, isFormula: false };
        first = false;
      } else if (cell !== undefined && depth === 4 && name === 'v') {
        inValue = true;
        value = '';
        cell.hasValue = true;
      } else if (cell !== undefined && depth === 4 && name === 'f') {
        inFormula = true;
        formula = '';
        cell.isFormula = true;
        formulaAttrs = a;
      }
    },
    text(chunk) {
      if (inValue) value += chunk;
      else if (inFormula) formula += chunk;
    },
    close(name) {
      if (inValue && name === 'v' && cell !== undefined) {
        inValue = false;
        if (cell.type === 's') {
          facts.stringRefs++;
          if (!(int(value) < strings)) bad(`cell ${cell.ref} names the shared string "${value}" (${strings} strings)`);
        } else if (cell.type === 'n' && (value.trim() === '' || !Number.isFinite(Number(value)))) bad(`cell ${cell.ref} has the number "${value}"`);
        else if (cell.type === 'b' && value !== '0' && value !== '1') bad(`cell ${cell.ref} has the boolean "${value}"`);
        else if (cell.type === 'e' && !ERRORS.has(value)) bad(`cell ${cell.ref} has the error "${value}"`);
        else if (cell.type === 'str' && decodeStringEscapes(value).length > MAX_TEXT) bad(`cell ${cell.ref} has a text of ${decodeStringEscapes(value).length} characters`);
      } else if (inFormula && name === 'f' && cell !== undefined) {
        inFormula = false;
        if (formula.length > 8192) bad(`cell ${cell.ref} has a formula of ${formula.length} characters (at most 8192)`);
        if (formula.startsWith('=')) bad(`cell ${cell.ref} has a formula that starts with =`);
        if (formulaAttrs.t === 'array') {
          const box = boxOf(formulaAttrs.ref ?? '');
          const at = cellOf(cell.ref);
          if (box === undefined || at === undefined || box.startRow !== at.row || box.startCol !== at.col) bad(`cell ${cell.ref} has an array formula over "${formulaAttrs.ref ?? ''}", which does not start at the cell`);
          else arrays.push(box);
        } else if (formulaAttrs.t !== undefined && formulaAttrs.t !== 'normal' && formulaAttrs.t !== 'shared') bad(`cell ${cell.ref} has a formula of type "${formulaAttrs.t}"`);
      } else if (name === 'c' && depth === 3) cell = undefined;
      depth--;
    },
  });
  void first;
  if (!wellFormed) bad('sheetData is not well-formed');
  if (total.problems > 20) problems.push(`${part}: ${total.problems - 20} more problems in the cells`);
  return arrays;
}

function checkWorksheetBody(part: string, root: XmlElement, problems: string[], facts: SheetFacts): void {
  const kid = (name: string): XmlElement | undefined => root.children.find((c) => c.name === name);
  const dimension = kid('dimension');
  if (dimension !== undefined && boxOf(attr(dimension, 'ref')) === undefined) problems.push(`${part}: <dimension ref="${attr(dimension, 'ref')}"> is not a range`);
  const format = kid('sheetFormatPr');
  if (format === undefined || !(Number(format.attrs.defaultRowHeight) >= 0)) problems.push(`${part}: <sheetFormatPr> has no defaultRowHeight`);
  const cols = kid('cols')?.children ?? [];
  let lastMax = 0;
  for (const col of cols) {
    const min = int(col.attrs.min);
    const max = int(col.attrs.max);
    if (!(min >= 1 && max >= min && max <= MAX_COL) || min <= lastMax) problems.push(`${part}: <col min="${col.attrs.min}" max="${col.attrs.max}"> is out of order or outside the sheet`);
    lastMax = Math.max(lastMax, max);
    if (!(Number(col.attrs.width) >= 0 && Number(col.attrs.width) <= 255.01)) problems.push(`${part}: <col> width="${col.attrs.width ?? ''}" (0 to 255)`);
  }
  const merges = kid('mergeCells');
  if (merges !== undefined) {
    if (merges.attrs.count !== undefined && int(merges.attrs.count) !== merges.children.length) problems.push(`${part}: mergeCells count="${merges.attrs.count}" but ${merges.children.length} children`);
    const boxes: Array<{ ref: string; box: Box }> = [];
    for (const m of merges.children) {
      const box = boxOf(attr(m, 'ref'));
      if (box === undefined || (box.startRow === box.endRow && box.startCol === box.endCol)) problems.push(`${part}: mergeCell ref="${attr(m, 'ref')}" is not a range of more than one cell`);
      else boxes.push({ ref: attr(m, 'ref'), box });
    }
    for (const pair of overlapping(boxes)) problems.push(`${part}: merged ranges ${pair} overlap`);
  }
  const views = kid('sheetViews')?.children ?? [];
  if (views.length === 0) problems.push(`${part}: no sheetView`);
  for (const view of views) {
    if (view.attrs.workbookViewId === undefined) problems.push(`${part}: a sheetView has no workbookViewId`);
    if (view.attrs.tabSelected === '1') facts.selected++;
    const zoom = view.attrs.zoomScale;
    if (zoom !== undefined && !(int(zoom) >= 10 && int(zoom) <= 400)) problems.push(`${part}: zoomScale="${zoom}" (10 to 400)`);
    const pane = view.children.find((c) => c.name === 'pane');
    if (pane !== undefined) {
      const topLeft = cellOf(attr(pane, 'topLeftCell'));
      if (topLeft === undefined) problems.push(`${part}: pane topLeftCell="${attr(pane, 'topLeftCell')}" is not a cell`);
      if (pane.attrs.state === 'frozen' && int(pane.attrs.xSplit ?? '0') + int(pane.attrs.ySplit ?? '0') < 1) problems.push(`${part}: a frozen pane splits nothing`);
    }
  }
  const tab = kid('sheetPr')?.children.find((c) => c.name === 'tabColor');
  if (tab !== undefined && !/^[0-9A-F]{8}$/.test(attr(tab, 'rgb'))) problems.push(`${part}: tabColor rgb="${attr(tab, 'rgb')}" is not AARRGGBB`);
  const filter = kid('autoFilter');
  if (filter !== undefined) facts.autoFilter = attr(filter, 'ref');
}

/** Every problem found in the package: an empty list is a package whose parts are as the writer means them to be. */
export async function validateXlsxPackage(bytes: Uint8Array): Promise<string[]> {
  const c: Context = { problems: [], parts: [], texts: new Map(), rels: new Map(), overrides: new Map(), defaults: new Map() };
  const problems = c.problems;
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    return ['the bytes are not a zip'];
  }
  await checkZipAndTypes(zipEntryNames(bytes), zip, c);
  for (const [part, text] of c.texts) {
    const root = SCHEMA_ROOTS.find(([pattern]) => pattern.test(part))?.[1];
    if (root !== undefined) problems.push(...checkSchema(part, text, root));
  }
  checkRelationships(c);
  const book = checkWorkbook(c);
  const { formats, dxfs } = checkStyles(c);
  const strings = checkStrings(c);
  const parts = c.parts;
  const { texts, rels, overrides, defaults } = c;
  const hasMetadata = parts.includes('xl/metadata.xml');
  if (hasMetadata && !(rels.get('xl/_rels/workbook.xml.rels') ?? []).some((r) => r.type.endsWith('/sheetMetadata'))) problems.push('xl/metadata.xml is not named by the workbook');
  // docProps
  const app = parseXml(texts.get('docProps/app.xml') ?? '');
  if (app !== null && /Microsoft Excel/i.test(app.children.find((x) => x.name === 'Application')?.text ?? '')) problems.push('docProps/app.xml says the package was written by Microsoft Excel');
  const stats: SheetFacts = { stringRefs: 0, selected: 0, dynamic: false, autoFilter: undefined };
  const filters = new Map<number, string>();

  // worksheets, their comments and drawings
  const commentsNamed = new Map<string, number>();
  const vmlNamed = new Map<string, number>();
  const threadedNamed = new Map<string, number>();
  const shapeIds = new Set<number>();
  const blocksSeen = new Set<number>();
  const personIds = new Set<string>();
  for (const p of parseXml(texts.get('xl/persons/person.xml') ?? '')?.children ?? []) {
    const id = attr(p, 'id');
    if (!GUID.test(id) || personIds.has(id)) problems.push(`xl/persons/person.xml: person id "${id}" is not a GUID or is used twice`);
    personIds.add(id);
  }
  const sheetParts = parts.filter((p) => /^xl\/worksheets\/[^/]+\.xml$/.test(p));
  const sheetPartSet = new Set(sheetParts);
  const placed = new Map<string, number>();
  book.forEach((b, i) => {
    if (b.part !== undefined && !placed.has(b.part)) placed.set(b.part, i);
  });
  for (const part of book.map((b) => b.part).filter((p): p is string => p !== undefined)) if (!sheetPartSet.has(part)) problems.push(`${part} is named by the workbook and is not a worksheet part`);
  for (const part of sheetParts) {
    const text = texts.get(part) as string;
    // `sheetData` is checked as a stream and taken out of the text the tree is built from
    const open = text.indexOf('<sheetData');
    const close = text.indexOf('</sheetData>');
    const data = open >= 0 && close > open ? text.slice(open, close + '</sheetData>'.length) : '<sheetData/>';
    const rest = open >= 0 && close > open ? `${text.slice(0, open)}<sheetData/>${text.slice(close + '</sheetData>'.length)}` : text;
    const root = parseXml(rest);
    if (root === null || root.name !== 'worksheet') {
      problems.push(`${part} is not a worksheet`);
      continue;
    }
    if (!placed.has(part)) problems.push(`${part} is a worksheet that the workbook does not name`);
    let last = -1;
    let legacy: XmlElement | undefined;
    for (const child of root.children) {
      const at = WORKSHEET_ORDER.indexOf(child.name);
      if (at < 0) problems.push(`${part}: <${child.name}> is not a child of worksheet`);
      else if (at < last) problems.push(`${part}: <${child.name}> is out of order (after <${WORKSHEET_ORDER[last]}>)`);
      // (the schema has any number of `conditionalFormatting`: CT_Worksheet gives it maxOccurs unbounded)
      else if (at === last && child.name !== 'conditionalFormatting') problems.push(`${part}: more than one <${child.name}>`);
      last = Math.max(last, at);
      if (child.name === 'legacyDrawing') legacy = child;
    }
    if (!root.children.some((c) => c.name === 'sheetData')) problems.push(`${part}: no <sheetData>`);
    const facts: SheetFacts = { stringRefs: 0, selected: 0, dynamic: false, autoFilter: undefined };
    const arrays = checkSheetData(part, data, formats, strings, hasMetadata, problems, facts);
    checkWorksheetBody(part, root, problems, facts);
    checkConditionalFormatting(part, root, dxfs, problems);
    checkDataValidations(part, root, problems);
    const overlap = overlapping(arrays.map((box, i) => ({ ref: `array ${i + 1}`, box })));
    for (const pair of overlap) problems.push(`${part}: array formula ranges ${pair} overlap`);
    stats.stringRefs += facts.stringRefs;
    stats.selected += facts.selected;
    stats.dynamic ||= facts.dynamic;
    const index = placed.get(part) ?? -1;
    if (facts.autoFilter !== undefined) filters.set(index, facts.autoFilter);

    const sheetRels = rels.get(part.replace(/([^/]+)$/, '_rels/$1.rels')) ?? [];
    checkFiltersAndLinks(part, root, sheetRels, problems);
    checkFilterDxfs(part, root, dxfs, problems);
    // (an external relationship is a hyperlink, or one a kept element names (a linked object): the address is one that is kept, never a script)
    for (const r of sheetRels) if (r.external && !r.type.endsWith('/hyperlink') && !safeExternalTarget(r.target)) problems.push(`${part}: an external relationship to an address that is not kept (${r.type})`);
    const comments = sheetRels.filter((r) => r.type.endsWith('/comments'));
    const vml = sheetRels.filter((r) => r.type.endsWith('/vmlDrawing'));
    const threaded = sheetRels.filter((r) => r.type.endsWith('/threadedComment'));
    if (comments.length > 1) problems.push(`${part}: more than one comments relationship`);
    if (legacy !== undefined) {
      const id = legacy.rattrs?.id;
      const named = vml.find((r) => r.id === id);
      if (named === undefined) problems.push(`${part}: <legacyDrawing r:id="${id ?? ''}"> is not a vmlDrawing relationship of the sheet`);
    } else if (comments.length > 0) problems.push(`${part}: has comments and no <legacyDrawing>`);
    for (const r of comments) commentsNamed.set(r.target, (commentsNamed.get(r.target) ?? 0) + 1);
    for (const r of vml) vmlNamed.set(r.target, (vmlNamed.get(r.target) ?? 0) + 1);
    for (const r of threaded) threadedNamed.set(r.target, (threadedNamed.get(r.target) ?? 0) + 1);

    const cells = new Set<number>();
    const placeholders = new Set<string>();
    for (const r of comments) {
      if (overrides.get(r.target) !== COMMENTS_TYPE) problems.push(`${r.target} has not the comments content type`);
      checkComments(r.target, texts.get(r.target) ?? '', cells, problems, placeholders);
    }
    for (const r of vml) {
      if (!overrides.has(r.target) && defaults.get('vml') !== VML_TYPE) problems.push(`${r.target} has not the vmlDrawing content type`);
      // (the legacy drawing of a sheet with no notes is the form controls' or objects' own, kept as written: it is not checked as the shapes of notes)
      if (comments.length > 0) checkVml(r.target, texts.get(r.target) ?? '', cells, shapeIds, blocksSeen, problems);
    }
    for (const r of threaded) checkThreaded(r.target, texts.get(r.target) ?? '', personIds, placeholders, problems);
  }
  if (stats.selected > 1) problems.push(`${stats.selected} sheets have tabSelected (the workbook would open with them grouped)`);
  const sst = parseXml(texts.get('xl/sharedStrings.xml') ?? '');
  if (sst !== null && sst.attrs.count !== undefined && int(sst.attrs.count) !== stats.stringRefs) problems.push(`sharedStrings: count="${sst.attrs.count}" but the cells name a string ${stats.stringRefs} times`);
  if (hasMetadata && !stats.dynamic) problems.push('xl/metadata.xml is in the package and no cell has cm');
  // the filter of a sheet has its `_xlnm._FilterDatabase` name
  const names = parseXml(texts.get('xl/workbook.xml') ?? '')?.children.find((x) => x.name === 'definedNames')?.children ?? [];
  for (const [index] of filters) {
    if (!names.some((n) => n.attrs.name === '_xlnm._FilterDatabase' && n.attrs.localSheetId === String(index))) problems.push(`the sheet ${index} has an autoFilter and no _xlnm._FilterDatabase name`);
  }
  problems.push(...(await checkKeptParts(parts, zip, rels, overrides, defaults)));
  for (const part of parts) {
    if (/^xl\/comments[^/]*\.xml$/.test(part) && commentsNamed.get(part) !== 1) problems.push(`${part} is named by ${commentsNamed.get(part) ?? 0} sheets (one is right)`);
    if (/^xl\/drawings\/[^/]*\.vml$/.test(part) && vmlNamed.get(part) !== 1) problems.push(`${part} is named by ${vmlNamed.get(part) ?? 0} sheets (one is right)`);
    if (/^xl\/threadedComments\/[^/]*\.xml$/.test(part) && threadedNamed.get(part) !== 1) problems.push(`${part} is named by ${threadedNamed.get(part) ?? 0} sheets (one is right)`);
  }
  return problems;
}

/** The parts the writer makes itself: everything else in a package is content kept as written (S15). */
const WRITER_PARTS: readonly RegExp[] = [
  /^\[Content_Types\]\.xml$/,
  /\.rels$/,
  /^docProps\/(app|core)\.xml$/,
  /^xl\/(workbook|styles|sharedStrings|metadata)\.xml$/,
  /^xl\/worksheets\/sheet\d+\.xml$/,
  /^xl\/comments\d+\.xml$/,
  /^xl\/threadedComments\/threadedComment\d+\.xml$/,
  /^xl\/persons\/person\.xml$/,
  /^xl\/drawings\/vmlDrawing\d+\.vml$/,
];

/**
 * What a part kept as written has to be, and nothing more (the part is the file's, not checked against the schema): its name is a safe part name, the part
 * is within the size caps of the import (one part, all of them, how many), every relationship of it names a part of the package or an address that is kept,
 * and no part holds a DOCTYPE, an entity declaration or a processing instruction (by its content).
 */
async function checkKeptParts(parts: string[], zip: JSZip, rels: ReadonlyMap<string, Array<{ type: string; target: string; external: boolean }>>, overrides: ReadonlyMap<string, string>, defaults: ReadonlyMap<string, string>): Promise<string[]> {
  const problems: string[] = [];
  const kept = parts.filter((p) => !WRITER_PARTS.some((re) => re.test(p)));
  if (kept.length > DEFAULT_IMPORT_LIMITS.maxOpaqueParts) problems.push(`${kept.length} parts are kept as written (at most ${DEFAULT_IMPORT_LIMITS.maxOpaqueParts})`);
  let total = 0;
  const lower = new Set<string>();
  for (const part of kept) {
    if (isUnsafePartName(part) || part.length > 260 || /[^A-Za-z0-9._/-]/.test(part)) problems.push(`${part} is a kept part with a name that is not a plain part name`);
    if (lower.has(part.toLowerCase())) problems.push(`${part} is a kept part whose name another part has in another case`);
    lower.add(part.toLowerCase());
    const size = declaredEntrySize(zip.files[part] as JSZip.JSZipObject);
    // a kept part is written as it came, so by its content (not its name or type: VML, UTF-16, a byte order mark, an XML part under any extension) it has no
    // DOCTYPE, entity declaration or processing instruction (a part over the size cap is told below and is not read)
    const markup = size > DEFAULT_IMPORT_LIMITS.maxOpaquePartBytes ? undefined : unsafeBytes(await (zip.files[part] as JSZip.JSZipObject).async('uint8array'), overrides.get(part) ?? defaults.get(part.slice(part.lastIndexOf('.') + 1).toLowerCase()) ?? '');
    if (markup !== undefined) problems.push(`${part} is a kept part that holds ${markup}`);
    total += size;
    if (size > DEFAULT_IMPORT_LIMITS.maxOpaquePartBytes) problems.push(`${part} is a kept part of ${size} bytes (at most ${DEFAULT_IMPORT_LIMITS.maxOpaquePartBytes})`);
  }
  if (total > DEFAULT_IMPORT_LIMITS.maxOpaqueTotalBytes) problems.push(`the kept parts are ${total} bytes together (at most ${DEFAULT_IMPORT_LIMITS.maxOpaqueTotalBytes})`);
  for (const [relsPart, list] of rels) {
    const owner = relsPart.replace(/_rels\/([^/]+)\.rels$/, '$1');
    if (!kept.includes(owner)) continue;
    for (const r of list) if (r.external && !safeExternalTarget(r.target)) problems.push(`${owner}: a relationship to an address that is not kept (${r.type})`);
  }
  return problems;
}

/** The threaded comments of a sheet: ids, parents, persons, cells, and the placeholder note each thread has. */
function checkThreaded(part: string, text: string, persons: ReadonlySet<string>, placeholders: ReadonlySet<string>, problems: string[]): void {
  const root = parseXml(text);
  if (root === null || root.name !== 'ThreadedComments') {
    problems.push(`${part}: the root is not <ThreadedComments>`);
    return;
  }
  const ids = new Map<string, XmlElement>();
  for (const c of root.children) {
    const id = attr(c, 'id');
    if (c.name !== 'threadedComment') problems.push(`${part}: <${c.name}> in ThreadedComments`);
    else if (!GUID.test(id) || ids.has(id)) problems.push(`${part}: comment id "${id}" is not a GUID or is used twice`);
    ids.set(id, c);
    if (cellOf(attr(c, 'ref')) === undefined) problems.push(`${part}: ref "${attr(c, 'ref')}" is not a cell`);
    if (!persons.has(attr(c, 'personId'))) problems.push(`${part}: personId "${attr(c, 'personId')}" is not a person of the package`);
    if (c.attrs.dT !== undefined && Number.isNaN(Date.parse(`${c.attrs.dT}${/Z|[+-]\d\d:\d\d$/.test(c.attrs.dT) ? '' : 'Z'}`))) problems.push(`${part}: dT "${c.attrs.dT}" is not a date`);
    if (c.children.filter((k) => k.name === 'text').length !== 1) problems.push(`${part}: comment ${id} has not exactly one <text>`);
    if (commentText(c).length > MAX_TEXT || c.children.some((k) => k.name === 'text' && k.text.length > MAX_TEXT)) problems.push(`${part}: comment ${id} is over ${MAX_TEXT} characters`);
  }
  for (const [id, c] of ids) {
    const parent = c.attrs.parentId;
    if (parent === undefined) {
      if (!placeholders.has(`tc=${id}`)) problems.push(`${part}: thread ${id} has no placeholder note (author tc=${id})`);
    } else {
      const root0 = ids.get(parent);
      if (root0 === undefined || root0.attrs.parentId !== undefined || root0.attrs.ref !== c.attrs.ref) problems.push(`${part}: reply ${id} names ${parent}, which is not a root thread comment of the same cell`);
    }
  }
}

/** The comments part: its order, cells, authors and text; the cells it holds are added to `cells` (row * MAX_COL + col). */
function checkComments(part: string, text: string, cells: Set<number>, problems: string[], placeholders: Set<string>): void {
  const root = parseXml(text);
  if (root === null || root.name !== 'comments' || root.ns !== MAIN) {
    problems.push(`${part}: the root is not <comments> in the spreadsheetml namespace`);
    return;
  }
  const order = root.children.map((c) => c.name);
  if (order[0] !== 'authors' || order[1] !== 'commentList' || order.length !== 2) problems.push(`${part}: the children are <${order.join('>, <')}> (authors, then commentList)`);
  const authors = root.children.find((c) => c.name === 'authors')?.children.filter((c) => c.name === 'author') ?? [];
  const refs = new Set<string>();
  for (const comment of root.children.find((c) => c.name === 'commentList')?.children ?? []) {
    if (comment.name !== 'comment') {
      problems.push(`${part}: <${comment.name}> in commentList`);
      continue;
    }
    const ref = attr(comment, 'ref');
    const cell = cellOf(ref);
    if (cell === undefined) problems.push(`${part}: ref "${ref}" is not a cell of the sheet`);
    else cells.add(cell.row * MAX_COL + cell.col);
    if (refs.has(ref)) problems.push(`${part}: two comments for ${ref}`);
    refs.add(ref);
    const author = attr(comment, 'authorId');
    const authorName = authors[Number(author)]?.text ?? '';
    if (authorName.startsWith('tc=')) placeholders.add(authorName);
    if (!/^\d+$/.test(author) || Number(author) >= authors.length) problems.push(`${part}: authorId "${author}" of ${ref} is not in the ${authors.length} authors`);
    if (comment.attrs.shapeId !== undefined && !/^\d+$/.test(comment.attrs.shapeId)) problems.push(`${part}: shapeId "${comment.attrs.shapeId}" of ${ref} is not an unsigned integer`);
    if (comment.children.filter((c) => c.name === 'text').length !== 1) problems.push(`${part}: ${ref} has not exactly one <text>`);
    const length = commentText(comment).length;
    if (length > MAX_TEXT) problems.push(`${part}: the text of ${ref} is ${length} characters (at most ${MAX_TEXT})`);
  }
}

/** The VML drawing of notes: ids and blocks (unique over the package: `shapeIds`, `blocksSeen`), anchors, and the cells against the comments part's. */
function checkVml(part: string, text: string, cells: Set<number>, shapeIds: Set<number>, blocksSeen: Set<number>, problems: string[]): void {
  const idmap = /<o:idmap\b[^>]*\bdata="([^"]*)"/.exec(text)?.[1];
  const blocks = (idmap ?? '').split(',').map(Number);
  if (idmap === undefined || blocks.some((b) => !Number.isInteger(b) || b < 1)) problems.push(`${part}: o:idmap data "${idmap ?? ''}" is not a list of positive integers`);
  for (const block of blocks) {
    if (blocksSeen.has(block)) problems.push(`${part}: id block ${block} is used by another drawing`);
    blocksSeen.add(block);
  }
  const shapeCells = new Set<number>();
  let shapes = 0;
  for (const m of text.matchAll(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
    shapes++;
    const id = /\bid="_x0000_s(\d+)"/.exec(m[1])?.[1];
    if (id === undefined) problems.push(`${part}: a shape has no id of the form _x0000_s<N>`);
    else {
      const n = Number(id);
      if (shapeIds.has(n)) problems.push(`${part}: shape id ${n} is used twice in the package`);
      shapeIds.add(n);
      if (!blocks.includes(Math.floor(n / 1024))) problems.push(`${part}: shape id ${n} is not in an idmap block (${blocks.join(',')})`);
    }
    if (!/<x:ClientData ObjectType="Note">/.test(m[2])) problems.push(`${part}: a shape is not a Note`);
    const row = /<x:Row>(\d+)<\/x:Row>/.exec(m[2])?.[1];
    const col = /<x:Column>(\d+)<\/x:Column>/.exec(m[2])?.[1];
    if (row === undefined || col === undefined || Number(row) >= MAX_ROW || Number(col) >= MAX_COL) problems.push(`${part}: a shape has no Row and Column inside the sheet`);
    else shapeCells.add(Number(row) * MAX_COL + Number(col));
    const anchor = /<x:Anchor>([^<]*)<\/x:Anchor>/.exec(m[2])?.[1];
    if (anchor === undefined || !/^\s*\d+(\s*,\s*\d+){7}\s*$/.test(anchor)) problems.push(`${part}: the anchor "${anchor ?? ''}" is not eight integers`);
  }
  if (shapes !== shapeCells.size) problems.push(`${part}: two shapes on one cell`);
  const same = shapeCells.size === cells.size && [...cells].every((c) => shapeCells.has(c));
  if (!same) problems.push(`${part}: its ${shapeCells.size} cell(s) are not the ${cells.size} of the comments part`);
}
