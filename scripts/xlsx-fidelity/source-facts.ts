/**
 * What the claims of `loss-claims.ts` read from a source package beyond the presence of a part: the formulas of the sheets, the cell
 * formats in use, the addresses of hyperlinks and the defined names. Each reader is the harness's own, written from the file format
 * (the element and attribute names of the sheet, styles and workbook parts) and from the rules the loss catalogue states; none of them
 * calls the importer or its loss detector. The one thing that is not in the file is the editor's function table, which comes in as an
 * argument (`LossEnv`): it is looked up in the editor's catalogue of functions, a list of its own and not the importer's report.
 */
import { isWellFormed, type OoxmlParts } from '../fidelity-core/ooxml-package';
import { unescapeXml } from './values';

/** What the editor knows that a package cannot say: the names of the functions its formula engine has (upper case). */
export interface LossEnv {
  functions: ReadonlySet<string>;
}

const SHEET = /^xl\/worksheets\/[^/]+\.xml$/;
const NS = '(?:[\\w.-]+:)?';

/** The sheet parts of a package, in name order. */
export const sheetParts = (parts: OoxmlParts): Array<[string, string]> =>
  Object.entries(parts.xml)
    .filter(([name]) => SHEET.test(name))
    .sort(([a], [b]) => a.localeCompare(b));

/** An attribute of a start tag as written (`undefined` when absent), with the entities decoded. */
export const attrOf = (tag: string, name: string): string | undefined => {
  const m = new RegExp(`\\b${name.replace(/[:.]/g, '\\$&')}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  return m === null ? undefined : unescapeXml(m[1] ?? m[2]);
};

/** An XSD boolean read as true: `1` or `true`. */
export const isOn = (value: string | undefined): boolean => value === '1' || value === 'true';

// ---- formulas ---------------------------------------------------------------------------------------------------------------------

export interface SourceFormula {
  /** The text of the formula as the file has it (a shared formula's follower has the text of its first cell). */
  text: string;
  /** `t` of the `f` element: `array`, `shared`, `dataTable` or none. */
  type: string | undefined;
  /** The cell has a cell-metadata index (`cm`): the mark of a dynamic array. */
  hasMetadata: boolean;
}

/** Every formula cell of every sheet of a package. */
export function sourceFormulas(parts: OoxmlParts): SourceFormula[] {
  const out: SourceFormula[] = [];
  for (const [, xml] of sheetParts(parts)) {
    const masters = new Map<string, string>();
    for (const cell of xml.matchAll(new RegExp(`<${NS}c\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NS}c>)`, 'g'))) {
      const f = new RegExp(`<${NS}f\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NS}f>)`).exec(cell[2] ?? '');
      if (f === null) continue;
      const type = attrOf(f[1], 't');
      const si = attrOf(f[1], 'si');
      let text = unescapeXml(f[2] ?? '');
      if (type === 'shared' && si !== undefined) {
        if (text !== '') masters.set(si, text);
        else text = masters.get(si) ?? '';
      }
      out.push({ text, type, hasMetadata: attrOf(cell[1], 'cm') !== undefined });
    }
  }
  return out;
}

/** The text of a formula with its string literals (`"..."`, a quote doubled inside) blanked. */
const withoutStrings = (text: string): string => text.replace(/"(?:[^"]|"")*"/g, ' ');

/** The formula's calls: upper-cased function names, the `_xlfn.` and `_xlws.` prefixes of future functions taken off, the calls of a LET or LAMBDA parameter (`_xlpm.`) left out. Names of sheets and the text of brackets are not calls. */
export function functionsOf(formula: string): string[] {
  const bare = withoutStrings(formula).replace(/'(?:[^']|'')*'/g, ' ').replace(/\[[^\]]*\]/g, ' ');
  const names = [...bare.matchAll(/(?<![\w.$])([A-Za-z_\\][\w.]*)\s*\(/g)].map((m) => m[1]).filter((n) => !/^_xlpm\./i.test(n));
  return [...new Set(names.map((n) => n.replace(/^(?:_xl(?:fn|ws)\.)+/i, '').toUpperCase()))];
}

/** The calls that make a result depend on the time or on chance, or that read a reference made from text: the volatile functions. */
export const VOLATILE = new Set(['NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'OFFSET', 'INDIRECT', 'INFO']);

/** A reference into another workbook: a number in brackets that starts a reference (`[1]Sheet1!A1`, `'[2]Data'!B2`), not a column of a table (`Sales[2024]`). */
export const hasExternalReference = (formula: string): boolean => /(?<![\w.\]])\[\d+\](?=[\w'.!\\])/.test(withoutStrings(formula));

/** A table reference: a column or a part of a table by its name (`Sales[Total]`, `Sales[[#Headers],[Total]]`) or the marks that only a table reference has (`[#This Row]`, `[@Col]`). */
export function hasTableReference(formula: string): boolean {
  const bare = withoutStrings(formula).replace(/'(?:[^']|'')*'/g, ' ');
  return /\[[#@]/.test(bare) || /(?<![\w.])[A-Za-z_\\][\w.\\]*\[/.test(bare);
}

/** A formula the editor cannot calculate by what the file shows: it calls a function the editor does not have, reads a table, or reads another workbook. */
export const isUncalculable = (formula: string, env: LossEnv): boolean =>
  functionsOf(formula).some((fn) => !env.functions.has(fn)) || hasTableReference(formula) || hasExternalReference(formula);

// ---- cell formats in use ----------------------------------------------------------------------------------------------------------

/** The pattern types of the file format (ST_PatternType) that are not `none` or `solid`. */
const PATTERNS = new Set([
  'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal',
  'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625',
]);

/** The elements `item` that are the children of a group of the styles part (`fills` and `fill`, `borders` and `border`, `cellXfs` and `xf`), each as its start tag and its content. */
function groupItems(styles: string, group: string, item: string): Array<{ tag: string; body: string }> {
  const inner = new RegExp(`<${NS}${group}\\b[^>]*?(?:/>|>([\\s\\S]*?)</${NS}${group}>)`).exec(styles)?.[1] ?? '';
  return [...inner.matchAll(new RegExp(`<${NS}${item}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NS}${item}>)`, 'g'))].map((m) => ({ tag: m[1], body: m[2] ?? '' }));
}

/** The indexes of the cell formats that something in the sheets uses: a cell, a row with its own format, a column; and the default format (0), which every cell with none uses. */
export function usedFormats(parts: OoxmlParts): Set<number> {
  const used = new Set([0]);
  const add = (value: string | undefined): void => {
    if (value !== undefined && /^\d+$/.test(value)) used.add(Number(value));
  };
  for (const [, xml] of sheetParts(parts)) {
    for (const m of xml.matchAll(new RegExp(`<${NS}c\\b([^>]*)>`, 'g'))) add(attrOf(m[1], 's'));
    for (const m of xml.matchAll(new RegExp(`<${NS}row\\b([^>]*)>`, 'g'))) if (isOn(attrOf(m[1], 'customFormat'))) add(attrOf(m[1], 's'));
    for (const m of xml.matchAll(new RegExp(`<${NS}col\\b([^>]*)>`, 'g'))) add(attrOf(m[1], 'style'));
  }
  return used;
}

export interface StyleCounts {
  patternFill: number;
  gradientFill: number;
  diagonalBorder: number;
  approximateBorder: number;
  shrinkToFit: number;
  /** The distinct names of the named styles (other than Normal) that a used format is made from. */
  namedStyles: number;
}

/** How many of the cell formats in use have each of the styles facts the loss catalogue names. */
export function styleCounts(parts: OoxmlParts): StyleCounts {
  const styles = parts.xml['xl/styles.xml'] ?? '';
  const fills = groupItems(styles, 'fills', 'fill');
  const borders = groupItems(styles, 'borders', 'border');
  const formats = groupItems(styles, 'cellXfs', 'xf');
  const named = groupItems(styles, 'cellStyles', 'cellStyle').map((s) => ({ name: attrOf(s.tag, 'name'), xfId: attrOf(s.tag, 'xfId') }));
  const out: StyleCounts = { patternFill: 0, gradientFill: 0, diagonalBorder: 0, approximateBorder: 0, shrinkToFit: 0, namedStyles: 0 };
  const names = new Set<string>();
  for (const index of usedFormats(parts)) {
    const xf = formats[index];
    if (xf === undefined) continue;
    const fill = fills[Number(attrOf(xf.tag, 'fillId'))]?.body ?? '';
    const border = borders[Number(attrOf(xf.tag, 'borderId'))]?.body ?? '';
    const pattern = new RegExp(`<${NS}patternFill\\b([^>]*)`).exec(fill)?.[1] ?? '';
    if (PATTERNS.has(attrOf(pattern, 'patternType') ?? '')) out.patternFill++;
    if (new RegExp(`<${NS}gradientFill\\b`).test(fill)) out.gradientFill++;
    const diagonal = new RegExp(`<${NS}diagonal\\b([^>]*)`).exec(border)?.[1] ?? '';
    if (!['', 'none'].includes(attrOf(diagonal, 'style') ?? '')) out.diagonalBorder++;
    if ([...border.matchAll(new RegExp(`<${NS}(?:left|right|top|bottom)\\b([^>]*)`, 'g'))].some((m) => ['hair', 'slantDashDot'].includes(attrOf(m[1], 'style') ?? ''))) out.approximateBorder++;
    if (isOn(attrOf(new RegExp(`<${NS}alignment\\b([^>]*)`).exec(xf.body)?.[1] ?? '', 'shrinkToFit'))) out.shrinkToFit++;
    const xfId = attrOf(xf.tag, 'xfId') ?? '0';
    for (const s of named) if (s.xfId === xfId && xfId !== '0' && s.name !== undefined && s.name !== 'Normal') names.add(s.name);
  }
  out.namedStyles = names.size;
  return out;
}

// ---- hyperlinks -------------------------------------------------------------------------------------------------------------------

/** Longest address Excel accepts for a link, the limit the catalogue gives. */
export const MAX_ADDRESS_CHARS = 2083;
// eslint-disable-next-line no-control-regex
const INVISIBLE = /[\x00-\x1f\x7f-\x9f\xa0\u1680\u180e\u2000-\u200f\u2028-\u202f\u205f-\u2064\u2066-\u206f\u3000\ufeff\ufff9-\ufffb]/;

/** How the catalogue reads the external address of a link: `ok`, `encoded` (a plain space in a mail or phone address, kept as %20) or `unsafe` (anything else that is not an http, https, mail or phone address as written). */
export function addressKind(address: string): 'ok' | 'encoded' | 'unsafe' {
  const url = address.trim();
  const spaced = url.includes(' ');
  const mailOrPhone = /^(?:mailto|tel):/i.test(url);
  if (url === '' || url.length > MAX_ADDRESS_CHARS || INVISIBLE.test(url) || (spaced && !mailOrPhone)) return 'unsafe';
  const scheme = /^(?:https?|mailto|tel):/i.exec(url);
  if (scheme === null || url.length === scheme[0].length || /^(?:https?:\/\/(?:[/?#]|$)|(?:mailto|tel): )/i.test(url)) return 'unsafe';
  return spaced && url.split(' ').join('%20').length <= MAX_ADDRESS_CHARS ? 'encoded' : spaced ? 'unsafe' : 'ok';
}

/** The external address of every hyperlink of the sheets that names a relationship, by how the catalogue reads it. */
export function linkAddresses(parts: OoxmlParts): Array<'ok' | 'encoded' | 'unsafe'> {
  const out: Array<'ok' | 'encoded' | 'unsafe'> = [];
  for (const [name, xml] of sheetParts(parts)) {
    const rels = parts.xml[name.replace(/([^/]+)$/, '_rels/$1.rels')] ?? '';
    const targets = new Map<string, string>();
    for (const m of rels.matchAll(/<Relationship\b([^>]*)>/g)) {
      const id = attrOf(m[1], 'Id');
      if (id !== undefined && !targets.has(id)) targets.set(id, attrOf(m[1], 'Target') ?? '');
    }
    for (const m of xml.matchAll(new RegExp(`<${NS}hyperlink\\b([^>]*)>`, 'g'))) {
      const id = /\b[\w.-]+:id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(m[1]);
      const target = id === null ? undefined : targets.get(unescapeXml(id[1] ?? id[2]));
      if (target !== undefined) out.push(addressKind(target));
    }
  }
  return out;
}

// ---- defined names ----------------------------------------------------------------------------------------------------------------

/** The most characters of a name, and of what it refers to, that the editor keeps. */
const MAX_NAME_CHARS = 255;
const MAX_REFERS_TO_CHARS = 8192;

/** A column number of the sheet from its letters (A is 1); a cell has at most XFD (16,384). */
const columnNumber = (letters: string): number => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);

/** Whether a text is a name by the rules of the file format: starts with a letter, an underscore or a backslash, goes on with those, digits, periods and question marks, and is not a cell reference (`A1`, `XFD10`, `R1C1`, `R`, `C`). */
export function isValidName(name: string): boolean {
  if (name.length === 0 || name.length > MAX_NAME_CHARS || !/^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u.test(name)) return false;
  const cell = /^([A-Za-z]{1,3})(\d+)$/.exec(name);
  if (cell !== null && columnNumber(cell[1]) <= 16384 && Number(cell[2]) <= 1048576) return false;
  return !/^[Rr](?:\d+)?(?:[Cc](?:\d+)?)?$/.test(name) && !/^[Cc]$/.test(name);
}

/** How many of the names the package defines the editor leaves out (not a valid name, a repeat in its scope, no definition or one too long, a scope that is no sheet) or keeps as text (a definition it cannot calculate). Built-in names (`_xlnm.`) are not counted. */
export function problemNames(parts: OoxmlParts, env: LossEnv): { leftOut: number; textOnly: number } {
  const workbook = parts.xml['xl/workbook.xml'] ?? '';
  const sheets = [...workbook.matchAll(new RegExp(`<${NS}sheet\\b`, 'g'))].length;
  const seen = new Set<string>();
  const out = { leftOut: 0, textOnly: 0 };
  for (const m of workbook.matchAll(new RegExp(`<${NS}definedName\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NS}definedName>)`, 'g'))) {
    const name = attrOf(m[1], 'name') ?? '';
    if (name.startsWith('_xlnm.')) continue;
    const scope = attrOf(m[1], 'localSheetId');
    const refersTo = unescapeXml(m[2] ?? '').trim().replace(/^=/, '');
    const key = `${scope ?? 'workbook'}:${name.toUpperCase()}`;
    if (!isValidName(name) || refersTo === '' || refersTo.length > MAX_REFERS_TO_CHARS || seen.has(key) || (scope !== undefined && !(Number(scope) < sheets))) out.leftOut++;
    else {
      seen.add(key);
      if (isUncalculable(refersTo, env)) out.textOnly++;
    }
  }
  return out;
}

// ---- the sheets of the workbook ---------------------------------------------------------------------------------------------------

/** One relationship of the package: the part it is of, its type and target as written, and the part it names (`null` for an external target). */
interface Relation {
  id: string;
  from: string;
  type: string;
  target: string;
  resolved: string | null;
}

/** A relationship target resolved against the folder of the part its `.rels` describes (an absolute target from the package root; `null` when it climbs out of the package). */
function resolveTarget(folder: string[], target: string): string | null {
  const segs = target.startsWith('/') ? [] : [...folder];
  for (const seg of target.split('/')) {
    if (seg === '..') {
      if (segs.pop() === undefined) return null;
    } else if (seg !== '.' && seg !== '') segs.push(seg);
  }
  return segs.join('/');
}

/** Every relationship of every `.rels` part of the package. */
function relations(parts: OoxmlParts): Relation[] {
  const out: Relation[] = [];
  for (const [name, xml] of Object.entries(parts.xml)) {
    const m = /^(.*?)_rels\/([^/]*)\.rels$/.exec(name);
    if (m === null) continue;
    const from = m[2] === '' ? '' : `${m[1]}${m[2]}`;
    for (const r of xml.matchAll(/<Relationship\b([^>]*)>/g)) {
      const target = attrOf(r[1], 'Target') ?? '';
      const external = attrOf(r[1], 'TargetMode') === 'External';
      out.push({ id: attrOf(r[1], 'Id') ?? '', from, type: attrOf(r[1], 'Type') ?? '', target, resolved: external ? null : resolveTarget(m[1].split('/').filter(Boolean), target) });
    }
  }
  return out;
}

const typeEnd = (r: Relation): string => r.type.slice(r.type.lastIndexOf('/') + 1);

/**
 * Whether every worksheet of the workbook is hidden or the only visible sheets are chart sheets (a workbook needs a worksheet to show): the sheets
 * of `xl/workbook.xml` by the type of their relationship, a sheet visible unless its `state` says `hidden` or `veryHidden`. A workbook with no
 * worksheet at all is not this case.
 */
export function noVisibleWorksheet(parts: OoxmlParts): boolean {
  const workbook = parts.xml['xl/workbook.xml'] ?? '';
  const ids = new Map(relations(parts).filter((r) => r.from === 'xl/workbook.xml').map((r) => [r.id, typeEnd(r)] as const));
  const worksheets = [...workbook.matchAll(new RegExp(`<${NS}sheet\\b([^>]*)>`, 'g'))]
    .map((m) => ({ type: ids.get(/\br:id\s*=\s*["']([^"']*)["']/.exec(m[1])?.[1] ?? '') ?? '', hidden: ['hidden', 'veryHidden'].includes(attrOf(m[1], 'state') ?? '') }))
    .filter((s) => s.type === 'worksheet');
  return worksheets.length > 0 && worksheets.every((s) => s.hidden);
}

// ---- kept content that is not valid -----------------------------------------------------------------------------------------------

/** The parts of the kinds the workbook keeps as written: a drawing, a chart, a picture, a table, a pivot table or its cache, an external link, a control. */
const KEPT_PART = /^xl\/(?:drawings\/[^/]+\.xml|charts\/chart\d*\.xml|media\/[^/]+|tables\/table\d*\.xml|pivotTables\/pivotTable\d*\.xml|pivotCache\/[^/]+\.xml|externalLinks\/externalLink\d*\.xml|ctrlProps\/[^/]+\.xml)$/;
/** The relationship types (the last word of the type) of the kept kinds. */
const KEPT_TYPES = new Set(['drawing', 'chart', 'image', 'table', 'pivotTable', 'pivotCacheDefinition', 'pivotCacheRecords', 'externalLink', 'ctrlProp']);

/**
 * How many kept parts and relationships of a package are not valid, by the rules the catalogue names: a part of a kept kind that no relationship names, a
 * relationship of a kept kind to a part the package does not have, a drawing that two parts claim, a kept part that is not well-formed, an address a
 * drawing's relationship gives that is not a safe one, and what needs a macro, an ActiveX control or a data connection (a table with a query table, a
 * control that is an ActiveX part).
 */
export function invalidParts(parts: OoxmlParts): number {
  const rels = relations(parts);
  const named = new Set(rels.flatMap((r) => (r.resolved === null ? [] : [r.resolved])));
  let n = parts.names.filter((name) => KEPT_PART.test(name) && !named.has(name)).length;
  n += rels.filter((r) => KEPT_TYPES.has(typeEnd(r)) && r.resolved !== null && !parts.names.includes(r.resolved)).length;
  const claims = new Map<string, Set<string>>();
  for (const r of rels.filter((r) => typeEnd(r) === 'drawing' && r.resolved !== null)) claims.set(r.resolved as string, (claims.get(r.resolved as string) ?? new Set()).add(r.from));
  n += [...claims.values()].filter((from) => from.size > 1).length;
  n += Object.entries(parts.xml).filter(([name, xml]) => KEPT_PART.test(name) && !isWellFormed(xml)).length;
  n += rels.filter((r) => r.resolved === null && /^xl\/drawings\//.test(r.from) && typeEnd(r) === 'hyperlink' && addressKind(r.target) === 'unsafe').length;
  n += rels.filter((r) => (typeEnd(r) === 'queryTable' && /^xl\/tables\//.test(r.from)) || (typeEnd(r) === 'control' && /^xl\/activeX\//.test(r.resolved ?? ''))).length;
  return n;
}

// ---- kept ranges and anchors ------------------------------------------------------------------------------------------------------

/** Everything that could be what the report tells as invalid: a part of a kept kind or one that holds executable content or a data connection, and a relationship of a kept kind. */
export const invalidCandidates = (parts: OoxmlParts): number =>
  parts.names.filter((name) => KEPT_PART.test(name) || /^xl\/(?:activeX|queryTables)\//.test(name)).length + relations(parts).filter((r) => KEPT_TYPES.has(typeEnd(r))).length;

/** The form controls and embedded objects of the sheets (a control whose relationship is a control properties part, an object whose relationship is an embedded part): their anchors stay where the file put them when rows or columns are inserted or deleted. An ActiveX control is not kept and has no anchor. */
export function controlAnchors(parts: OoxmlParts): number {
  const rels = relations(parts);
  let n = 0;
  for (const [name, xml] of sheetParts(parts)) {
    const own = new Map(rels.filter((r) => r.from === name).map((r) => [r.id, r] as const));
    for (const m of xml.matchAll(new RegExp(`<${NS}(control|oleObject)\\b([^>]*)>`, 'g'))) {
      const rel = own.get(/\br:id\s*=\s*["']([^"']*)["']/.exec(m[2])?.[1] ?? '');
      if (rel !== undefined && rel.resolved !== null && typeEnd(rel) === (m[1] === 'control' ? 'ctrlProp' : 'oleObject')) n++;
    }
  }
  return n;
}

/** The kept content a range or an anchor may be told for: controls and embedded objects, and every kind of kept part and range (tables, pivot tables, drawings, sparklines, custom views, protected ranges, extensions). */
export const keptContent = (parts: OoxmlParts): number =>
  controlAnchors(parts) +
  parts.names.filter((name) => KEPT_PART.test(name) && !/^xl\/(?:media|externalLinks)\//.test(name)).length +
  sheetParts(parts).reduce((n, [, xml]) => n + (xml.match(new RegExp(`<${NS}(?:sparklineGroup|customSheetView|protectedRange)\\b`, 'g'))?.length ?? 0), 0);

/** The formulas of the sheets over the 8,192 characters the importer keeps (the formula is left out and the value kept). */
export const MAX_FORMULA_CHARS = 8192;
export const longFormulas = (parts: OoxmlParts): number => sourceFormulas(parts).filter((f) => f.text.length > MAX_FORMULA_CHARS).length;
