/**
 * What the claims of `loss-claims.ts` read from a source package beyond the presence of a part: the formulas of the sheets, the cell
 * formats in use, the addresses of hyperlinks and the defined names. Each reader is the harness's own, written from the file format
 * (the element and attribute names of the sheet, styles and workbook parts) and from the rules the loss catalogue states; none of them
 * calls the importer or its loss detector. The one thing that is not in the file is the editor's function table, which comes in as an
 * argument (`LossEnv`): it is looked up in the editor's catalogue of functions, a list of its own and not the importer's report.
 */
import type { OoxmlParts } from '../fidelity-core/ooxml-package';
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
