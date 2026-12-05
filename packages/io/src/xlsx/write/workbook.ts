import {
  DEFINED_NAME_MAX_REFERS_TO,
  MAX_DEFINED_NAMES,
  definedNameProblem,
  foldDefinedName,
  hasBuiltinPrefix,
  isKeptBuiltinName,
} from '@b32nio/spindle-shared';
import type { SpreadsheetDefinedName } from '@b32nio/spindle-shared/export/xlsx';
import { toFileFormula } from '../future-functions';
import { NOT_XML } from '../xml';
import type { WorkbookChild } from './opaque';
import { NS_MAIN, NS_R, XML_DECLARATION, xmlAttr, xmlText } from './xml';

// ---------------------------------------------------------------------------
// `workbook.xml`: the sheets (order, visibility), the defined names (names, print areas and titles, the filter ranges), the calculation
// settings, the date system and the view the workbook opens on.
// ---------------------------------------------------------------------------

/** How many names left out are worded one by one (the others are counted in one last message). */
const MAX_NAME_WARNINGS = 20;

/**
 * The `<definedNames>` element for the names given, or undefined when none can be written. Each name is checked again: a name the rules of
 * the file format and Excel refuse (`definedNameProblem`), a built-in other than the print area and titles, a name local to a sheet that
 * is not there (or a built-in with none), a definition empty, over the length limit or with a character XML cannot hold, and a name repeated
 * in its scope (the first stays) are left out, and so is everything past `MAX_DEFINED_NAMES`: the file keeps to the limits of the file format.
 * Each name (and each comment) left out is reported to `warn` (the first `MAX_NAME_WARNINGS` by name, then a count).
 */
export function definedNamesXml(names: readonly SpreadsheetDefinedName[] | undefined, sheetCount: number, warn?: (message: string) => void, extra: readonly string[] = []): string | undefined {
  const list = Array.isArray(names) ? names : [];
  const seen = new Set<string>();
  const out: string[] = [];
  let skipped = 0;
  const skip = (name: unknown, why: string, what = 'is not in the file'): void => {
    if (skipped++ < MAX_NAME_WARNINGS) warn?.(`The defined name "${String(name).slice(0, 64)}" ${what}: ${why}.`);
  };
  for (const entry of list) {
    if (out.length >= MAX_DEFINED_NAMES) {
      skip((entry as Partial<SpreadsheetDefinedName> | null)?.name, `a file holds at most ${MAX_DEFINED_NAMES} names`);
      continue;
    }
    if (typeof entry !== 'object' || entry === null) continue;
    const { name, formula, sheetIndex } = entry as Partial<SpreadsheetDefinedName>;
    if (typeof name !== 'string' || typeof formula !== 'string') continue;
    const local = sheetIndex !== undefined;
    if (local && !(Number.isInteger(sheetIndex) && (sheetIndex as number) >= 0 && (sheetIndex as number) < sheetCount)) {
      skip(name, 'the sheet it is local to is not in the file');
      continue;
    }
    const kept = isKeptBuiltinName(name);
    if (hasBuiltinPrefix(name) ? !kept || !local : definedNameProblem(name) !== undefined) {
      skip(name, 'a name the file format does not allow');
      continue;
    }
    const text = toFileFormula(formula.trim().replace(/^=/, ''));
    if (text.length === 0 || text.length > DEFINED_NAME_MAX_REFERS_TO || NOT_XML.test(text)) {
      skip(name, text.length === 0 ? 'it refers to nothing' : text.length > DEFINED_NAME_MAX_REFERS_TO ? `what it refers to is over ${DEFINED_NAME_MAX_REFERS_TO} characters in the file` : 'what it refers to has a character the file format cannot hold');
      continue;
    }
    const key = `${sheetIndex ?? 'w'}:${foldDefinedName(name)}`;
    if (seen.has(key)) {
      skip(name, 'another name of the same scope has it (names do not differ by case)');
      continue;
    }
    seen.add(key);
    // (cut to 255 characters without splitting a surrogate pair)
    const cut = typeof entry.comment === 'string' ? entry.comment.slice(0, 255).replace(/[\uD800-\uDBFF]$/, '') : '';
    const comment = cut.length > 0 && !NOT_XML.test(cut) ? cut : undefined;
    if (cut.length > 0 && comment === undefined) skip(name, 'its comment has a character the file format cannot hold', 'is written without its comment');
    out.push(
      `<definedName name="${xmlAttr(name)}"${comment === undefined ? '' : ` comment="${xmlAttr(comment)}"`}${entry.hidden === true ? ' hidden="1"' : ''}${local ? ` localSheetId="${sheetIndex}"` : ''}>${xmlText(text)}</definedName>`
    );
  }
  if (skipped > MAX_NAME_WARNINGS) warn?.(`${skipped - MAX_NAME_WARNINGS} more defined names or comments were left out of the file in the same way.`);
  out.push(...extra);
  return out.length === 0 ? undefined : `<definedNames>${out.join('')}</definedNames>`;
}


/** A sheet's name as a formula writes it before `!`: always in quotes, an apostrophe doubled. */
const quoted = (name: string): string => `'${name.replace(/'/g, "''")}'`;

/** The hidden name Excel keeps for the range of a sheet's filter (`_xlnm._FilterDatabase`, local to the sheet): `ref` is the range as `$A$1:$C$9`. */
export const filterDatabaseName = (sheetIndex: number, sheetName: string, ref: string): string =>
  `<definedName name="_xlnm._FilterDatabase" hidden="1" localSheetId="${sheetIndex}">${xmlText(quoted(sheetName))}!${ref}</definedName>`;

export interface WorkbookSheet {
  /** The name in the file. */
  name: string;
  /** Position in `sheets` of `workbook.xml.rels` (the id of the relationship that names the sheet's part). */
  relId: string;
  /** The `sheetId` of the entry: the sheet's place (1 to n), or the id the file gave it (kept content names sheets by it). */
  sheetId: number;
  state: 'hidden' | 'veryHidden' | undefined;
}

export interface WorkbookParts {
  sheets: WorkbookSheet[];
  /** Index (in `sheets`) of the sheet the workbook opens on. */
  active: number;
  date1904: boolean;
  names: string | undefined;
  /** The attributes of `calcPr` (always at least `calcId`). */
  calc: string;
  /** The elements kept as written (S15), each put where CT_Workbook has it. */
  kept?: Partial<Record<WorkbookChild, string>>;
}

export function workbookXml(w: WorkbookParts): string {
  return (
    `${XML_DECLARATION}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}">` +
    (w.date1904 ? '<workbookPr date1904="1"/>' : '') +
    (w.kept?.workbookProtection ?? '') +
    `<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="17000" firstSheet="0" activeTab="${w.active}"/></bookViews>` +
    `<sheets>${w.sheets.map((s) => `<sheet name="${xmlAttr(s.name)}" sheetId="${s.sheetId}"${s.state === undefined ? '' : ` state="${s.state}"`} r:id="${s.relId}"/>`).join('')}</sheets>` +
    (w.kept?.externalReferences ?? '') +
    (w.names ?? '') +
    `<calcPr ${w.calc}/>` +
    (w.kept?.oleSize ?? '') +
    (w.kept?.customWorkbookViews ?? '') +
    (w.kept?.pivotCaches ?? '') +
    (w.kept?.extLst ?? '') +
    '</workbook>'
  );
}

/** The metadata part Excel writes for dynamic-array formulas (`XLDAPR`): every cell marked `cm="1"` refers to its one entry. */
export const DYNAMIC_ARRAY_METADATA =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

