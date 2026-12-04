import type { SpreadsheetExportMetadata } from '@b32nio/spindle-shared/export/xlsx';
import { stripNotXml } from '../xml';
import { cutText, XML_DECLARATION, xmlText } from './xml';

// ---------------------------------------------------------------------------
// `docProps/core.xml` and `docProps/app.xml`. The package says what wrote it: `Spindle`, not an Excel that did not (the old writer's
// `Microsoft Excel` made a file claim an origin it does not have). The writer reads no clock: the dates are the ones the caller gives
// (`metadata.created` and `metadata.modified`), and a package without them has none, so the same workbook gives the same bytes.
// ---------------------------------------------------------------------------

const NS_CORE = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const NS_APP = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const NS_VT = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';

/** The name the package gives as its application when the caller gives none. */
export const DEFAULT_APPLICATION = 'Spindle';

/** `text` fit for an element: what XML cannot hold removed, escaped; `undefined` when nothing is left. */
const clean = (text: unknown, max = 255): string | undefined => {
  if (typeof text !== 'string') return undefined;
  const out = cutText(stripNotXml(text), max);
  return out === '' ? undefined : xmlText(out);
};

/** A date as W3CDTF in UTC (seconds), or `undefined` for anything that is not a valid date or has a year of more or fewer than four digits (`toISOString` writes `+010000-`, which is no W3CDTF). */
const stamp = (date: unknown): string | undefined =>
  date instanceof Date && !Number.isNaN(date.getTime()) && date.getUTCFullYear() >= 1 && date.getUTCFullYear() <= 9999 ? date.toISOString().replace(/\.\d{3}Z$/, 'Z') : undefined;

export function corePropertiesXml(m: SpreadsheetExportMetadata | undefined): string {
  const field = (tag: string, text: string | undefined): string => (text === undefined ? '' : `<${tag}>${text}</${tag}>`);
  const dated = (tag: string, date: unknown): string => {
    const time = stamp(date);
    return time === undefined ? '' : `<dcterms:${tag} xsi:type="dcterms:W3CDTF">${time}</dcterms:${tag}>`;
  };
  return (
    `${XML_DECLARATION}<cp:coreProperties xmlns:cp="${NS_CORE}" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    field('dc:title', clean(m?.title)) +
    field('dc:creator', clean(m?.creator)) +
    field('dc:description', clean(m?.description, 2000)) +
    dated('created', m?.created) +
    dated('modified', m?.modified) +
    '</cp:coreProperties>'
  );
}

/** `app.xml`: the application, its version when the caller names one, and the sheets' names (the titles of parts, as Excel lists them). */
export function appPropertiesXml(m: SpreadsheetExportMetadata | undefined, sheetNames: readonly string[]): string {
  const application = clean(m?.application) ?? DEFAULT_APPLICATION;
  const version = clean(m?.appVersion, 32);
  return (
    `${XML_DECLARATION}<Properties xmlns="${NS_APP}" xmlns:vt="${NS_VT}"><Application>${application}</Application>` +
    `<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>${sheetNames.length}</vt:i4></vt:variant></vt:vector></HeadingPairs>` +
    `<TitlesOfParts><vt:vector size="${sheetNames.length}" baseType="lpstr">${sheetNames.map((n) => `<vt:lpstr>${xmlText(n)}</vt:lpstr>`).join('')}</vt:vector></TitlesOfParts>` +
    `${version === undefined ? '' : `<AppVersion>${version}</AppVersion>`}</Properties>`
  );
}
