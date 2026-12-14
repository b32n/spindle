/**
 * The round-trip half of launch-bar row L6 (plan section 7.3: "codes that survive a round trip >= 95%"). For each number-format code of
 * the conformance table: a one-cell-per-code workbook is written here with the code in its `styles.xml` (a zip writer of the harness's
 * own), read by the importer, written by the exporter (`exportToXlsx`), read again and written again, all through the harness API
 * (`XlsxEditorApi`). The code is read back from what each export wrote, by the readers of this file (no call into the number-format
 * table or the importer's code mapping).
 *
 * A code SURVIVES when the first export carries it, and the second export carries the same one (a code that changes again on the next
 * round trip has not settled), and the first export's code is
 *
 * - IDENTICAL to the source code (the string, character for character), or
 * - an EQUIVALENT by a normalisation: a listed pair of spellings counts only when the editor's own formatter shows the same text for the
 *   source code and for the code that came back, on every sample value (`SAMPLE_VALUES`). A change that shows differently is a CHANGE,
 *   whatever the pair is called. The two kinds are counted separately and both figures are printed.
 *
 * The built-in ids are decoded with a copy of the editor's en-US spellings of them (`BUILTIN`), the harness's own.
 */
import type { XlsxEditorApi } from '../xlsx-fidelity/api';
import { formatValue } from '../../packages/sheets-core/src/number-format';
import { buildZip, readZipText } from './probe-zip';

/**
 * The editor's en-US spellings of the built-in ids the exporter may write (ECMA-376 Part 1, 18.8.30 names the ids; the spellings are not
 * its text: 14 and 22 are the en-US display forms, 37 to 40 and 47 the spellings Excel writes).
 */
const BUILTIN: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00',
  5: '"$"#,##0_);\\("$"#,##0\\)', 6: '"$"#,##0_);[Red]\\("$"#,##0\\)', 7: '"$"#,##0.00_);\\("$"#,##0.00\\)', 8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
  9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm',
  37: '#,##0_);(#,##0)', 38: '#,##0_);[Red](#,##0)', 39: '#,##0.00_);(#,##0.00)', 40: '#,##0.00_);[Red](#,##0.00)',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)', 42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)', 44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
};

/**
 * The pairs that may count as a normalisation, if the formatter shows the same for both. `mm-dd-yy` is a custom code (id 164 and up) that
 * comes back as the custom `m/d/yyyy`: the editor shows 45000.5 as `03-15-23` before and `3/15/2023` after, so it is a change.
 */
export const NORMALISATIONS: ReadonlyArray<{ from: string; to: string }> = [{ from: 'mm-dd-yy', to: 'm/d/yyyy' }];

/** The values the formatter is asked to show a code and its normalised form with: a date with a time, a number, a negative, a fraction, zero. */
export const SAMPLE_VALUES: readonly number[] = [45000.5, 1234.5, -1234.5, 0.25, 0];

const display = (code: string, value: number): string => formatValue(value, code, { dateSystem: 1900 }).text;

/** True when the editor's formatter shows the same text for both codes on every sample value. */
export const sameDisplay = (a: string, b: string): boolean => SAMPLE_VALUES.every((v) => display(a, v) === display(b, v));

export const ROUNDTRIP_BAR_PERCENT = 95;

export type RoundtripStatus = 'identical' | 'normalised' | 'changed' | 'unsettled' | 'lost';

export interface CodeResult {
  /** The position of the code in the table (1 up), by first occurrence. */
  id: number;
  code: string;
  /** The code the first export carries (`null`: the cell has no format there or the package could not be read). */
  after: string | null;
  /** The code the second export carries. */
  again: string | null;
  status: RoundtripStatus;
}

const escapeAttr = (s: string): string => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const unescapeAttr = (s: string): string =>
  s.replace(/&#(x[0-9a-f]+|\d+);/gi, (_m, n: string) => String.fromCodePoint(n[0] === 'x' || n[0] === 'X' ? parseInt(n.slice(1), 16) : Number(n))).replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const FIRST_CUSTOM = 164;

/** A workbook of one sheet: cell A<n> holds 1234.5 with its own cell format, whose number format is the n-th code (a custom format, however the code reads). */
export function codesWorkbook(codes: string[]): Uint8Array {
  const formats = codes.map((c, i) => `<numFmt numFmtId="${FIRST_CUSTOM + i}" formatCode="${escapeAttr(c)}"/>`).join('');
  const xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>', ...codes.map((_c, i) => `<xf numFmtId="${FIRST_CUSTOM + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`)];
  const cells = codes.map((_c, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${i + 1}"><v>1234.5</v></c></row>`).join('');
  return buildZip([
    { name: '[Content_Types].xml', data: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>` },
    { name: '_rels/.rels', data: `${XML}<Relationships xmlns="${NS_REL}"><Relationship Id="rId1" Type="${NS_OD}/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: 'xl/workbook.xml', data: `${XML}<workbook xmlns="${NS}" xmlns:r="${NS_OD}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: `${XML}<Relationships xmlns="${NS_REL}"><Relationship Id="rId1" Type="${NS_OD}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${NS_OD}/styles" Target="styles.xml"/></Relationships>` },
    { name: 'xl/styles.xml', data: `${XML}<styleSheet xmlns="${NS}"><numFmts count="${codes.length}">${formats}</numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs></styleSheet>` },
    { name: 'xl/worksheets/sheet1.xml', data: `${XML}<worksheet xmlns="${NS}"><sheetData>${cells}</sheetData></worksheet>` },
  ]);
}

/** The code of cell `A<row>` as the package says it: the cell's `s`, that format's `numFmtId`, and that id's code (a custom one from `numFmts`, a built-in one from the ECMA table). `null` when the package does not say. */
export function codesOf(bytes: Uint8Array, rows: number): Array<string | null> {
  const parts = readZipText(bytes);
  const styles = parts.get('xl/styles.xml') ?? '';
  const sheet = parts.get('xl/worksheets/sheet1.xml') ?? '';
  const custom = new Map<number, string>();
  for (const m of styles.matchAll(/<numFmt\b[^>]*?\bnumFmtId="(\d+)"[^>]*?\bformatCode="([^"]*)"/g)) custom.set(Number(m[1]), unescapeAttr(m[2]));
  const cellXfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? '';
  const xfs = [...cellXfs.matchAll(/<xf\b([^>]*?)\/?>/g)].map((m) => Number(/\bnumFmtId="(\d+)"/.exec(m[1])?.[1] ?? 0));
  const styleOf = new Map<number, number>();
  for (const m of sheet.matchAll(/<c\b([^>]*)>/g)) {
    const r = /\br="A(\d+)"/.exec(m[1]);
    if (r) styleOf.set(Number(r[1]), Number(/\bs="(\d+)"/.exec(m[1])?.[1] ?? 0));
  }
  return Array.from({ length: rows }, (_v, i) => {
    const style = styleOf.get(i + 1);
    if (style === undefined || xfs[style] === undefined) return null;
    const id = xfs[style];
    return custom.get(id) ?? BUILTIN[id] ?? null;
  });
}

/** How one code ended: pure, so the tests can feed it any pair (and any list of candidate normalisations). */
export function classify(code: string, after: string | null, again: string | null, candidates: ReadonlyArray<{ from: string; to: string }> = NORMALISATIONS): RoundtripStatus {
  if (after === null) return 'lost';
  const equal = after === code;
  const equivalent = !equal && candidates.some((n) => n.from === code && n.to === after) && sameDisplay(code, after);
  if (!equal && !equivalent) return 'changed';
  return again === after ? (equal ? 'identical' : 'normalised') : 'unsettled';
}

/** The codes (distinct, in order) through two round trips of the editor. */
export async function roundtripCodes(api: XlsxEditorApi, codes: string[]): Promise<CodeResult[]> {
  const cycle = async (bytes: Uint8Array): Promise<Uint8Array> => {
    const workbook = api.createWorkbook();
    await api.importFromXlsx(bytes, workbook);
    return api.exportToXlsx(workbook);
  };
  const first = await cycle(codesWorkbook(codes));
  const second = await cycle(first);
  const after = codesOf(first, codes.length);
  const again = codesOf(second, codes.length);
  return codes.map((code, i) => ({ id: i + 1, code, after: after[i], again: again[i], status: classify(code, after[i], again[i]) }));
}

export interface RoundtripStats {
  total: number;
  identical: number;
  normalised: number;
  /** The codes that did not survive. */
  failed: CodeResult[];
  /** Survived (identical or normalised) as a percent of the total, one decimal. */
  percent: string;
  /** The same without the normalised ones. */
  percentIdentical: string;
  /** The bar, by integer comparison: survived * 100 >= 95 * total. */
  met: boolean;
}

const tenth = (n: number, total: number): string => (total === 0 ? '0.0%' : `${(Math.floor((n * 1000) / total) / 10).toFixed(1)}%`);

export function roundtripStats(results: CodeResult[]): RoundtripStats {
  const identical = results.filter((r) => r.status === 'identical').length;
  const norm = results.filter((r) => r.status === 'normalised').length;
  const survived = identical + norm;
  return {
    total: results.length,
    identical,
    normalised: norm,
    failed: results.filter((r) => r.status !== 'identical' && r.status !== 'normalised'),
    percent: tenth(survived, results.length),
    percentIdentical: tenth(identical, results.length),
    met: results.length > 0 && survived * 100 >= ROUNDTRIP_BAR_PERCENT * results.length,
  };
}

/** The generated page: the definition, every code that did not survive and every code that survived by normalisation. */
export function renderRoundtripPage(results: CodeResult[]): string {
  const s = roundtripStats(results);
  const shown = NORMALISATIONS.map((n) => `\`${n.from}\` shows ${display(n.from, SAMPLE_VALUES[0])} and \`${n.to}\` shows ${display(n.to, SAMPLE_VALUES[0])} for ${SAMPLE_VALUES[0]}`).join('; ');
  const cell = (t: string | null): string => (t === null ? '(none)' : `\`${t.replace(/\|/g, '\\|')}\``);
  const row = (r: CodeResult): string => `| ${r.id} | ${cell(r.code)} | ${cell(r.after)} | ${cell(r.again)} | ${r.status} |`;
  return [
    '# Launch readiness: number-format codes through a round trip',
    '',
    '<!-- Generated by `npm run launch:scoreboard -- --write`; do not edit by hand. -->',
    '',
    `The round-trip half of launch row L6 (see [the launch readiness page](launch-readiness.md)). Each distinct code of the number-format conformance table is put on a cell of a workbook written by \`scripts/launch/roundtrip.ts\`, read by the importer, written by the exporter, read again and written again (the harness API, the real code paths). The code is read back from each export's \`styles.xml\`. A code **survives** when the first export carries it and the second export carries the same one, and it is identical to the source code (character for character) or an equivalent by a normalisation (a listed pair counts only when the editor's own formatter shows the same text for both on the sample values ${SAMPLE_VALUES.join(', ')}: ${shown}). The normalised ones are counted apart from the identical ones.`,
    '',
    `${s.total} codes: ${s.identical} identical (${s.percentIdentical}), ${s.normalised} by normalisation, ${s.failed.length} did not survive. Survived: ${s.identical + s.normalised} of ${s.total} (${s.percent}); the bar is ${ROUNDTRIP_BAR_PERCENT}%.`,
    '',
    '## Codes that did not survive',
    '',
    ...(s.failed.length === 0 ? ['None.'] : ['| Id | Source code | After the first export | After the second | End |', '|---|---|---|---|---|', ...s.failed.map(row)]),
    '',
    '## Codes that survived by normalisation',
    '',
    ...(s.normalised === 0 ? ['None.'] : ['| Id | Source code | After the first export | After the second | End |', '|---|---|---|---|---|', ...results.filter((r) => r.status === 'normalised').map(row)]),
    '',
  ].join('\n');
}
