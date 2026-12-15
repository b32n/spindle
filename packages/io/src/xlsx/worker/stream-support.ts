import { zipOf, relsXml, MAIN_NS, REL_NS } from '../read/test-support';

// Builders of the packages the streaming tests read: a workbook of sheets whose XML a test writes cell by cell (so a test names the shape it is about:
// merges over cells already sent, a duplicate cell reference, a budget that cuts in the middle of a chunk), and a seeded generator of such sheets.

export interface SheetSpec {
  /** The `<sheetData>` rows (the text between `<sheetData>` and `</sheetData>`). */
  data: string;
  /** Elements before `<sheetData>`. */
  head?: string;
  /** Elements after `</sheetData>`: merges, links, filters, rules. */
  tail?: string;
  /** External hyperlink targets by relationship id. */
  links?: Record<string, string>;
}

export interface BookSpec {
  sheets: SheetSpec[];
  strings?: string[];
  /** The `<definedName>` elements of the workbook. */
  names?: string;
}

/** The bytes of a workbook package with the given sheets (`S1`, `S2`...) and shared strings. */
export async function book(spec: BookSpec): Promise<Uint8Array> {
  const files: Record<string, string> = {
    '_rels/.rels': relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `<workbook ${MAIN_NS} ${REL_NS}><sheets>${spec.sheets.map((_, i) => `<sheet name="S${i + 1}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>${spec.names === undefined ? '' : `<definedNames>${spec.names}</definedNames>`}</workbook>`,
  };
  const rels: Array<[string, string, string, string?]> = spec.sheets.map((_, i) => [`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`]);
  if (spec.strings !== undefined) {
    rels.push(['rIdS', 'sharedStrings', 'sharedStrings.xml']);
    files['xl/sharedStrings.xml'] = `<sst ${MAIN_NS} count="${spec.strings.length}" uniqueCount="${spec.strings.length}">${spec.strings.map((s) => `<si><t>${s}</t></si>`).join('')}</sst>`;
  }
  files['xl/_rels/workbook.xml.rels'] = relsXml(rels);
  spec.sheets.forEach((sheet, i) => {
    files[`xl/worksheets/sheet${i + 1}.xml`] = `<worksheet ${MAIN_NS} ${REL_NS}>${sheet.head ?? ''}<sheetData>${sheet.data}</sheetData>${sheet.tail ?? ''}</worksheet>`;
    if (sheet.links !== undefined) {
      files[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = relsXml(Object.entries(sheet.links).map(([id, target]) => [id, 'hyperlink', target, 'External'] as [string, string, string, string]));
    }
  });
  return zipOf(files);
}

/** `A1` style address of a 0-based row and column (the columns up to ZZ). */
export function address(row: number, col: number): string {
  let name = '';
  for (let c = col; c >= 0; c = Math.floor(c / 26) - 1) name = String.fromCharCode(65 + (c % 26)) + name;
  return `${name}${row + 1}`;
}

/** A row element with the given cell elements. */
export const rowOf = (r: number | undefined, ...cells: string[]): string => `<row${r === undefined ? '' : ` r="${r}"`}>${cells.join('')}</row>`;

/** A number cell at a 0-based position. */
export const num = (row: number, col: number, value: number | string = row * 100 + col): string => `<c r="${address(row, col)}"><v>${value}</v></c>`;

/** `rows` rows of `cols` number cells, row-major, as `<row>` elements. */
export function grid(rows: number, cols: number, first = 0): string {
  let out = '';
  for (let r = 0; r < rows; r++) out += rowOf(first + r + 1, ...Array.from({ length: cols }, (_, c) => num(first + r, c)));
  return out;
}

/** `count` number cells in one row-major run over rows of `cols` cells (the last row may be short). */
export function run(count: number, cols = 4): string {
  let out = '';
  for (let at = 0; at < count; at += cols) out += rowOf(at / cols + 1, ...Array.from({ length: Math.min(cols, count - at) }, (_, c) => num(at / cols, c)));
  return out;
}

/** A merged-range list. */
export const merges = (...refs: string[]): string => `<mergeCells count="${refs.length}">${refs.map((r) => `<mergeCell ref="${r}"/>`).join('')}</mergeCells>`;

/** A hyperlink list; each entry is `[ref, attributes]`. */
export const links = (...items: Array<[string, string]>): string => `<hyperlinks>${items.map(([ref, attrs]) => `<hyperlink ref="${ref}" ${attrs}/>`).join('')}</hyperlinks>`;

/** A small seeded generator (the same sequence for the same seed, on every machine). */
export function seeded(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const TARGETS = ['https://example.com/a', 'http://example.com/b', 'mailto:x@example.com', 'javascript:alert(1)', 'file:///etc/passwd', 'ftp://example.com/', '../relative.xlsx', ''];

/** A random package for `seed`: sheets whose cells come mostly in order, sometimes out of it or twice, with merges, links and the elements around them in any place. */
export async function randomBook(seed: number): Promise<{ bytes: Uint8Array; options: { limits?: { maxTotalCells?: number; maxRanges?: number } } }> {
  const rand = seeded(seed);
  const int = (n: number): number => Math.floor(rand() * n);
  const pick = <T>(list: readonly T[]): T => list[int(list.length)];
  const strings = ['alpha', 'beta', 'gamma', 'x'.repeat(1500)];
  const sheets: SheetSpec[] = [];
  const sheetCount = 1 + int(3);
  for (let s = 0; s < sheetCount; s++) {
    let data = '';
    let row = int(3);
    const rowCount = int(14);
    for (let r = 0; r < rowCount; r++) {
      row += rand() < 0.1 ? -int(4) : 1 + int(3);
      row = Math.max(row, 0);
      let col = int(3);
      let cells = '';
      const cellCount = int(7);
      for (let k = 0; k < cellCount; k++) {
        col = rand() < 0.08 ? int(10) : col + 1 + int(2);
        const at = address(row, col);
        const withR = rand() < 0.9 ? ` r="${at}"` : '';
        switch (int(9)) {
          case 0:
            cells += `<c${withR} t="s"><v>${int(5)}</v></c>`;
            break;
          case 1:
            cells += `<c${withR} t="inlineStr"><is><t>in ${row}:${col}</t></is></c>`;
            break;
          case 2:
            cells += `<c${withR}><f>A1+${int(9)}</f><v>${int(100)}</v></c>`;
            break;
          case 3:
            cells += `<c${withR}><f t="shared" ref="A1:A5" si="${int(2)}">B1+1</f><v>1</v></c>`;
            break;
          case 4:
            cells += `<c${withR}><f t="shared" si="${int(2)}"/><v>2</v></c>`;
            break;
          case 5:
            cells += `<c${withR}><f t="array" ref="${at}:${address(row + 1, col)}">SUM(A1)</f><v>3</v></c>`;
            break;
          case 6:
            cells += `<c${withR} t="b"><v>${int(2)}</v></c>`;
            break;
          case 7:
            cells += `<c${withR}/>`;
            break;
          default:
            cells += `<c${withR}><v>${int(1000) / 8}</v></c>`;
        }
      }
      data += rowOf(rand() < 0.9 ? row + 1 : undefined, cells);
    }
    const ranges = (): string => {
      const r0 = int(10);
      const c0 = int(6);
      return `${address(r0, c0)}:${address(r0 + int(6), c0 + int(4))}`;
    };
    const mergeList = rand() < 0.6 ? merges(...Array.from({ length: 1 + int(4) }, ranges)) : '';
    const linkTargets: Record<string, string> = {};
    const items: Array<[string, string]> = [];
    for (let k = int(5); k > 0; k--) {
      const id = `rIdL${k}`;
      const target = pick(TARGETS);
      linkTargets[id] = target;
      const attrs = rand() < 0.2 ? 'location="S1!A1"' : rand() < 0.1 ? `r:id="rIdMissing" tooltip="t${k}"` : `r:id="${id}" ${rand() < 0.3 ? 'tooltip="tip" display="d"' : ''}`;
      items.push([rand() < 0.2 ? 'nonsense' : ranges(), attrs]);
    }
    const linkList = items.length > 0 ? links(...items) : '';
    const filter = rand() < 0.4 ? `<autoFilter ref="A1:C${3 + int(5)}"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>` : '';
    const rules =
      (rand() < 0.4 ? '<conditionalFormatting sqref="A1:B3"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>' : '') +
      (rand() < 0.3 ? '<dataValidations count="1"><dataValidation type="whole" sqref="B1:B4"><formula1>1</formula1></dataValidation></dataValidations>' : '');
    const after = [mergeList, linkList, filter, rules];
    // the elements usually follow the cells, and sometimes come before them (a file of any order is read)
    const tail = rand() < 0.85 ? after.join('') : '';
    const head = tail === '' ? after.join('') : '';
    sheets.push({ data, head, tail, links: Object.keys(linkTargets).length > 0 ? linkTargets : undefined });
  }
  const bytes = await book({ sheets, strings: strings });
  const limit = rand();
  return { bytes, options: limit < 0.25 ? { limits: { maxTotalCells: 1 + int(25) } } : limit < 0.35 ? { limits: { maxRanges: int(4) } } : {} };
}
