import { decodeCsvBytes, CSV_DELIMITERS, type CsvDelimiter } from '@b32nio/spindle-shared/export/csv';
import { WorkbookImpl } from '../../workbook';
import { exportToCSV, importFromCSV } from '../csv';

// Run by `csv-hostile.test.ts` in a child process: the bytes of the shape in argv[2] are decoded, imported with the delimiter of argv[3]
// (`,` `;` `tab`), exported with every delimiter and with quote-all, and read back; one JSON line says what came out.
const MB = 1024 * 1024;
const bytes = (...parts: Array<string | number[]>): Uint8Array => Buffer.concat(parts.map((p) => (typeof p === 'string' ? Buffer.from(p, 'utf8') : Buffer.from(p))));
const utf16 = (text: string, le: boolean, bom: boolean): Uint8Array => {
  const out: number[] = bom ? (le ? [0xff, 0xfe] : [0xfe, 0xff]) : [];
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    out.push(...(le ? [c & 0xff, c >> 8] : [c >> 8, c & 0xff]));
  }
  return Uint8Array.from(out);
};
const FORMULAS = ['=HYPERLINK("http://x","y")', '@SUM(A1:A2)', '+cmd|calc', '-2+3', '\t=1+1', '\r=1+1', '=1+1'];

function shape(name: string, d: string): Uint8Array {
  switch (name) {
    case 'bom-only': return bytes([0xef, 0xbb, 0xbf]);
    case 'bom-utf16-only': return Uint8Array.from([0xff, 0xfe]);
    case 'mixed-boms': return bytes([0xef, 0xbb, 0xbf], [0xff, 0xfe], 'a,b\n1,2\n');
    case 'double-bom': return bytes([0xef, 0xbb, 0xbf, 0xef, 0xbb, 0xbf], `a${d}b\n1${d}2\n`);
    case 'unterminated-quote': return bytes(`a${d}"b\nc${d}d\ne${d}f`);
    case 'long-line': return bytes('x'.repeat(100 * MB));
    case 'over-cap': return bytes('x'.repeat(100 * MB + 1));
    case 'nuls': return bytes(`a\0b${d}c\0\n\0${d}\0\0\n`);
    case 'lone-surrogate-utf16': return utf16(`a${d}\ud800${d}b\n\udc00${d}c\n`, true, true);
    case 'lone-surrogate-utf8': return bytes([0x61, 0x2c, 0xed, 0xa0, 0x80, 0x0a, 0xff, 0xfe, 0x2c, 0x62]);
    case 'delimiter-in-quotes': return bytes(`"a${d}b"${d}"c\nd"${d}"e""f"\n`);
    case 'eol-mix': return bytes(`a${d}b\r\nc${d}d\re${d}f\ng${d}h\r\n\r\ni${d}j`);
    case 'formulas': return bytes(FORMULAS.map((f) => `"${f.replace(/"/g, '""')}"${d}${f.replace(/[\r\n"]|\t/g, '').replace(d, '')}`).join('\n'));
    case 'utf16le-bom': return utf16(`n${d}é${d}日\n1${d}2${d}3\n`, true, true);
    case 'utf16be-bom': return utf16(`n${d}é${d}日\n1${d}2${d}3\n`, false, true);
    case 'utf16le-nobom': return utf16(`n${d}é${d}x\n1${d}2${d}3\n`, true, false);
    case 'utf16be-nobom': return utf16(`n${d}é${d}x\n1${d}2${d}3\n`, false, false);
    case 'tsv-embedded': return bytes(`"a\tb"\t"c\nd"\t"e\r\nf"\n1\t2\t3\n`);
    default: throw new Error(`unknown shape ${name}`);
  }
}

const grid = (wb: WorkbookImpl): Array<[number, number, unknown, boolean]> => {
  const out: Array<[number, number, unknown, boolean]> = [];
  for (const [row, col] of wb.getSheet().entries()) {
    const cell = wb.getSheet().getCell(row, col);
    out.push([row, col, cell?.value, Boolean(cell?.formula)]);
  }
  return out.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
};

function main(): void {
  const [name, delimiterArg = ','] = process.argv.slice(2);
  const delimiter = (delimiterArg === 'tab' ? '\t' : delimiterArg) as CsvDelimiter;
  const started = Date.now();
  const decoded = decodeCsvBytes(shape(name, delimiter));
  const wb = new WorkbookImpl('wb', 'WB');
  let error: string | undefined;
  let errorCode: string | undefined;
  try {
    importFromCSV(decoded.text, wb.getSheet(), { delimiter });
  } catch (e) {
    error = (e as Error).message;
    errorCode = (e as { code?: string }).code;
  }
  const cells = grid(wb);
  // every delimiter, with and without quote-all: what comes out must read back as the same cells (a long line is exported once)
  let roundTrips = 0;
  const failures: string[] = [];
  if (error === undefined && decoded.text.length < MB) {
    for (const d of CSV_DELIMITERS) {
      for (const quoteAll of [false, true]) {
        const back = new WorkbookImpl('wb2', 'WB2');
        importFromCSV(exportToCSV(wb, undefined, { delimiter: d, quoteAll }), back.getSheet(), { delimiter: d });
        // (the formula guard: a text that starts like a formula comes back with the quote the export put in front of it, as a text)
        const guarded = cells.map(([r, c, v, f]) => [r, c, typeof v === 'string' && /^[=+\-@\t\r]/.test(v) ? `'${v}` : v, f]);
        if (JSON.stringify(grid(back)) === JSON.stringify(guarded)) roundTrips++;
        else failures.push(`${JSON.stringify(d)}/${quoteAll}`);
      }
    }
  }
  console.log(JSON.stringify({
    encoding: decoded.encoding, bom: decoded.bom, chars: decoded.text.length, error, errorCode,
    cellCount: cells.length, formulaCells: cells.filter((c) => c[3]).length,
    cells: decoded.text.length < MB ? cells.map(([r, c, v]) => [r, c, v]) : undefined,
    roundTrips, failures, ms: Date.now() - started,
  }));
}

main();
