import { readdirSync, readFileSync, statSync } from 'fs';
import { join, relative } from 'path';

// A date helper called without the workbook's date system reads serials as 1900 ones: in a 1904 workbook the date is 1462 days off. Every call
// of a helper that takes the system must pass it (or the options object that carries it) in the editor and the engine code.
const HELPERS = ['excelDateToJS', 'jsToExcelDate', 'jsToExcelDate', 'dateStringToExcelSerial', 'dateTimeStringToExcelSerial', 'parseDateString', 'formatNumber', 'formatDisplay', 'formatValue', 'formatCustomPattern', 'serialToDate', 'dateToSerial'];
const SYSTEM_ARGUMENT = /system|options|date1904|opts/i;
const ROOTS = [join(__dirname, '..'), join(__dirname, '../../../sheets-core/src')];
// the definitions and the number-format engine itself (it takes the system as a parameter of its own)
const EXEMPT = [/(^|\/)number-format\//, /\.test\.tsx?$/];

function sources(dir: string, out: string[] = []): string[] {
  for (const name of readdirSync(dir)) {
    const path = join(dir, name);
    if (statSync(path).isDirectory()) sources(path, out);
    else if (/\.tsx?$/.test(name)) out.push(path);
  }
  return out;
}

/** The text between the parentheses of a call that opens at `open` (balanced; strings and regexes are not special in the code scanned). */
function argumentsAt(text: string, open: number): string {
  let depth = 0;
  for (let i = open; i < text.length; i++) {
    if (text[i] === '(') depth++;
    else if (text[i] === ')' && --depth === 0) return text.slice(open + 1, i);
  }
  return text.slice(open + 1);
}

export function callsWithoutSystem(text: string): string[] {
  const found: string[] = [];
  const re = new RegExp(`(?<![\\w.])(${[...new Set(HELPERS)].join('|')})\\(`, 'g');
  for (let m = re.exec(text); m; m = re.exec(text)) {
    const before = text.slice(Math.max(0, m.index - 20), m.index);
    if (/(function|private|static|async)\s+$/.test(before) || /\bexport\s+function\s+$/.test(before)) continue; // a definition
    const args = argumentsAt(text, m.index + m[0].length - 1);
    if (!SYSTEM_ARGUMENT.test(args)) found.push(`${m[1]}(${args.replace(/\s+/g, ' ').slice(0, 60)})`);
  }
  return found;
}

describe('date helper calls name the date system', () => {
  it('finds a call without it and accepts one with it (the scanner itself)', () => {
    expect(callsWithoutSystem('x = excelDateToJS(cell.value)')).toEqual(['excelDateToJS(cell.value)']);
    expect(callsWithoutSystem('x = excelDateToJS(cell.value, dateSystemOf(workbook))')).toEqual([]);
    expect(callsWithoutSystem('formatNumber(v, f, { dateSystem })')).toEqual([]);
    expect(callsWithoutSystem('formatNumber(v, f)')).toEqual(['formatNumber(v, f)']);
    expect(callsWithoutSystem('export function parseDateString(dateStr: string, system = 1900)')).toEqual([]);
    expect(callsWithoutSystem('obj.formatNumber(v)')).toEqual([]); // a method of another object is not the helper
    expect(callsWithoutSystem('parseDateString(')).toEqual(['parseDateString()']); // unterminated: still judged
  });

  it('holds for every source file of the editor and the engine', () => {
    const offenders: string[] = [];
    let scanned = 0;
    for (const root of ROOTS) {
      for (const file of sources(root)) {
        const rel = relative(root, file);
        if (EXEMPT.some((e) => e.test(rel))) continue;
        scanned++;
        for (const call of callsWithoutSystem(readFileSync(file, 'utf8'))) offenders.push(`${rel}: ${call}`);
      }
    }
    expect(scanned).toBeGreaterThan(50);
    expect(offenders).toEqual([]);
  });
});
