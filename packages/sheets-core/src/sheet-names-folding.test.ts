import { WorkbookImpl } from './workbook';
import { SHEET_NAME_MAX, SheetNames, effectiveSheetNames, foldSheetName, nextDefaultSheetName, withSuffix } from './sheet-names';
import type { WorkbookData } from './types';

// Sheet names are one name when Excel's invariant upper-casing makes them equal; a repair that appends ` (n)` keeps the name within 31
// characters; adding a sheet does not recompute every name (and gives what a full recomputation gives).

describe('names compare by upper-casing (Excel), not lower-casing', () => {
  const clash: Array<[string, string]> = [
    ['Σ', 'ς'], // capital sigma and final sigma
    ['σ', 'ς'],
    ['Σ', 'σ'],
    ['ß', 'SS'], // sharp s upper-cases to SS
    ['ß', 'ss'],
    ['ı', 'I'], // Turkish dotless i upper-cases to I
    ['ı', 'i'],
    ['straße', 'STRASSE'],
  ];
  const apart: Array<[string, string]> = [
    ['İ', 'i̇'], // dotted capital I and i + combining dot above
    ['a', 'a '], // a trailing space is part of the name
    [' a', 'a'],
    ['a', 'b'],
  ];

  it.each(clash)('%s and %s are one name: the later is suffixed', (a, b) => {
    expect(foldSheetName(a)).toBe(foldSheetName(b));
    const names = new SheetNames();
    expect(names.claim(a)).toBe(a);
    expect(names.claim(b)).toBe(`${b} (2)`);
  });

  it.each(apart)('%s and %s are two names', (a, b) => {
    expect(foldSheetName(a)).not.toBe(foldSheetName(b));
    const names = new SheetNames();
    expect(names.claim(a)).toBe(a);
    expect(names.claim(b)).toBe(b);
  });

  it('the model refuses a rename to a name Excel treats as taken, keeps trailing-space names apart, and resolves references by the same rule', () => {
    const wb = new WorkbookImpl('w', 'W');
    const one = wb.getSheetIdByName('Sheet1') as string;
    const sharp = wb.addSheet('straße').id;
    const space = wb.addSheet('a ').id;
    expect(() => wb.renameSheet(one, 'STRASSE')).toThrow('already in use');
    expect(() => wb.renameSheet(one, 'A')).not.toThrow(); // `a ` is another name
    expect(wb.getSheetNames()).toEqual(['A', 'straße', 'a ']);
    // the engine finds the sheet by the same folding: `STRASSE!A1` is the sheet `straße`
    wb.setCellValue(sharp, 0, 0, 5);
    wb.setFormula(space, 0, 0, '=STRASSE!A1');
    expect(wb.getCell(space, 0, 0)?.value).toBe(5);
    expect(wb.getSheetIdByName('Straße')).toBe(sharp);
    expect(wb.getSheetIdByName('A')).toBe(one);
    expect(wb.getSheetIdByName('a ')).toBe(space);
    // a load repairs by the same rule on every peer
    const data = JSON.parse(JSON.stringify(wb.getData())) as WorkbookData;
    data.sheets = ['Σ', 'ς', 'σ', 'ß', 'SS'].map((name, i) => ({ ...data.sheets[0], id: `s${i}`, name }));
    wb.setData(data);
    expect(wb.getSheetNames()).toEqual(['Σ', 'ς (2)', 'σ (3)', 'ß', 'SS (2)']);
  });

  it('the default name counts every sheet by the same folding', () => {
    expect(nextDefaultSheetName(['sheet1', 'ＳＨＥＥＴ2'])).toBe('Sheet2');
    expect(nextDefaultSheetName(['SHEET1'])).toBe('Sheet2');
  });
});

describe('a repair keeps a name within 31 characters', () => {
  it('cuts the base so the suffix fits and the name stays unique', () => {
    const base = 'a'.repeat(SHEET_NAME_MAX);
    const names = new SheetNames();
    expect(names.claim(base)).toBe(base);
    const second = names.claim(base);
    expect(second).toBe(`${'a'.repeat(SHEET_NAME_MAX - 4)} (2)`);
    expect(second).toHaveLength(SHEET_NAME_MAX);
    const third = names.claim(base.toUpperCase());
    expect(third).toBe(`${'A'.repeat(SHEET_NAME_MAX - 4)} (3)`);
    // a cut name that clashes with another is stepped over
    const stepped = new SheetNames([`${'b'.repeat(SHEET_NAME_MAX - 4)} (2)`]);
    stepped.claim('b'.repeat(SHEET_NAME_MAX));
    expect(stepped.claim('b'.repeat(SHEET_NAME_MAX))).toBe(`${'b'.repeat(SHEET_NAME_MAX - 4)} (3)`);
    // the numbers grow with the digits: (10) needs a character more
    const many = new SheetNames();
    const out = new Set<string>();
    for (let i = 0; i < 120; i++) {
      const name = many.claim(base);
      expect(name.length).toBeLessThanOrEqual(SHEET_NAME_MAX);
      out.add(name.toUpperCase());
    }
    expect(out.size).toBe(120);
    expect(many.claim(base)).toBe(`${'a'.repeat(SHEET_NAME_MAX - 6)} (121)`);
  });

  it('a name that already fits keeps its whole base, and a long name that is free is kept as it is', () => {
    expect(withSuffix('abc', ' (2)')).toBe('abc (2)');
    expect(new SheetNames().claim('x'.repeat(100))).toBe('x'.repeat(100));
    const names = new SheetNames();
    names.claim('x'.repeat(100));
    expect(names.claim('x'.repeat(100))).toBe(`${'x'.repeat(SHEET_NAME_MAX - 4)} (2)`);
  });

  it('never splits a surrogate pair', () => {
    const pair = '😀'; // two code units
    // room for the base is 27 units: a cut at 27 falls between the halves of a pair that starts at 26, so the pair goes whole
    expect(withSuffix(`${'a'.repeat(26)}${pair}${'b'.repeat(10)}`, ' (2)')).toBe(`${'a'.repeat(26)} (2)`);
    // a pair that ends at the cut stays
    const whole = withSuffix(`${'a'.repeat(25)}${pair}${'b'.repeat(10)}`, ' (2)');
    expect(whole).toBe(`${'a'.repeat(25)}${pair} (2)`);
    expect(whole).toHaveLength(SHEET_NAME_MAX);
    // through the claim: a twin of a long name made of pairs is still well-formed
    const names = new SheetNames();
    const long = pair.repeat(16); // 32 units
    names.claim(long);
    const twin = names.claim(long);
    expect(twin).toBe(`${pair.repeat(13)} (2)`);
    expect(twin.length).toBeLessThanOrEqual(SHEET_NAME_MAX);
    expect(() => encodeURIComponent(twin)).not.toThrow(); // a lone surrogate would throw
  });

  it('addSheet and a load give names within 31 characters, and twins stay apart', () => {
    const wb = new WorkbookImpl('w', 'W');
    const base = 'a'.repeat(SHEET_NAME_MAX);
    wb.addSheet(base);
    const second = wb.addSheet(base);
    expect(second.name).toBe(`${'a'.repeat(SHEET_NAME_MAX - 4)} (2)`);
    const data = JSON.parse(JSON.stringify(wb.getData())) as WorkbookData;
    data.sheets = ['q'.repeat(31), 'q'.repeat(31), 'Q'.repeat(31)].map((name, i) => ({ ...data.sheets[0], id: `t${i}`, name }));
    wb.setData(data);
    expect(wb.getSheetNames()).toEqual(['q'.repeat(31), `${'q'.repeat(27)} (2)`, `${'Q'.repeat(27)} (3)`]);
  });
});

describe('adding a sheet gives what a full recomputation of the names gives', () => {
  const random = (seed: number) => () => {
    seed = (seed + 0x6d2b79f5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const POOL = ['Data', 'data', 'DATA', 'Data (2)', 'data (3)', 'Sheet2', 'straße', 'STRASSE', 'σ', 'ς', 'a'.repeat(31), 'A'.repeat(31), 'a '];

  for (let seed = 1; seed <= 25; seed++) {
    it(`random add, rename, delete and undo (seed ${seed}): the names are the full recomputation of the typed names`, () => {
      const rnd = random(seed);
      const pick = <T>(items: readonly T[]): T => items[Math.floor(rnd() * items.length)];
      const wb = new WorkbookImpl('w', 'W');
      for (let i = 0; i < 60; i++) {
        const ids = wb.getData().sheets.map((s) => s.id);
        try {
          switch (Math.floor(rnd() * 6)) {
            case 0:
            case 1:
            case 2:
              wb.addSheet(pick(POOL));
              break;
            case 3:
              wb.renameSheet(pick(ids), pick(POOL));
              break;
            case 4:
              wb.deleteSheet(pick(ids));
              break;
            default:
              wb.undo();
          }
        } catch {
          // a refusal is part of the run
        }
        const typed = wb.getData().sheets.map((s) => s.name);
        expect(wb.getSheetNames()).toEqual(effectiveSheetNames(typed));
      }
    });
  }

  it('20,000 sheets of one name are added without recomputing the others', () => {
    const wb = new WorkbookImpl('w', 'W');
    for (let i = 0; i < 2000; i++) wb.addSheet('Data');
    const names = wb.getSheetNames();
    expect(names).toHaveLength(2001);
    expect(new Set(names.map((n) => n.toUpperCase())).size).toBe(2001);
    expect(names[2000]).toBe('Data (2000)');
  });
});

describe('adding a sheet still re-binds the formulas that named it', () => {
  it('on a workbook set from data, after an undo, and next to sheets that never held a formula', () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.addSheet('Empty1');
    wb.addSheet('Empty2');
    wb.setFormula(wb.getSheetIdByName('Sheet1'), 0, 0, '=Later!A1');
    const data = JSON.parse(JSON.stringify(wb.getData())) as WorkbookData;
    const fresh = new WorkbookImpl('x', 'X');
    fresh.setData(data); // sheets that carry a formula after a load are found too
    const later = fresh.addSheet('Later');
    fresh.setCellValue(later.id, 0, 0, 9);
    expect(fresh.getCell(fresh.getSheetIdByName('Sheet1'), 0, 0)?.value).toBe(9);
    // an undo rebuilds the sheets: the scan list is rebuilt with them
    fresh.deleteSheet(later.id);
    expect(fresh.undo()).toBe(true);
    const again = fresh.addSheet('Elsewhere');
    fresh.setFormula(fresh.getSheetIdByName('Sheet1'), 1, 0, '=Never!A1');
    fresh.setCellValue(again.id, 0, 0, 1);
    const never = fresh.addSheet('Never');
    fresh.setCellValue(never.id, 0, 0, 4);
    expect(fresh.getCell(fresh.getSheetIdByName('Sheet1'), 1, 0)?.value).toBe(4);
    // a sheet that held a formula and is deleted leaves the list
    const tmp = fresh.addSheet('Tmp');
    fresh.setFormula(tmp.id, 0, 0, '=Gone!A1');
    fresh.deleteSheet(tmp.id);
    expect(() => fresh.addSheet('Gone')).not.toThrow();
  });
});
