import { linkWorldOf, resolveLink, type LinkWorld } from './link-target';
import { WorkbookImpl } from '../workbook';

/** A stub world: sheets by name (case-insensitive), their extents and visibility, and names. */
function stubWorld(): LinkWorld {
  const sheets: Record<string, { id: string; rows: number; cols: number; visible: boolean }> = {
    sheet1: { id: 'id1', rows: 100, cols: 26, visible: true },
    sheet2: { id: 'id2', rows: 10, cols: 5, visible: true },
    'my sheet': { id: 'id3', rows: 50, cols: 10, visible: true },
    "it's": { id: 'id4', rows: 20, cols: 20, visible: true },
    hidden: { id: 'id5', rows: 20, cols: 20, visible: false },
    'a!b': { id: 'id6', rows: 20, cols: 20, visible: true },
  };
  const byId = Object.values(sheets);
  const names: Record<string, string> = {
    Total: 'Sheet2!$B$2:$C$3',
    Const: '5',
    Alias: 'Total',
    Formula: 'Sheet2!A1+1',
    Eq: '=Sheet2!$A$1',
    Quoted: "'My Sheet'!$A$1",
    Far: 'Sheet2!$A$50',
    Gone: 'Nowhere!A1',
    Fn: 'SUM(Sheet2!A1:A3)',
    Pair: 'Sheet2!A1,Sheet2!B1',
  };
  return {
    sheetIdByName: (n) => sheets[n.toLowerCase()]?.id,
    isVisible: (id) => byId.find((s) => s.id === id)?.visible ?? false,
    extent: (id) => {
      const s = byId.find((x) => x.id === id);
      return { rows: s?.rows ?? 0, cols: s?.cols ?? 0 };
    },
    nameRefersTo: (n) => (Object.prototype.hasOwnProperty.call(names, n) ? names[n] : undefined),
  };
}

const range = (startRow: number, startCol: number, endRow = startRow, endCol = startCol) => ({ startRow, startCol, endRow, endCol });
const internal = (sheetId: string, r: ReturnType<typeof range>) => ({ kind: 'internal', sheetId, range: r });

describe('resolveLink with a stub world', () => {
  const world = stubWorld();
  const go = (location: string, home = 'id1') => resolveLink(world, home, { location });

  it('an external link is its address, never changed', () => {
    expect(resolveLink(world, 'id1', 'https://a.example')).toEqual({ kind: 'external', url: 'https://a.example' });
    expect(resolveLink(world, 'id1', { url: 'mailto:a@b.c', tooltip: 't' })).toEqual({ kind: 'external', url: 'mailto:a@b.c' });
  });

  it('a cell or range on the home sheet', () => {
    expect(go('A1')).toEqual(internal('id1', range(0, 0)));
    expect(go('b3')).toEqual(internal('id1', range(2, 1)));
    expect(go('$C$5')).toEqual(internal('id1', range(4, 2)));
    expect(go('$A$1:$B$2')).toEqual(internal('id1', range(0, 0, 1, 1)));
    expect(go('  A1  ')).toEqual(internal('id1', range(0, 0)));
    expect(go('Z100')).toEqual(internal('id1', range(99, 25)));
    // from another home sheet, the cell is on that sheet
    expect(go('A1', 'id2')).toEqual(internal('id2', range(0, 0)));
  });

  it('a reversed range is normalised', () => {
    expect(go('B2:A1')).toEqual(internal('id1', range(0, 0, 1, 1)));
    expect(go('$C$3:$A$1')).toEqual(internal('id1', range(0, 0, 2, 2)));
  });

  it('a sheet-qualified place, with a quoted name and a doubled quote', () => {
    expect(go('Sheet2!A1')).toEqual(internal('id2', range(0, 0)));
    expect(go('sheet2!b2')).toEqual(internal('id2', range(1, 1)));
    expect(go("'My Sheet'!A1:B2")).toEqual(internal('id3', range(0, 0, 1, 1)));
    expect(go("'It''s'!B2")).toEqual(internal('id4', range(1, 1)));
    expect(go("'Sheet2'!C3")).toEqual(internal('id2', range(2, 2)));
    expect(go("'a!b'!A1")).toEqual(internal('id6', range(0, 0)));
  });

  it('a quoted name without a bang is not a place', () => {
    expect(go("'Sheet2'")).toMatchObject({ kind: 'missing' });
    expect(go("'Sheet2'A1")).toMatchObject({ kind: 'missing' });
    expect(go("'unterminated!A1")).toMatchObject({ kind: 'missing' });
  });

  it('a sheet that is not there, a hidden sheet, and a place outside the sheet are said to be missing', () => {
    const none = go('Nope!A1');
    expect(none).toMatchObject({ kind: 'missing' });
    expect((none as { message: string }).message).toContain('"Nope"');
    expect(go('Hidden!A1')).toEqual({ kind: 'missing', message: 'The sheet is hidden.' });
    expect(go('Sheet2!A11')).toEqual({ kind: 'missing', message: 'That place is outside the sheet.' });
    expect(go('Sheet2!F1')).toEqual({ kind: 'missing', message: 'That place is outside the sheet.' });
    expect(go('Sheet2!F11:G12')).toMatchObject({ kind: 'missing' });
  });

  it('a range that starts inside and ends outside is clamped to the sheet', () => {
    expect(go('Sheet2!A1:Z100')).toEqual(internal('id2', range(0, 0, 9, 4)));
    expect(go('Sheet2!D9:Z100')).toEqual(internal('id2', range(8, 3, 9, 4)));
    expect(go('Sheet2!E10')).toEqual(internal('id2', range(9, 4)));
  });

  it('a long digit run or letters beyond the pattern are junk, not a place', () => {
    expect(go('A12345678')).toMatchObject({ kind: 'missing' });
    expect(go('ABCD1')).toMatchObject({ kind: 'missing' });
    expect(go('A0')).toMatchObject({ kind: 'missing' });
  });

  it('junk text is missing, with a message that holds at most the first 40 characters', () => {
    for (const junk of ['', '   ', '!!!', 'A1:', ':A1', 'A1:B2:C3', '1+1', '=A1', 'Sheet2!', 'Sheet2!!A1', '#REF!', 'http://x']) {
      expect(go(junk)).toMatchObject({ kind: 'missing' });
    }
    const long = 'x'.repeat(10_000);
    const result = go(long) as { kind: string; message: string };
    expect(result.kind).toBe('missing');
    expect(result.message.length).toBeLessThan(200);
    const longSheet = go(`${'y'.repeat(10_000)}!A1`) as { message: string };
    expect(longSheet.message.length).toBeLessThan(200);
    expect(go(`Sheet2!${'z'.repeat(10_000)}`)).toMatchObject({ kind: 'missing' });
  });

  it('a defined name that refers to a range goes there (one level)', () => {
    expect(go('Total')).toEqual(internal('id2', range(1, 1, 2, 2)));
    expect(go('Eq')).toEqual(internal('id2', range(0, 0)));
    expect(go('Quoted')).toEqual(internal('id3', range(0, 0)));
    expect(go(' Total ')).toEqual(internal('id2', range(1, 1, 2, 2)));
  });

  it('a name to a constant, a name, a formula, a missing sheet or nothing is missing', () => {
    expect(go('Const')).toMatchObject({ kind: 'missing', message: 'The name "Const" does not refer to a cell or a range.' });
    expect(go('Alias')).toMatchObject({ kind: 'missing', message: 'The name "Alias" does not refer to a cell or a range.' });
    expect(go('Formula')).toMatchObject({ kind: 'missing' });
    expect(go('Fn')).toMatchObject({ kind: 'missing' });
    expect(go('Pair')).toMatchObject({ kind: 'missing' });
    expect(go('Gone')).toMatchObject({ kind: 'missing' });
    expect(go('Far')).toMatchObject({ kind: 'missing', message: 'That place is outside the sheet.' });
    expect(go('Undefined')).toMatchObject({ kind: 'missing', message: '"Undefined" is not a cell, a range or a name of this workbook.' });
    // a name is not looked up after a sheet name
    expect(go('Sheet2!Total')).toMatchObject({ kind: 'missing', message: '"Total" is not a cell or a range.' });
  });

  it('a name that is a property of every object is not a name', () => {
    for (const n of ['__proto__', 'constructor', 'toString', 'hasOwnProperty']) expect(go(n)).toMatchObject({ kind: 'missing' });
  });
});

describe('resolveLink through the real workbook (linkWorldOf)', () => {
  function build() {
    const wb = new WorkbookImpl('w', 'W');
    const s1 = wb.getSheet().id;
    const s2 = wb.addSheet('Sheet2').id;
    const s3 = wb.addSheet('My Sheet').id;
    const s4 = wb.addSheet("It's").id;
    const s5 = wb.addSheet('Hid').id;
    wb.setSheetVisibility(s5, 'hidden');
    return { wb, s1, s2, s3, s4, s5, world: linkWorldOf(wb) };
  }

  it('resolves the places of each form against the real sheets', () => {
    const { wb, s1, s2, s3, s4, world } = build();
    const rows2 = wb.getSheet(s2).rowCount;
    const cols2 = wb.getSheet(s2).colCount;
    expect(resolveLink(world, s1, { location: 'B2' })).toEqual(internal(s1, range(1, 1)));
    expect(resolveLink(world, s1, { location: '$A$1:$B$2' })).toEqual(internal(s1, range(0, 0, 1, 1)));
    expect(resolveLink(world, s1, { location: 'Sheet2!A1' })).toEqual(internal(s2, range(0, 0)));
    expect(resolveLink(world, s1, { location: 'sheet2!a1' })).toEqual(internal(s2, range(0, 0)));
    expect(resolveLink(world, s1, { location: "'My Sheet'!A1:B2" })).toEqual(internal(s3, range(0, 0, 1, 1)));
    expect(resolveLink(world, s1, { location: "'It''s'!B2" })).toEqual(internal(s4, range(1, 1)));
    expect(resolveLink(world, s1, { location: `Sheet2!A1:XFD${rows2 + 100}` })).toEqual(internal(s2, range(0, 0, rows2 - 1, cols2 - 1)));
    expect(resolveLink(world, s1, { location: `Sheet2!A${rows2 + 1}` })).toMatchObject({ kind: 'missing' });
  });

  it('a hidden sheet and a missing sheet are missing', () => {
    const { s1, world } = build();
    expect(resolveLink(world, s1, { location: 'Hid!A1' })).toEqual({ kind: 'missing', message: 'The sheet is hidden.' });
    expect(resolveLink(world, s1, { location: 'Nope!A1' })).toMatchObject({ kind: 'missing' });
  });

  it('a workbook name and a sheet-scoped name, to a range; a constant, a name and a formula are missing', () => {
    const { wb, s1, s2, world } = build();
    wb.addDefinedName({ name: 'Total', refersTo: 'Sheet2!$B$2:$C$3' });
    wb.addDefinedName({ name: 'Local', refersTo: 'Sheet2!$D$4', scope: s1 });
    wb.addDefinedName({ name: 'Rate', refersTo: '0.05' });
    wb.addDefinedName({ name: 'Alias', refersTo: 'Total' });
    wb.addDefinedName({ name: 'Calc', refersTo: 'Sheet2!$A$1*2' });
    expect(resolveLink(world, s1, { location: 'Total' })).toEqual(internal(s2, range(1, 1, 2, 2)));
    expect(resolveLink(world, s2, { location: 'Total' })).toEqual(internal(s2, range(1, 1, 2, 2)));
    expect(resolveLink(world, s1, { location: 'Local' })).toEqual(internal(s2, range(3, 3)));
    // the name is local to Sheet1: from Sheet2 it is not a name
    expect(resolveLink(world, s2, { location: 'Local' })).toMatchObject({ kind: 'missing' });
    expect(resolveLink(world, s1, { location: 'Rate' })).toMatchObject({ kind: 'missing' });
    expect(resolveLink(world, s1, { location: 'Alias' })).toMatchObject({ kind: 'missing' });
    expect(resolveLink(world, s1, { location: 'Calc' })).toMatchObject({ kind: 'missing' });
  });

  it('a sheet-scoped name wins over a workbook name of the same name, from its own sheet', () => {
    const { wb, s1, s2, world } = build();
    wb.addDefinedName({ name: 'Dup', refersTo: 'Sheet2!$A$1' });
    wb.addDefinedName({ name: 'Dup', refersTo: 'Sheet2!$C$3', scope: s1 });
    expect(resolveLink(world, s1, { location: 'Dup' })).toEqual(internal(s2, range(2, 2)));
    expect(resolveLink(world, s2, { location: 'Dup' })).toEqual(internal(s2, range(0, 0)));
  });

  it('follows a sheet rename: the old name is missing, the new one resolves', () => {
    const { wb, s1, s2, world } = build();
    wb.renameSheet(s2, 'Renamed');
    expect(resolveLink(world, s1, { location: 'Sheet2!A1' })).toMatchObject({ kind: 'missing' });
    expect(resolveLink(world, s1, { location: 'Renamed!A1' })).toEqual(internal(s2, range(0, 0)));
  });

  it('a link that is not a valid object or text for the type (external string/object) is never changed', () => {
    const { s1, world } = build();
    expect(resolveLink(world, s1, 'https://a.example/%20x')).toEqual({ kind: 'external', url: 'https://a.example/%20x' });
    expect(resolveLink(world, s1, { url: 'tel:+155', tooltip: 'call' })).toEqual({ kind: 'external', url: 'tel:+155' });
    expect(resolveLink(world, s1, { location: 'x'.repeat(100_000) })).toMatchObject({ kind: 'missing' });
  });
});
