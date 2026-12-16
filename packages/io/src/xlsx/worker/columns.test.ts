import {
  COLUMN_FORMULA,
  COLUMN_TEXT,
  cellColumns,
  columnBytes,
  columnsToEntries,
  formulaOf,
  textOf,
  valueOf,
  type ColumnChunk,
} from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { ResultAssembler, type CellBuilder } from './assemble';
import { encodeColumns } from './columns';
import { StringTable } from './intern';
import { PROTOCOL_VERSION, type ColumnsMessage, type PatchMessage, type PlanMessage, type SheetMessage } from './protocol';

// A chunk of cells as columns (L10-D2): the encoding of every kind of cell, the fallbacks to pairs, and the page's checks of a `columns` message, one refusal at a time.

const v = PROTOCOL_VERSION;

/** A builder that keeps the chunks of columns it is given. */
class Columns implements CellBuilder {
  readonly chunks: ColumnChunk[] = [];
  readonly linked: number[] = [];
  refuse: string | undefined;
  add(): string | undefined {
    return 'pairs';
  }
  addColumns(chunk: ColumnChunk): string | undefined {
    this.chunks.push(chunk);
    return this.refuse;
  }
  replace(): string | undefined {
    return undefined;
  }
  link(ordinal: number): void {
    this.linked.push(ordinal);
  }
}

const encode = (entries: Array<[string, SpreadsheetCell]>): ColumnsMessage => {
  const encoded = encodeColumns(0, entries, new StringTable());
  expect(encoded).toBeDefined();
  return (encoded as { message: ColumnsMessage }).message;
};

const style = { bold: true };
const other = { italic: true };
const format = { code: '0.00' };
const SAMPLE: Array<[string, SpreadsheetCell]> = [
  ['0:0', { value: 1.5 }],
  ['0:1', { value: 'text', style, numberFormat: format }],
  ['0:2', { value: false }],
  ['1:0', { value: true, style: other }],
  ['1:1', { value: null, style }],
  ['1:2', { value: 3, formula: 'A1*2', hyperlink: 'https://example.com/' }],
  ['2:0', { value: '#DIV/0!', formula: '1/0', numberFormat: format }],
  ['2:1', { value: 'é😀', hyperlink: { location: 'Sheet2!A1', tooltip: 'go' } }],
  ['3:16383', { value: -0 }],
  ['4:0', { value: NaN }],
  ['5:0', { value: Infinity }],
  ['6:0', { value: '' }],
];

/** The cells as the columns carry them: value, formula, style, number format, link (nothing else). */
const carried = (entries: Array<[string, SpreadsheetCell]>): Array<[string, SpreadsheetCell]> =>
  entries.map(([key, c]) => {
    const cell: SpreadsheetCell = { value: c.value };
    if (c.formula) cell.formula = c.formula;
    if (c.style) cell.style = c.style;
    if (c.numberFormat) cell.numberFormat = c.numberFormat;
    if (c.hyperlink !== undefined) cell.hyperlink = c.hyperlink;
    return [key, cell];
  });

const chunkOf = (message: ColumnsMessage): ColumnChunk => ({ count: message.count, columns: cellColumns(message.buffer, message.count), text: message.text, styles: message.styles, formats: message.formats, links: message.links });

describe('encodeColumns', () => {
  it('carries every kind of value, a formula, a style, a number format and a link, and gives the same cells back', () => {
    const message = encode(SAMPLE);
    expect(message).toMatchObject({ v, type: 'columns', index: 0, count: SAMPLE.length });
    expect(message.buffer.byteLength).toBe(columnBytes(SAMPLE.length));
    const back = columnsToEntries(chunkOf(message));
    expect(back).toEqual(carried(SAMPLE));
    // (the numbers that equality does not tell apart)
    expect(Object.is(back[8][1].value, -0)).toBe(true);
    expect(Number.isNaN(back[9][1].value)).toBe(true);
    expect(back[10][1].value).toBe(Infinity);
    expect(back.map(([, c]) => Object.keys(c))).toEqual(carried(SAMPLE).map(([, c]) => Object.keys(c)));
  });

  it('puts the texts in one string cut by the ends, a formula after the value of its cell', () => {
    const message = encode(SAMPLE);
    expect(message.text).toBe('text' + 'A1*2' + '#DIV/0!' + '1/0' + 'é😀');
    const chunk = chunkOf(message);
    expect(textOf(chunk, 1)).toBe('text');
    expect(textOf(chunk, 5)).toBe('');
    expect(formulaOf(chunk, 5)).toBe('A1*2');
    expect(textOf(chunk, 6)).toBe('#DIV/0!');
    expect(formulaOf(chunk, 6)).toBe('1/0');
    expect(valueOf(chunk, 0)).toBe(1.5);
    expect(valueOf(chunk, 4)).toBeNull();
    expect(chunk.columns.kinds[1]).toBe(COLUMN_TEXT);
    expect(chunk.columns.kinds[5] & COLUMN_FORMULA).toBe(COLUMN_FORMULA);
  });

  it('shares one place among the cells that share a style or a number format object', () => {
    const message = encode(SAMPLE);
    expect(message.styles).toEqual([style, other]);
    expect(message.formats).toEqual([format]);
    expect(Array.from(cellColumns(message.buffer, message.count).styleIds)).toEqual([0, 1, 0, 2, 1, 0, 0, 0, 0, 0, 0, 0]);
    expect(message.links).toEqual([[5, 'https://example.com/'], [7, { location: 'Sheet2!A1', tooltip: 'go' }]]);
  });

  it('holds the largest row and column the types take, and the next one does not fit', () => {
    expect(columnsToEntries(chunkOf(encode([['2147483647:65535', { value: 1 }]])))).toEqual([['2147483647:65535', { value: 1 }]]);
  });

  it('does not carry an empty formula, and treats a missing style as none', () => {
    const back = columnsToEntries(chunkOf(encode([['0:0', { value: 1, formula: '', style: undefined }]])));
    expect(back).toEqual([['0:0', { value: 1 }]]);
  });

  it('encodes a chunk of no cells', () => {
    const message = encode([]);
    expect(message).toMatchObject({ count: 0, text: '', styles: [], formats: [], links: [] });
    expect(message.buffer.byteLength).toBe(0);
  });

  it('sends a long string of a style or a link through the table, once', () => {
    const table = new StringTable();
    const long = 'x'.repeat(2000);
    const encoded = encodeColumns(0, [['0:0', { value: 1, hyperlink: long }], ['0:1', { value: 2, hyperlink: long }]], table);
    expect((encoded as { message: ColumnsMessage }).message.links).toEqual([[0, { '\u0000s': 0 }], [1, { '\u0000s': 0 }]]);
    expect(table.take()?.list).toEqual([long]);
  });

  it.each([
    ['a key that is not row:col', [['x', { value: 1 }]]],
    ['a key with a leading zero', [['01:0', { value: 1 }]]],
    ['a key with a leading zero in the column', [['1:01', { value: 1 }]]],
    ['a key with no column', [['1:', { value: 1 }]]],
    ['a key with no colon', [['12', { value: 1 }]]],
    ['a key with letters in the column', [['1:a', { value: 1 }]]],
    ['a key with a row of too many digits', [['1234567890123456:1', { value: 1 }]]],
    ['a key with a column of too many digits', [['1:1234567890123456', { value: 1 }]]],
    ['a row past what an Int32 holds', [['2147483648:0', { value: 1 }]]],
    ['a column past what a Uint16 holds', [['0:65536', { value: 1 }]]],
    ['an array formula', [['0:0', { value: 1, formula: 'A1', formulaInfo: { type: 'array' } }]]],
    ['a value that is none of the kinds', [['0:0', { value: undefined as unknown as null }]]],
    ['a long text', [['0:0', { value: 'x'.repeat(1024) }]]],
    ['a long formula', [['0:0', { value: 1, formula: 'x'.repeat(1024) }]]],
    ['a formula that is not text', [['0:0', { value: 1, formula: 5 as unknown as string }]]],
    ['a style that is not an object', [['0:0', { value: 1, style: 5 as unknown as object }]]],
    ['a number format that is not an object', [['0:0', { value: 1, numberFormat: 'x' as unknown as object }]]],
  ] as Array<[string, Array<[string, SpreadsheetCell]>]>)('falls back to pairs for %s', (_name, entries) => {
    expect(encodeColumns(0, entries, new StringTable())).toBeUndefined();
  });

  it('is not made to fall back by a shared formula, a cached-only formula or a link, and the last cell of the sheet fits', () => {
    const entries: Array<[string, SpreadsheetCell]> = [
      ['1048575:16383', { value: 1, formula: 'A1', formulaInfo: { type: 'shared', si: 1 } as never, cachedOnly: true, sharedString: 4, styleIndex: 2, hyperlink: 'https://e.com/' }],
    ];
    expect(carried(entries)).toEqual(columnsToEntries(chunkOf(encode(entries))).map(([k, c]) => [k, c]));
  });

  it('falls back when a chunk has more than 65,535 different styles or number formats', () => {
    const styles: Array<[string, SpreadsheetCell]> = Array.from({ length: 65_536 }, (_, i) => [`${i}:0`, { value: 1, style: { fontSize: i } }]);
    expect(encodeColumns(0, styles, new StringTable())).toBeUndefined();
    const formats: Array<[string, SpreadsheetCell]> = Array.from({ length: 65_536 }, (_, i) => [`${i}:0`, { value: 1, numberFormat: { code: `${i}` } }]);
    expect(encodeColumns(0, formats, new StringTable())).toBeUndefined();
    expect(encodeColumns(0, styles.slice(0, 65_535), new StringTable())).toBeDefined();
  });
});

describe('ResultAssembler: the columns of a plain sheet', () => {
  const sheetHead = (index: number, cellCount: number): SheetMessage => ({ v, type: 'sheet', index, cellCount, sheet: { name: `S${index}`, cells: new Map() } as SpreadsheetSheet });
  const plan = (index: number, plain: boolean): PlanMessage => ({ v, type: 'plan', index, plain });

  /** An assembler for 2 sheets of chunks of at most 20 cells, the first planned plain. */
  const building = (limit = 100, builder: () => CellBuilder | undefined = () => made): { a: ResultAssembler; made: Columns } => {
    made = new Columns();
    const a = new ResultAssembler(limit, 20, builder);
    a.begin({ v, type: 'begin', sheetsTotal: 2 });
    a.plan(plan(0, true));
    return { a, made };
  };
  let made = new Columns();

  const refusal = (run: () => void): string => {
    try {
      run();
    } catch (e) {
      expect(e).toBeInstanceOf(ImportError);
      expect((e as ImportError).code).toBe('worker-failed');
      return (e as Error).message;
    }
    throw new Error('not refused');
  };
  const refuses = (message: ColumnsMessage, what: string, limit?: number): void => {
    const { a } = building(limit);
    expect(refusal(() => a.columnsChunk(message))).toBe(`The import worker sent something unexpected (${what}).`);
  };
  /** A valid message of three cells whose buffer a test then changes. */
  const three = (): ColumnsMessage => encode([['0:0', { value: 'a', style, formula: 'B1' }], ['0:1', { value: 2, numberFormat: format }], ['0:2', { value: 'c', hyperlink: 'https://e.com/' }]]);
  const edit = (change: (m: ColumnsMessage, c: ReturnType<typeof cellColumns>) => void): ColumnsMessage => {
    const message = three();
    change(message, cellColumns(message.buffer, message.count));
    return message;
  };

  it('gives the builder the checked chunk, counts its cells as a chunk of pairs is counted, and gives the sheet an empty map', () => {
    const { a, made: builder } = building();
    a.columnsChunk(three());
    a.columnsChunk({ ...encode([['1:0', { value: 1 }]]) });
    expect(builder.chunks.map((c) => c.count)).toEqual([3, 1]);
    expect(columnsToEntries(builder.chunks[0])).toEqual([['0:0', { value: 'a', formula: 'B1', style }], ['0:1', { value: 2, numberFormat: format }], ['0:2', { value: 'c', hyperlink: 'https://e.com/' }]]);
    expect(a.cellsReceived).toBe(4);
    a.sheet(sheetHead(0, 4));
    a.sheet(sheetHead(1, 0));
    const result = a.done({ v, type: 'done', sheets: 2, cells: 4, result: { warnings: [] } });
    expect(result.sheets[0].cells.size).toBe(0);
  });

  it('applies the patches of a plain sheet to the cells of a chunk of columns by ordinal, as it does the cells of pairs', () => {
    const { a, made: builder } = building();
    a.columnsChunk(three());
    a.patch({ v, type: 'patch', index: 0, patch: { kind: 'link', ordinals: [1], values: ['https://x/'] } } as PatchMessage);
    expect(builder.linked).toEqual([1]);
    expect(refusal(() => a.patch({ v, type: 'patch', index: 0, patch: { kind: 'replace', entries: [[3, { value: 1 }]] } } as PatchMessage))).toContain('not valid');
  });

  it('turns the columns into pairs for a builder that takes only pairs, and for a sheet no builder is given for, and holds them', () => {
    const pairs: CellBuilder = { add: () => undefined, replace: () => undefined, link: () => undefined };
    const addedPairs: unknown[] = [];
    pairs.add = (entries) => {
      addedPairs.push(...entries);
      return undefined;
    };
    const { a } = building(100, () => pairs);
    a.columnsChunk(three());
    expect(addedPairs).toEqual([['0:0', { value: 'a', formula: 'B1', style }], ['0:1', { value: 2, numberFormat: format }], ['0:2', { value: 'c', hyperlink: 'https://e.com/' }]]);
    const none = building(100, () => undefined).a;
    none.columnsChunk(three());
    none.sheet(sheetHead(0, 3));
    none.sheet(sheetHead(1, 0));
    const held = none.done({ v, type: 'done', sheets: 2, cells: 3, result: { warnings: [] } }).sheets[0].cells;
    expect([...held.keys()]).toEqual(['0:0', '0:1', '0:2']);
    expect(held.get('0:2')).toEqual({ value: 'c', hyperlink: 'https://e.com/' });
  });

  it('refuses what the builder refuses and does not count the cells', () => {
    const { a, made: builder } = building();
    builder.refuse = 'a cell sent twice';
    expect(refusal(() => a.columnsChunk(three()))).toBe('The import worker sent something unexpected (a cell sent twice).');
    expect(a.cellsReceived).toBe(0);
  });

  it('counts the cells against the cell limit and against the cells the head declares', () => {
    refuses(three(), 'more cells than the import limit allows', 2);
    const { a } = building();
    a.columnsChunk(three());
    expect(refusal(() => a.sheet(sheetHead(0, 2)))).toContain('declared');
  });

  describe('refuses, with a name for each', () => {
    it('columns before the plan, for a sheet said not to be plain, for a page that does not build, before begin, after a head, for a sheet the workbook has not, for an earlier sheet, a count that is not a count', () => {
      const unplanned = new ResultAssembler(100, 20, () => new Columns());
      unplanned.begin({ v, type: 'begin', sheetsTotal: 2 });
      expect(refusal(() => unplanned.columnsChunk(three()))).toContain('not said to be plain');
      const notPlain = new ResultAssembler(100, 20, () => new Columns());
      notPlain.begin({ v, type: 'begin', sheetsTotal: 2 });
      notPlain.plan(plan(0, false));
      expect(refusal(() => notPlain.columnsChunk(three()))).toContain('not said to be plain');
      const held = new ResultAssembler(100, 20);
      held.begin({ v, type: 'begin', sheetsTotal: 2 });
      expect(refusal(() => held.columnsChunk(three()))).toContain('(columns)');
      expect(refusal(() => new ResultAssembler(100, 20, () => new Columns()).columnsChunk(three()))).toContain('(columns)');
      const { a } = building();
      expect(refusal(() => a.columnsChunk({ ...three(), index: 2 }))).toContain('(columns)');
      expect(refusal(() => a.columnsChunk({ ...three(), index: -1 }))).toContain('(columns)');
      expect(refusal(() => a.columnsChunk({ ...three(), index: 1.5 }))).toContain('(columns)');
      a.columnsChunk(three());
      a.sheet(sheetHead(0, 3));
      expect(refusal(() => a.columnsChunk(three()))).toContain('(columns)');
      const later = building().a;
      later.plan(plan(1, true));
      later.columnsChunk({ ...three(), index: 1 });
      expect(refusal(() => later.columnsChunk(three()))).toContain('(columns)');
    });

    it('columns after the end of the import, and a chunk that arrives twice with the same cells', () => {
      const { a } = building();
      a.columnsChunk(three());
      a.sheet(sheetHead(0, 3));
      a.sheet(sheetHead(1, 0));
      a.done({ v, type: 'done', sheets: 2, cells: 3, result: { warnings: [] } });
      expect(refusal(() => a.columnsChunk(three()))).toContain('(columns)');
      // (the builder, not the page, sees that a cell came twice)
      const { a: b, made: builder } = building();
      b.columnsChunk(three());
      builder.refuse = 'a cell sent twice';
      expect(refusal(() => b.columnsChunk(three()))).toContain('a cell sent twice');
    });

    it.each([
      ['a count that is not a number', { count: 'three' }],
      ['a count that is negative', { count: -1 }],
      ['a count that is not whole', { count: 1.5 }],
    ])('%s', (_name, patch) => {
      refuses({ ...three(), ...(patch as object) } as ColumnsMessage, 'columns of more cells than a chunk');
    });

    it('a count over the chunk the worker was asked for', () => {
      const big = encode(Array.from({ length: 21 }, (_, i) => [`${i}:0`, { value: i }] as [string, SpreadsheetCell]));
      refuses(big, 'columns of more cells than a chunk');
      const { a } = building();
      a.columnsChunk(encode(Array.from({ length: 20 }, (_, i) => [`${i}:0`, { value: i }] as [string, SpreadsheetCell])));
    });

    const LENGTH = 'a columns buffer that is not the length of its cells';
    it('a buffer that is too short, too long, detached, shared, or not a buffer', () => {
      refuses({ ...three(), buffer: new ArrayBuffer(columnBytes(3) - 1) }, LENGTH);
      refuses({ ...three(), buffer: new ArrayBuffer(columnBytes(3) + 1) }, LENGTH);
      refuses({ ...three(), count: 2 }, LENGTH);
      const detached = three();
      structuredClone(detached.buffer, { transfer: [detached.buffer] });
      expect(detached.buffer.byteLength).toBe(0);
      refuses(detached, LENGTH);
      refuses({ ...three(), buffer: new SharedArrayBuffer(columnBytes(3)) as unknown as ArrayBuffer }, LENGTH);
      refuses({ ...three(), buffer: new Uint8Array(columnBytes(3)) as unknown as ArrayBuffer }, LENGTH);
      refuses({ ...three(), buffer: undefined as unknown as ArrayBuffer }, LENGTH);
    });

    it('a text that is not a string, lists of styles or number formats that are not lists of objects, links that are not valid', () => {
      refuses({ ...three(), text: 5 as unknown as string }, 'a columns text that is not a string');
      const LISTS = 'a columns list of styles or number formats that is not one';
      refuses({ ...three(), styles: 'x' as unknown as never[] }, LISTS);
      refuses({ ...three(), formats: {} as never[] }, LISTS);
      refuses({ ...three(), styles: [1] as never[] }, LISTS);
      refuses({ ...three(), formats: [[]] as never[] }, LISTS);
      refuses({ ...three(), styles: new Array(65_536).fill({}) as never[] }, LISTS);
      const LINKS = 'columns links that are not valid';
      refuses({ ...three(), links: 'x' as unknown as never[] }, LINKS);
      refuses({ ...three(), links: [[0, 'a'], [1, 'b'], [2, 'c'], [2, 'd']] }, LINKS);
      refuses({ ...three(), links: [[2, 'a'], [1, 'b']] }, LINKS);
      refuses({ ...three(), links: [[1, 'a'], [1, 'b']] }, LINKS);
      refuses({ ...three(), links: [[3, 'a']] }, LINKS);
      refuses({ ...three(), links: [[-1, 'a']] }, LINKS);
      refuses({ ...three(), links: [[0.5, 'a']] }, LINKS);
      refuses({ ...three(), links: [[0, 5 as unknown as string]] }, LINKS);
      refuses({ ...three(), links: [[0]] as never }, LINKS);
      refuses({ ...three(), links: [5] as never }, LINKS);
    });

    it('a stand-in for a string that is not in the table', () => {
      refuses({ ...three(), links: [[2, { '\u0000s': 9 } as never]] }, 'a string that is not in the table');
    });

    it('a kind that is not a kind, in the value or in the flags', () => {
      refuses(edit((_m, c) => (c.kinds[1] = 5)), 'a columns kind that is not a kind');
      refuses(edit((_m, c) => (c.kinds[1] = 7)), 'a columns kind that is not a kind');
      refuses(edit((_m, c) => (c.kinds[1] = 16)), 'a columns kind that is not a kind');
      refuses(edit((_m, c) => (c.kinds[1] = 255)), 'a columns kind that is not a kind');
    });

    it('a row or a column outside the sheet', () => {
      const OUT = 'a columns row or column outside the sheet';
      refuses(edit((_m, c) => (c.rows[1] = -1)), OUT);
      refuses(edit((_m, c) => (c.rows[1] = 1_048_576)), OUT);
      refuses(edit((_m, c) => (c.rows[1] = 2_147_483_647)), OUT);
      refuses(edit((_m, c) => (c.cols[1] = 16_384)), OUT);
      refuses(edit((_m, c) => (c.cols[1] = 65_535)), OUT);
      const { a, made: builder } = building();
      a.columnsChunk(edit((_m, c) => ((c.rows[1] = 1_048_575), (c.cols[1] = 16_383))));
      expect(builder.chunks[0].columns.rows[1]).toBe(1_048_575);
    });

    it('a place of a style or a number format that is not in the list', () => {
      const PLACE = 'a columns style or number format that is not in the list';
      refuses(edit((_m, c) => (c.styleIds[1] = 2)), PLACE);
      refuses(edit((_m, c) => (c.formatIds[0] = 2)), PLACE);
      refuses(edit((_m, c) => (c.styleIds[1] = 65_535)), PLACE);
    });

    it('text ends that go down, that go past the text, that do not end at it, or that put a text where the value has none', () => {
      const ENDS = 'columns text ends that are not in order or not in the text';
      refuses(edit((_m, c) => (c.ends[1] = 0)), ENDS);
      refuses(edit((_m, c) => (c.ends[2] = c.ends[0] - 1)), ENDS);
      refuses(edit((m, c) => (c.ends[5] = m.text.length + 1)), ENDS);
      refuses(edit((m) => (m.text += 'x')), ENDS);
      refuses(edit((m) => (m.text = m.text.slice(1))), ENDS);
      refuses(edit((_m, c) => (c.ends[3] = c.ends[2] - 1)), ENDS);
      refuses(edit((_m, c) => (c.ends[2] = c.ends[1] - 1)), ENDS);
      refuses({ ...encode([]), text: 'x' }, ENDS);
      refuses(edit((_m, c) => (c.kinds[0] = 0)), 'a columns text for a value that has none');
    });

    it('a formula that does not match its kind, either way', () => {
      const FORMULA = 'a columns formula that does not match its kind';
      refuses(edit((_m, c) => (c.kinds[0] &= 7)), FORMULA);
      refuses(edit((_m, c) => (c.kinds[1] |= COLUMN_FORMULA)), FORMULA);
    });

    it('an array formula is refused by the builder, as it is when it comes as a pair', () => {
      const real = new Columns();
      real.refuse = 'an array formula in a sheet said to have none';
      const { a } = building(100, () => real);
      expect(refusal(() => a.columnsChunk(three()))).toContain('array formula');
    });

    it('checks every message before the builder sees any cell of it', () => {
      const { a, made: builder } = building();
      expect(refusal(() => a.columnsChunk(edit((_m, c) => (c.kinds[2] = 9))))).toContain('kind');
      expect(builder.chunks).toEqual([]);
    });
  });
});
