import { exportCsv, importCsv, CSV_DELIMITERS, type CsvCellValue, type CsvDelimiter } from './index';

describe('CSV import', () => {
  it('handles CRLF line endings without a trailing \\r on the last column', () => {
    const { rows } = importCsv('a,b\r\nc,d\r\n');
    expect(rows[0][1]).toBe('b');
    expect(rows[1][1]).toBe('d');
  });

  it('keeps a quoted field that contains a newline as one cell', () => {
    const { rows } = importCsv('"line1\nline2",z\n');
    expect(rows[0][0]).toBe('line1\nline2');
    expect(rows[0][1]).toBe('z');
    // No phantom extra row from the embedded newline.
    expect(rows.length).toBe(1);
  });

  it('handles quoted commas and escaped quotes', () => {
    const { rows } = importCsv('"a,b","c""d"\n');
    expect(rows[0][0]).toBe('a,b');
    expect(rows[0][1]).toBe('c"d');
  });

  it('preserves a whitespace-only field between commas', () => {
    const { rows } = importCsv('a, ,c\n');
    expect(rows[0][1]).toBe(' ');
    expect(rows[0][2]).toBe('c');
  });

  it('coerces round-trip-safe numeric strings to numbers, and preserves the rest as text', () => {
    const { rows } = importCsv('42,3.14,007,1e21,5.0\n');
    expect(rows[0]).toEqual([42, 3.14, '007', '1e21', '5.0']);
  });
});

describe('CSV export', () => {
  it('quotes fields containing commas, quotes, or newlines', () => {
    const csv = exportCsv({ rows: [['a,b', 'c"d', 'e\nf', 'plain']] });
    expect(csv).toBe('"a,b","c""d","e\nf",plain');
  });

  it('guards a leading formula-trigger character in a string value', () => {
    const csv = exportCsv({ rows: [['=1+1', '+SUM(A1)', '-5text', '@cmd', 'safe']] });
    expect(csv).toBe("'=1+1,'+SUM(A1),'-5text,'@cmd,safe");
  });

  it('never guards or quotes numbers/booleans', () => {
    const csv = exportCsv({ rows: [[-5, 42, true, false]] });
    expect(csv).toBe('-5,42,true,false');
  });

  it('renders null as an empty field', () => {
    const csv = exportCsv({ rows: [[null, 'a', null]] });
    expect(csv).toBe(',a,');
  });
});

describe('CSV export -> import round-trips', () => {
  it('round-trips cells containing commas and newlines', () => {
    const csv = exportCsv({ rows: [['x\ny', 'a,b'], ['plain', null]] });
    const { rows } = importCsv(csv);
    expect(rows[0][0]).toBe('x\ny');
    expect(rows[0][1]).toBe('a,b');
    expect(rows[1][0]).toBe('plain');
  });
});

describe('CSV delimiters', () => {
  it.each([
    [',', 'a,b,c\n1,2,3'],
    [';', 'a;b;c\n1;2;3'],
    ['\t', 'a\tb\tc\n1\t2\t3'],
  ] as const)('writes and reads %j', (delimiter, text) => {
    const rows: CsvCellValue[][] = [['a', 'b', 'c'], [1, 2, 3]];
    expect(exportCsv({ rows, delimiter })).toBe(text);
    expect(importCsv(text, { delimiter }).rows).toEqual(rows);
  });

  it('quotes a field that holds the delimiter in use, and only that one', () => {
    expect(exportCsv({ rows: [['a;b', 'c,d', 'e\tf']], delimiter: ';' })).toBe('"a;b";c,d;e\tf');
    expect(exportCsv({ rows: [['a;b', 'c,d', 'e\tf']], delimiter: '\t' })).toBe('a;b\tc,d\t"e\tf"');
  });

  it('does not split on the delimiters it is not given, or inside quotes', () => {
    expect(importCsv('"a;b";c,d\n', { delimiter: ';' }).rows).toEqual([['a;b', 'c,d']]);
    expect(importCsv('a;b,c\n').rows).toEqual([['a;b', 'c']]);
    expect(importCsv('"x\ty"\tz\n', { delimiter: '\t' }).rows).toEqual([['x\ty', 'z']]);
  });

  it('quotes an embedded carriage return (bare, it would end the row on the way back)', () => {
    expect(exportCsv({ rows: [['a\rb']] })).toBe('"a\rb"');
    expect(importCsv(exportCsv({ rows: [['a\rb', 'c']] })).rows).toEqual([['a\rb', 'c']]);
  });
});

describe('CSV quote-all', () => {
  it('quotes every field, numbers, booleans and empty cells included', () => {
    expect(exportCsv({ rows: [['a', 1, true, null, 'b"c']], quoteAll: true })).toBe('"a","1","true","","b""c"');
  });

  it('keeps the formula guard: the quote prefix goes inside the quotes', () => {
    expect(exportCsv({ rows: [['=1+1', '\tx', '\ry']], quoteAll: true, delimiter: ';' })).toBe('"\'=1+1";"\'\tx";"\'\ry"');
  });

  it('is off by default and when false', () => {
    expect(exportCsv({ rows: [['a', 1]] })).toBe('a,1');
    expect(exportCsv({ rows: [['a', 1]], quoteAll: false })).toBe('a,1');
  });
});

describe('CSV round trip for every delimiter and quote-all', () => {
  const grid: CsvCellValue[][] = [
    ['name', 'note', 'qty', 'ok'],
    ['x;y', 'tab\there', 1.5, true],
    ['line1\nline2', 'cr\rhere', -3, false],
    ['say "hi"', 'a,b', 0, null],
    ['é日🙂', '  padded  ', 1e-7, 'plain'],
    ['007', '1e21', 5, 'x'],
  ];
  const expected = grid.map((row) => row.map((v) => (v === true ? 'true' : v === false ? 'false' : v)));

  it.each(CSV_DELIMITERS.flatMap((d) => [[d, false] as const, [d, true] as const]))('%j quoteAll=%s', (delimiter, quoteAll) => {
    const back = importCsv(exportCsv({ rows: grid, delimiter, quoteAll }), { delimiter }).rows;
    // booleans come back as their text and empty cells as empty text (the same as before); everything else as written
    expect(back.map((row) => row.map((v) => (v === '' ? null : v)))).toEqual(expected);
  });

  it('a formula-like text comes back with the guard quote, as text, for every delimiter', () => {
    for (const delimiter of CSV_DELIMITERS as readonly CsvDelimiter[]) {
      const texts = ['=HYPERLINK("http://x","y")', '@SUM(A1:A2)', '+cmd|calc', '-2+3', '\t=1+1', '\r=1+1'];
      const csv = exportCsv({ rows: [texts], delimiter });
      expect(importCsv(csv, { delimiter }).rows).toEqual([texts.map((t) => `'${t}`)]);
    }
  });
});

describe('CSV parsing of odd input', () => {
  it('reads CRLF, CR and LF mixed in one file', () => {
    expect(importCsv('a,b\r\nc,d\re,f\ng,h\r\n\r\ni,j').rows).toEqual([['a', 'b'], ['c', 'd'], ['e', 'f'], ['g', 'h'], [''], ['i', 'j']]);
  });

  it('keeps the rest of the text in the field of an unterminated quote', () => {
    expect(importCsv('a,"b\nc,d').rows).toEqual([['a', 'b\nc,d']]);
  });

  it('reads an escaped quote at the very end, and a quote in the middle of a field', () => {
    expect(importCsv('"a""').rows).toEqual([['a"']]);
    expect(importCsv('a"b,c"d,e\n').rows).toEqual([['ab,cd', 'e']]);
  });

  it('is empty for no text, and one empty row for a lone newline', () => {
    expect(importCsv('').rows).toEqual([]);
    expect(importCsv('\n').rows).toEqual([]);
  });

  it('passes NULs and lone surrogates through as characters', () => {
    expect(importCsv('a\0b,\ud800\n').rows).toEqual([['a\0b', '\ud800']]);
  });
});

describe('the package entry', () => {
  it('exports the encoding and delimiter helpers beside the reader and writer', async () => {
    const entry = await import('./index');
    expect(Object.keys(entry).sort()).toEqual(expect.arrayContaining(['CSV_DELIMITERS', 'decodeCsvBytes', 'detectCsvDelimiter', 'detectCsvLoss', 'exportCsv', 'importCsv']));
    expect(entry.decodeCsvBytes(new Uint8Array(0)).text).toBe('');
    expect(entry.detectCsvDelimiter('a;b\n')?.delimiter).toBe(';');
    expect(entry.detectCsvLoss('a,b').items).toEqual([]);
  });
});
