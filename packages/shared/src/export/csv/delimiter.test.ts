import { detectCsvDelimiter, detectCsvLoss, csvDelimiterName } from './loss';

describe('detectCsvDelimiter', () => {
  it('finds a semicolon or a tab that every line has the same number of', () => {
    expect(detectCsvDelimiter('a;b;c\n1;2;3\n')).toEqual({ delimiter: ';', lines: 2 });
    expect(detectCsvDelimiter('a\tb\n1\t2\n')).toEqual({ delimiter: '\t', lines: 2 });
  });

  it('finds the comma for a file read with another delimiter', () => {
    expect(detectCsvDelimiter('a,b\n1,2\n', ';')).toEqual({ delimiter: ',', lines: 2 });
    expect(detectCsvDelimiter('a,b\n1,2\n', '\t')).toEqual({ delimiter: ',', lines: 2 });
  });

  it('is null when the chosen delimiter fits, nothing else does, or there are no lines', () => {
    expect(detectCsvDelimiter('a,b\n1,2\n')).toBeNull();
    expect(detectCsvDelimiter('a;b\n1;2\n', ';')).toBeNull();
    expect(detectCsvDelimiter('one\ntwo\n')).toBeNull();
    expect(detectCsvDelimiter('')).toBeNull();
    expect(detectCsvDelimiter('\n \n')).toBeNull();
  });

  it('ignores delimiters inside quotes and takes uneven counts as no delimiter', () => {
    expect(detectCsvDelimiter('"a;b",c\n')).toBeNull();
    expect(detectCsvDelimiter('a;b;c\n1;2\n')).toBeNull();
  });

  it('prefers the one that makes more columns, and semicolon over tab on a tie', () => {
    expect(detectCsvDelimiter('a;b;c\td\n')).toEqual({ delimiter: ';', lines: 1 });
    expect(detectCsvDelimiter('a;b\tc\td\n')).toEqual({ delimiter: '\t', lines: 1 });
    expect(detectCsvDelimiter('a;b\tc\n')).toEqual({ delimiter: ';', lines: 1 });
  });

  it('looks at the first 20 lines only', () => {
    const lines = Array.from({ length: 30 }, () => 'a;b').join('\n');
    expect(detectCsvDelimiter(lines)?.lines).toBe(20);
  });
});

describe('detectCsvLoss', () => {
  it('says what the file would lose, and names the delimiter to use instead', () => {
    expect(detectCsvLoss('a;b\n1;2\n')).toEqual({
      format: 'csv',
      items: [{ id: 'csv.delimiter', label: 'semicolon-separated line(s)', count: 2, effect: 'only commas split columns, so each line imports into a single column', delimiter: ';' }],
    });
    expect(detectCsvLoss('a,b\n1,2\n', '\t').items[0]).toMatchObject({ delimiter: ',', effect: 'only tabs split columns, so each line imports into a single column' });
  });

  it('is empty for a file the delimiter fits', () => {
    expect(detectCsvLoss('a,b\n').items).toEqual([]);
    expect(detectCsvLoss('a\tb\n', '\t').items).toEqual([]);
  });

  it('names the delimiters', () => {
    expect([',', ';', '\t'].map((d) => csvDelimiterName(d as ',' | ';' | '\t'))).toEqual(['comma', 'semicolon', 'tab']);
  });
});
