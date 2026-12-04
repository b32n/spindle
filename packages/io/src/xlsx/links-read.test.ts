import type { SpreadsheetSheet, XlsxRelationship } from '@b32nio/spindle-shared/export/xlsx';
import { DEFAULT_IMPORT_LIMITS } from '../common/safe-zip';
import { DEFAULT_THEME_COLORS } from './read/colors';
import { MAX_HYPERLINKS, readBudget, readSheet } from './read/sheet';
import { parseStyles } from './read/styles';
import { el, MAIN_NS, REL_NS } from './read/test-support';

// The hyperlinks of a sheet as readSheet applies them to cells: what is kept, what is refused (and counted in one warning per reason).

const rel = (id: string, target: string): XlsxRelationship => ({ id, type: 'x/hyperlink', kind: 'hyperlink', target, external: true });
const OK = 'https://example.com/a';

function read(tail: string, o: { rels?: XlsxRelationship[]; rows?: string; ranges?: number } = {}): { sheet: SpreadsheetSheet; warnings: string[] } {
  const warnings: string[] = [];
  const rows = o.rows ?? '<row r="1"><c r="A1" t="inlineStr"><is><t>text</t></is></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row><row r="2"><c r="A2"><v>4</v></c></row>';
  const sheet = readSheet(
    `<worksheet ${MAIN_NS} ${REL_NS}><sheetData>${rows}</sheetData>${tail}</worksheet>`,
    { name: 'S', sheetId: 1, state: 'visible', relId: 'rId1', kind: 'worksheet', part: 'xl/worksheets/sheet1.xml', rels: o.rels ?? [rel('rId1', OK)], commentParts: { threadedComments: [] } },
    {
      styles: parseStyles(el(`<styleSheet ${MAIN_NS}/>`), DEFAULT_THEME_COLORS),
      sharedStrings: [],
      colors: { themeColors: DEFAULT_THEME_COLORS },
      budget: readBudget({ ...DEFAULT_IMPORT_LIMITS, ...(o.ranges === undefined ? {} : { maxRanges: o.ranges }) }),
      warn: (m) => warnings.push(m),
    }
  );
  return { sheet, warnings };
}

const links = (inner: string) => `<hyperlinks>${inner}</hyperlinks>`;
const linkOf = (sheet: SpreadsheetSheet, key = '0:0') => sheet.cells.get(key)?.hyperlink;
const refused = (n: number, what: string) => `S: ${n} hyperlink(s) with ${what} were kept as plain text (only http, https, mailto, tel and links inside the workbook are kept).`;
const W = {
  scheme: 'a script, file, relative or unknown address',
  empty: 'no address',
  long: 'an address over 2,083 characters',
  hidden: 'a blank, control or invisible character inside the address',
};

describe('hyperlinks: what is kept', () => {
  it('reads an external address as the string, with a tooltip as an object', () => {
    const { sheet, warnings } = read(links('<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" r:id="rId1" tooltip="go there"/>'));
    expect(warnings).toEqual([]);
    expect(linkOf(sheet)).toBe(OK);
    expect(linkOf(sheet, '0:1')).toEqual({ url: OK, tooltip: 'go there' });
    expect(sheet.cells.get('0:0')?.value).toBe('text');
  });

  it('keeps mailto and tel, in any case, and an address with surrounding blanks trimmed', () => {
    const rels = [rel('a', 'mailto:me@example.com'), rel('b', 'tel:+4912345'), rel('c', 'HTTPS://EXAMPLE.COM/'), rel('d', '  http://x.org/  ')];
    const { sheet, warnings } = read(links('<hyperlink ref="A1" r:id="a"/><hyperlink ref="B1" r:id="b"/><hyperlink ref="C1" r:id="c"/><hyperlink ref="A2" r:id="d"/>'), { rels });
    expect(warnings).toEqual([]);
    expect([linkOf(sheet), linkOf(sheet, '0:1'), linkOf(sheet, '0:2'), linkOf(sheet, '1:0')]).toEqual(['mailto:me@example.com', 'tel:+4912345', 'HTTPS://EXAMPLE.COM/', 'http://x.org/']);
  });

  it('reads an internal location as an object, with a tooltip', () => {
    const { sheet } = read(links('<hyperlink ref="A1" location="Sheet2!A1"/><hyperlink ref="B1" location="&apos;My Sheet&apos;!B2:C3" tooltip="t"/><hyperlink ref="C1" location="DefinedName"/>'));
    expect(linkOf(sheet)).toEqual({ location: 'Sheet2!A1' });
    expect(linkOf(sheet, '0:1')).toEqual({ location: "'My Sheet'!B2:C3", tooltip: 't' });
    expect(linkOf(sheet, '0:2')).toEqual({ location: 'DefinedName' });
  });

  it('appends the location as a fragment to an http or https address that has none, and to nothing else', () => {
    const rels = [rel('a', 'https://example.com/p'), rel('b', 'https://example.com/p#x'), rel('c', 'mailto:a@b.c'), rel('d', 'http://example.com')];
    const { sheet } = read(links('<hyperlink ref="A1" r:id="a" location="frag"/><hyperlink ref="B1" r:id="b" location="frag"/><hyperlink ref="C1" r:id="c" location="frag"/><hyperlink ref="A2" r:id="d" location="Sheet1!A1"/>'), { rels });
    expect(linkOf(sheet)).toBe('https://example.com/p#frag');
    expect(linkOf(sheet, '0:1')).toBe('https://example.com/p#x');
    expect(linkOf(sheet, '0:2')).toBe('mailto:a@b.c');
    expect(linkOf(sheet, '1:0')).toBe('http://example.com#Sheet1!A1');
  });

  it('strips control characters from a tooltip (tabs and line breaks stay) and drops a tooltip that is nothing else', () => {
    const { sheet } = read(links('<hyperlink ref="A1" r:id="rId1" tooltip="a&#1;b&#7;c&#9;d&#10;e&#x202e;f"/><hyperlink ref="B1" r:id="rId1" tooltip="&#1;&#2;"/><hyperlink ref="C1" r:id="rId1" tooltip="   "/>'));
    expect(linkOf(sheet)).toEqual({ url: OK, tooltip: 'abc\td\nef' });
    expect(linkOf(sheet, '0:1')).toBe(OK);
    expect(linkOf(sheet, '0:2')).toBe(OK);
  });

  it('cuts a tooltip at 255 characters', () => {
    const { sheet } = read(links(`<hyperlink ref="A1" r:id="rId1" tooltip="${'t'.repeat(400)}"/>`));
    expect((linkOf(sheet) as { tooltip: string }).tooltip).toHaveLength(255);
  });

  it('keeps a formula and its link, and the details list the link as the file had it', () => {
    const { sheet } = read(links('<hyperlink ref="A1" r:id="rId1" display="d"/>'), { rows: '<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>' });
    expect(sheet.cells.get('0:0')).toMatchObject({ value: 2, formula: '1+1', hyperlink: OK });
    expect(sheet.details?.hyperlinks).toEqual([{ ref: 'A1', target: OK, display: 'd' }]);
  });

  it('gives a link on an empty cell nothing', () => {
    const { sheet, warnings } = read(links('<hyperlink ref="Z9" r:id="rId1"/>'));
    expect([...sheet.cells.values()].some((c) => c.hyperlink !== undefined)).toBe(false);
    expect(warnings).toEqual([]);
  });

  it('a link without target or location gives nothing and is not a warning', () => {
    const { sheet, warnings } = read(links('<hyperlink ref="A1"/><hyperlink ref="B1" display="x"/>'));
    expect(linkOf(sheet)).toBeUndefined();
    expect(warnings).toEqual([]);
  });

  it('a link with a missing relationship is warned about, and with a location it is still the location', () => {
    const { sheet, warnings } = read(links('<hyperlink ref="A1" r:id="nope"/><hyperlink ref="B1" r:id="nope" location="S!A1"/>'));
    expect(linkOf(sheet)).toBeUndefined();
    expect(linkOf(sheet, '0:1')).toEqual({ location: 'S!A1' });
    expect(warnings).toHaveLength(2);
    expect(warnings[0]).toMatch(/names the relationship nope, which the sheet does not have/);
  });
});

describe('hyperlinks: what is refused', () => {
  const rels = (...targets: string[]): XlsxRelationship[] => targets.map((t, i) => rel(`r${i}`, t));
  const refs = (n: number) => Array.from({ length: n }, (_, i) => `<hyperlink ref="${['A1', 'B1', 'C1', 'A2'][i]}" r:id="r${i}"/>`).join('');

  it.each([
    ['javascript', 'javascript:alert(1)'],
    ['mixed case', 'JaVaScRiPt:alert(1)'],
    ['leading space', '  javascript:alert(1)'],
    ['data', 'data:text/html,<b>x</b>'],
    ['file', 'file:///etc/passwd'],
    ['vbscript', 'vbscript:x'],
    ['relative', '../other.xlsx'],
    ['relative with a colon later', 'folder/a:b'],
    ['no scheme', 'example.com'],
    ['percent-encoded scheme', '%6Aavascript:alert(1)'],
    ['percent-encoded colon', 'javascript%3Aalert(1)'],
    ['a scheme only', 'https:'],
    ['ftp', 'ftp://example.com/'],
    ['unc path', '\\\\server\\share'],
    ['protocol-relative', '//example.com/x'],
    ['blank scheme prefix', 'xhttps://example.com'],
  ])('does not apply %s (%s) and warns once with the scheme reason', (_why, target) => {
    const { sheet, warnings } = read(links(refs(1)), { rels: rels(target) });
    expect(linkOf(sheet)).toBeUndefined();
    expect(sheet.cells.get('0:0')?.value).toBe('text');
    expect(warnings).toEqual([refused(1, W.scheme)]);
  });

  it.each([
    ['a tab inside the scheme', 'java\tscript:alert(1)'],
    ['a newline inside the scheme', 'java\nscript:alert(1)'],
    ['a control character', 'https://example.com/\u0001'],
    ['a NUL', 'https://example.com/\u0000'],
    ['a space inside an http address', 'https://a b'],
    ['an ideographic space inside', 'https://a\u3000b'],
    ['a DEL', 'https://example.com/\u007f'],
    ['a no-break space', 'https://example.com/\u00a0x'],
    ['a zero-width space', 'https://exa\u200bmple.com'],
    ['a right-to-left override', 'https://example.com/\u202e'],
    ['a byte order mark', 'https://exam\ufeffple.com'],
    ['a line separator', 'https://example.com/\u2028x'],
  ])('does not apply an address with %s and warns with the hidden-character reason', (_why, target) => {
    const { sheet, warnings } = read(links(refs(1)), { rels: rels(target) });
    expect(linkOf(sheet)).toBeUndefined();
    expect(warnings).toEqual([refused(1, W.hidden)]);
  });

  it('blanks at the ends of an address (a byte order mark, a line separator, tabs) are trimmed, not refused', () => {
    expect(linkOf(read(links(refs(1)), { rels: rels('\ufeffhttps://example.com/\u2028') }).sheet)).toBe('https://example.com/');
    expect(linkOf(read(links(refs(1)), { rels: rels('\thttps://example.com/\n') }).sheet)).toBe('https://example.com/');
  });

  it('an empty or blank address has no address; one over 2,083 characters is too long', () => {
    const long = `https://example.com/${'a'.repeat(2083)}`;
    const huge = `https://example.com/${'a'.repeat(100_000)}`;
    const { sheet, warnings } = read(links(refs(4)), { rels: rels('', '   ', long, huge) });
    expect([...sheet.cells.values()].some((c) => c.hyperlink !== undefined)).toBe(false);
    expect(warnings).toEqual([refused(2, W.empty), refused(2, W.long)]);
  });

  it('an address of exactly 2,083 characters is kept', () => {
    const url = `https://e.com/${'a'.repeat(2083 - 14)}`;
    expect(url).toHaveLength(2083);
    expect(linkOf(read(links(refs(1)), { rels: rels(url) }).sheet)).toBe(url);
  });

  it('counts the refused links of a reason in one warning, and the reasons in one warning each', () => {
    const { sheet, warnings } = read(links(refs(4)), { rels: rels('javascript:a', 'file:///b', 'java\tscript:c', OK) });
    expect(linkOf(sheet, '1:0')).toBe(OK);
    expect(linkOf(sheet)).toBeUndefined();
    expect(warnings).toEqual([refused(2, W.scheme), refused(1, W.hidden)]);
  });

  it('refuses a location with a control character or over 255 characters, with the hidden reason', () => {
    const { sheet, warnings } = read(links(`<hyperlink ref="A1" location="a&#1;b"/><hyperlink ref="B1" location="${'x'.repeat(256)}"/><hyperlink ref="C1" location="   "/>`));
    expect([...sheet.cells.values()].some((c) => c.hyperlink !== undefined)).toBe(false);
    expect(warnings).toEqual([refused(3, W.hidden)]);
  });

  it('a refused target is not rescued by a good location', () => {
    const { sheet, warnings } = read(links('<hyperlink ref="A1" r:id="r0" location="Sheet2!A1"/>'), { rels: rels('javascript:x') });
    expect(linkOf(sheet)).toBeUndefined();
    expect(warnings).toEqual([refused(1, W.scheme)]);
  });

  it('refused links stay listed in the details as the file had them', () => {
    const { sheet } = read(links(refs(1)), { rels: rels('javascript:x') });
    expect(sheet.details?.hyperlinks).toEqual([{ ref: 'A1', target: 'javascript:x' }]);
  });

  it('hostile names as targets, ids and locations are refused or plain, and nothing is polluted', () => {
    const { sheet, warnings } = read(
      links('<hyperlink ref="A1" r:id="__proto__"/><hyperlink ref="B1" r:id="r0" __proto__="x" constructor="y"/><hyperlink ref="C1" location="__proto__"/><hyperlink ref="A2" location="constructor" tooltip="toString"/>'),
      { rels: [rel('r0', '__proto__'), rel('__proto__', 'constructor')] }
    );
    expect(linkOf(sheet)).toBeUndefined();
    expect(linkOf(sheet, '0:1')).toBeUndefined();
    expect(linkOf(sheet, '0:2')).toEqual({ location: '__proto__' });
    expect(linkOf(sheet, '1:0')).toEqual({ location: 'constructor', tooltip: 'toString' });
    expect(warnings).toEqual([refused(2, W.scheme)]);
    expect(Object.keys(Object.prototype)).toEqual([]);
    expect(({} as Record<string, unknown>).y).toBeUndefined();
  });
});

describe('hyperlinks: where they land', () => {
  it('the last of two links on one cell wins', () => {
    const { sheet } = read(links('<hyperlink ref="A1" r:id="a"/><hyperlink ref="A1" r:id="b"/>'), { rels: [rel('a', 'https://one.example/'), rel('b', 'https://two.example/')] });
    expect(linkOf(sheet)).toBe('https://two.example/');
  });

  it('where ranges overlap the last wins, and the cells outside the overlap keep their own', () => {
    const { sheet } = read(links('<hyperlink ref="A1:C1" r:id="a"/><hyperlink ref="B1:C1" r:id="b"/><hyperlink ref="C1" location="X!A1"/>'), { rels: [rel('a', 'https://one.example/'), rel('b', 'https://two.example/')] });
    expect(linkOf(sheet)).toBe('https://one.example/');
    expect(linkOf(sheet, '0:1')).toBe('https://two.example/');
    expect(linkOf(sheet, '0:2')).toEqual({ location: 'X!A1' });
  });

  it('a refused link later in the file does not take away an earlier good one on the cell', () => {
    const { sheet } = read(links('<hyperlink ref="A1" r:id="a"/><hyperlink ref="A1" r:id="b"/>'), { rels: [rel('a', OK), rel('b', 'javascript:x')] });
    expect(linkOf(sheet)).toBe(OK);
  });

  it('gives each cell of a range its own copy of the object', () => {
    const { sheet } = read(links('<hyperlink ref="A1:C1" location="S!A1" tooltip="t"/>'));
    const a = linkOf(sheet, '0:0') as { location: string; tooltip?: string };
    const b = linkOf(sheet, '0:1') as { location: string; tooltip?: string };
    expect(a).toEqual(b);
    expect(a).not.toBe(b);
    a.tooltip = 'changed';
    a.location = 'Other!A1';
    expect(b).toEqual({ location: 'S!A1', tooltip: 't' });
    expect(linkOf(sheet, '0:2')).toEqual({ location: 'S!A1', tooltip: 't' });
  });

  it('a link on the anchor of a merge is kept; one on a cell the merge covers is not (the cell is dropped)', () => {
    const rows = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row>';
    const { sheet } = read('<mergeCells><mergeCell ref="A1:B1"/></mergeCells>' + links('<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" r:id="rId1"/><hyperlink ref="C1" r:id="rId1"/>'), { rows });
    expect(linkOf(sheet)).toBe(OK);
    expect(sheet.cells.has('0:1')).toBe(false);
    expect(linkOf(sheet, '0:2')).toBe(OK);
    expect(sheet.mergedRanges).toEqual([{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }]);
  });

  it('a link over the whole merged range lands on its anchor only', () => {
    const rows = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>';
    const { sheet } = read('<mergeCells><mergeCell ref="A1:B1"/></mergeCells>' + links('<hyperlink ref="A1:B1" r:id="rId1"/>'), { rows });
    expect([...sheet.cells.entries()].map(([k, c]) => [k, c.hyperlink])).toEqual([['0:0', OK]]);
  });

  it('a range far past the cells costs only the cells there are', () => {
    const { sheet } = read(links('<hyperlink ref="A1:XFD1048576" r:id="rId1"/>'));
    expect([...sheet.cells.values()].every((c) => c.hyperlink === OK)).toBe(true);
  });
});

describe('hyperlinks: counts', () => {
  const rels = [rel('rId1', OK)];
  const link = (i: number) => `<hyperlink ref="A${i + 1}" r:id="rId1"/>`;
  const rows = '<row r="1"><c r="A1"><v>1</v></c></row>';

  it('reads at most MAX_HYPERLINKS from one sheet and says how many were left out', () => {
    const many = Array.from({ length: MAX_HYPERLINKS + 5 }, (_, i) => link(i)).join('');
    const { sheet, warnings } = read(links(many), { rels, rows });
    expect(sheet.details?.hyperlinks).toHaveLength(MAX_HYPERLINKS);
    expect(warnings).toEqual([`S: 5 hyperlink(s) were left out (the limit is ${MAX_HYPERLINKS} per sheet and maxRanges for the workbook).`]);
  });

  it('draws on the maxRanges budget of the package, and the left out ones are counted', () => {
    const { sheet, warnings } = read(links(Array.from({ length: 5 }, (_, i) => link(i)).join('')), { rels, rows, ranges: 2 });
    expect(sheet.details?.hyperlinks).toHaveLength(2);
    expect(warnings).toEqual([`S: 3 hyperlink(s) were left out (the limit is ${MAX_HYPERLINKS} per sheet and maxRanges for the workbook).`]);
  });

  it('applies 100,000 links of a sheet without a failure (the count is the thing here, not the time)', () => {
    const n = 100_000;
    const body = Array.from({ length: n }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`).join('');
    const { sheet, warnings } = read(links(Array.from({ length: n }, (_, i) => link(i)).join('')), { rels, rows: body });
    expect(sheet.details?.hyperlinks).toHaveLength(MAX_HYPERLINKS);
    expect([...sheet.cells.values()].filter((c) => c.hyperlink !== undefined)).toHaveLength(MAX_HYPERLINKS);
    expect(warnings).toHaveLength(1);
  }, 60_000);
});
