import {
  anchorRefs,
  columnLetters,
  moveRowIds,
  parseRefToken,
  resolveRefs,
  sanitizeAnchors,
  scanRefSpans,
  shrinkRangeCorners,
  type DeletedLines,
  type OpaqueRefData,
  type OpaqueAnchorData,
  type RefAnchorEnv,
  type RefResolveEnv,
} from './opaque-refs';

// A tiny workbook: sheets by id with their names and the ids of their rows and columns (id = `<sheet><axis><index at the start>`), moved by tests.
class Lines {
  rows = new Map<string, number>();
  cols = new Map<string, number>();
  constructor(readonly id: string, public name: string) {}
  ensureRowId(row: number): string {
    const id = `${this.id}r${row}`;
    if (!this.rows.has(id)) this.rows.set(id, row);
    return id;
  }
  ensureColId(col: number): string {
    const id = `${this.id}c${col}`;
    if (!this.cols.has(id)) this.cols.set(id, col);
    return id;
  }
}

function world(): { sheets: Map<string, Lines>; anchor: RefAnchorEnv; resolve: RefResolveEnv } {
  const sheets = new Map([['d', new Lines('d', 'Data')], ['o', new Lines('o', "O'Brien")], ['s', new Lines('s', 'My Sheet')]]);
  return {
    sheets,
    anchor: {
      sheetByName: (name) => [...sheets.values()].find((s) => s.name.toLowerCase() === name.toLowerCase())?.id,
      lines: (id) => sheets.get(id),
    },
    resolve: {
      fileName: (id) => sheets.get(id)?.name,
      rowIndex: (id, line) => sheets.get(id)?.rows.get(line),
      colIndex: (id, line) => sheets.get(id)?.cols.get(line),
    },
  };
}

/** Insert `count` rows at `at` of a sheet (every id at or after it moves down). */
function insertRows(l: Lines, at: number, count: number): void {
  for (const [id, i] of l.rows) if (i >= at) l.rows.set(id, i + count);
}
function deleteRows(l: Lines, at: number, count: number): void {
  for (const [id, i] of [...l.rows]) {
    if (i >= at && i < at + count) l.rows.delete(id);
    else if (i >= at + count) l.rows.set(id, i - count);
  }
}
function insertCols(l: Lines, at: number, count: number): void {
  for (const [id, i] of l.cols) if (i >= at) l.cols.set(id, i + count);
}
function deleteCols(l: Lines, at: number, count: number): void {
  for (const [id, i] of [...l.cols]) {
    if (i >= at && i < at + count) l.cols.delete(id);
    else if (i >= at + count) l.cols.set(id, i - count);
  }
}

describe('columnLetters', () => {
  it('writes 0-based columns as letters', () => {
    expect([0, 25, 26, 27, 701, 702, 16383].map(columnLetters)).toEqual(['A', 'Z', 'AA', 'AB', 'ZZ', 'AAA', 'XFD']);
  });
});

describe('parseRefToken', () => {
  it('reads a cell, a range, whole columns and whole rows, with their $ marks', () => {
    expect(parseRefToken('B3')).toMatchObject({ form: 'cell', r1: 2, c1: 1, r2: 2, c2: 1, abs: 0 });
    expect(parseRefToken('$B$3')).toMatchObject({ form: 'cell', abs: 3 | 12 });
    expect(parseRefToken('$B3')).toMatchObject({ form: 'cell', abs: 2 | 8 });
    expect(parseRefToken('b3:D$7')).toMatchObject({ form: 'range', r1: 2, c1: 1, r2: 6, c2: 3, abs: 4 });
    expect(parseRefToken('$A$1:$C$3')).toMatchObject({ form: 'range', abs: 15 });
    expect(parseRefToken('A:C')).toMatchObject({ form: 'cols', r1: 0, r2: 1_048_575, c1: 0, c2: 2, abs: 0 });
    expect(parseRefToken('$C:$A')).toMatchObject({ form: 'cols', c1: 0, c2: 2, abs: 2 | 8 });
    expect(parseRefToken('3:5')).toMatchObject({ form: 'rows', r1: 2, r2: 4, c1: 0, c2: 16383 });
    expect(parseRefToken('$5:$3')).toMatchObject({ form: 'rows', r1: 2, r2: 4, abs: 1 | 4 });
  });
  it('puts the corners of a range written the other way round in order, and gives up its $ marks', () => {
    expect(parseRefToken('$D$7:$B$3')).toMatchObject({ form: 'range', r1: 2, c1: 1, r2: 6, c2: 3, abs: 0 });
  });
  it('reads the name of a sheet, plain or quoted, with its entities', () => {
    expect(parseRefToken('Data!B2')).toMatchObject({ sheetName: 'Data', form: 'cell' });
    expect(parseRefToken("'My Sheet'!B2:C3")).toMatchObject({ sheetName: 'My Sheet', form: 'range' });
    expect(parseRefToken("'O''Brien'!B2")).toMatchObject({ sheetName: "O'Brien" });
    expect(parseRefToken('&apos;O&apos;&apos;Brien&apos;!B2')).toMatchObject({ sheetName: "O'Brien" });
    expect(parseRefToken('R&amp;D!B2')).toMatchObject({ sheetName: 'R&D' });
  });
  it('is undefined for anything else: names, formulas, 3-D and structured references, bad numbers, bad quoting, text with a <', () => {
    for (const bad of ['', 'Total', 'A1+B1', 'Sheet1:Sheet3!A1', 'A!B!C1', "'x'y!A1", "'Unterminated!A1", "''!A1", '!A1', 'A1:', 'A1:B', ':B2', 'A0', 'XFE1', 'A1048577', '1048577:2', 'A:XFE', '0:3', 'Data[Col]', '&bogus;', '<x>', "'Sheet1:Sheet3'!A1", 'AAAA1', 'A1:B2:C3']) {
      expect(parseRefToken(bad)).toBeUndefined();
    }
  });
});

describe('scanRefSpans', () => {
  const texts = (xml: string, scope: Parameters<typeof scanRefSpans>[1]): string[] | undefined => scanRefSpans(xml, scope)?.map((s) => xml.slice(s.start, s.end));
  it('finds the ranges of a sheet element: attributes by name, the text of sqref and f, the sheet of a data reference, a watched cell', () => {
    const xml =
      '<extLst><ext><x14:sparklines><x14:sparkline><xm:f>Data!B2:E2</xm:f><xm:sqref>F2</xm:sqref></x14:sparkline></x14:sparklines></ext></extLst>' +
      '<protectedRanges><protectedRange sqref="A1:B2 D4" name="x"/></protectedRanges>' +
      '<customSheetViews><customSheetView guid="g"><pane topLeftCell="C3"/><selection activeCell="C4" sqref=\'C4\'/><autoFilter ref="A1:C9"/></customSheetView></customSheetViews>' +
      '<cellWatches><cellWatch r="B2"/><x r="B3"/></cellWatches><dataConsolidate><dataRefs><dataRef ref="A1:A3" sheet="Data"/></dataRefs></dataConsolidate>';
    expect(texts(xml, 'sheet')).toEqual(['Data!B2:E2', 'F2', 'A1:B2 D4', 'C3', 'C4', 'C4', 'A1:C9', 'B2', 'A1:A3', 'Data']);
  });
  it('skips what is not a range of that kind of text: other attributes, other elements, other scopes, empty text, a self-closing element', () => {
    expect(texts('<a b="A1" ref="A1:B2"><xm:f/><xm:f></xm:f><sqref/></a>', 'sheet')).toEqual(['A1:B2']);
    expect(texts('<table ref="A1:B2"><autoFilter ref="A1:B2"/><sortState ref="A2:B2"><sortCondition ref="A2:A3"/></sortState><tableColumn ref="Z9"/></table>', 'table')).toEqual(['A1:B2', 'A1:B2', 'A2:B2', 'A2:A3']);
    expect(texts('<pivotTableDefinition ref="A1"><location ref="A3:B7"/><other ref="Z1"/></pivotTableDefinition>', 'pivotTable')).toEqual(['A3:B7']);
    expect(texts('<x ref="A1"><cacheSource><worksheetSource ref="A1:D6" sheet="Data"/><y ref="A1"/></cacheSource></x>', 'pivotCache')).toEqual(['A1:D6', 'Data']);
    expect(texts('<c:ser><c:f>Data!$A$1:$A$3</c:f><c:x ref="A1" sqref="B1"/></c:ser>', 'chart')).toEqual(['Data!$A$1:$A$3']);
    expect(texts('<c:f>A1</c:f><xm:sqref>A1</xm:sqref>', 'table')).toEqual([]);
  });
  it('gives each span the element and the parent it is in, and the sheet attribute next to a ref', () => {
    const xml = '<worksheetSource ref="A1:D6" sheet="Data"/>';
    const spans = scanRefSpans(xml, 'pivotCache') as NonNullable<ReturnType<typeof scanRefSpans>>;
    expect(spans.map((s) => [s.name, s.tag, s.parent, s.sibling !== undefined])).toEqual([['ref', 'worksheetSource', '', true], ['sheet', 'worksheetSource', '', false]]);
    const nested = scanRefSpans('<a><b><xm:f>A1</xm:f></b></a>', 'sheet') as NonNullable<ReturnType<typeof scanRefSpans>>;
    expect(nested[0]).toMatchObject({ name: 'f', parent: 'b' });
  });
  it('skips comments, CDATA, declarations and processing instructions, and closing tags', () => {
    expect(texts('<?xml version="1.0"?><!-- <a ref="Z1"/> --><a><![CDATA[<b ref="Z2"/>]]><!DOCTYPE x><c ref="A1"/></a>', 'table')).toEqual([]);
    expect(texts('<?xml version="1.0"?><!-- c --><a><![CDATA[x]]><!X><table ref="A1"/></a>', 'table')).toEqual(['A1']);
  });
  it('gives up on markup it cannot follow: a tag, comment, CDATA, instruction or closing tag cut short, a name missing, too many attributes, too deep', () => {
    for (const cut of ['<a ref="A1"', '<a', '<!-- x', '<![CDATA[ x', '<? x', '</a', '<!x', '< ']) expect(scanRefSpans(cut, 'sheet')).toBeUndefined();
    expect(scanRefSpans(`<a ${Array.from({ length: 1025 }, (_, i) => `a${i}="1"`).join(' ')}/>`, 'sheet')).toBeUndefined();
    expect(scanRefSpans('<a>'.repeat(257), 'sheet')).toBeUndefined();
    expect(scanRefSpans('<a>'.repeat(256) + '</a>'.repeat(256), 'sheet')).toEqual([]);
    expect(scanRefSpans(`<a>${'<b sqref="A1"/>'.repeat(50_001)}</a>`, 'sheet')).toBeUndefined();
  });
  it('reads a closing tag with nothing open, and an element that has no sparkline in it, as nothing special', () => {
    expect(texts('</a><b><xm:f>A1</xm:f></b>', 'sheet')).toEqual(['A1']);
    const spark = '<x14:sparkline><xm:f>A1</xm:f><xm:sqref>B1</xm:sqref></x14:sparkline>';
    expect((scanRefSpans(spark, 'sheet') as NonNullable<ReturnType<typeof scanRefSpans>>).map((s) => s.unit)).toEqual([undefined, [0, spark.length]]);
  });
  it('reads text after the last tag as nothing, and a text element at the very end of the text as nothing', () => {
    expect(texts('<a ref="A1"/>trailing', 'table')).toEqual([]);
    expect(texts('<xm:f>A1', 'sheet')).toEqual([]);
  });
});

describe('anchoring and resolving a text', () => {
  const spark =
    '<x14:sparkline><xm:f>Data!B2:E2</xm:f><xm:sqref>F2</xm:sqref></x14:sparkline>' + '<x14:sparkline><xm:f>Data!B3:E3</xm:f><xm:sqref>F3</xm:sqref></x14:sparkline>';

  it('anchors the ranges by the ids of their corners and gives the text back unchanged while nothing moved', () => {
    const w = world();
    const anchors = anchorRefs(spark, 'sheet', 'd', w.anchor);
    expect(anchors).toHaveLength(4);
    expect(anchors[0].refs?.[0]).toMatchObject({ text: 'Data!B2:E2', pre: true, form: 'range', at: [1, 1, 1, 4] });
    expect(anchors[0].refs?.[0].sheet).toBeUndefined();
    expect(anchors[1].refs?.[0]).toMatchObject({ text: 'F2', form: 'cell', at: [1, 5, 1, 5] });
    const done = resolveRefs(spark, anchors, 'd', w.resolve);
    expect(done.text).toBe(spark);
    expect(done.notes).toEqual([]);
  });

  it('moves a range with the rows and columns: an insert before, inside and after it, a delete before and inside it', () => {
    const rangeAfter = (edit: (l: Lines) => void, text = 'Data!B2:E5'): string => {
      const w = world();
      const xml = `<xm:f>${text}</xm:f>`;
      const anchors = anchorRefs(xml, 'sheet', 'd', w.anchor);
      edit(w.sheets.get('d') as Lines);
      return resolveRefs(xml, anchors, 'd', w.resolve).text;
    };
    expect(rangeAfter((l) => insertRows(l, 0, 2))).toBe('<xm:f>Data!B4:E7</xm:f>');
    expect(rangeAfter((l) => insertRows(l, 1, 1))).toBe('<xm:f>Data!B3:E6</xm:f>');
    expect(rangeAfter((l) => insertRows(l, 3, 2))).toBe('<xm:f>Data!B2:E7</xm:f>');
    expect(rangeAfter((l) => insertRows(l, 5, 2))).toBe('<xm:f>Data!B2:E5</xm:f>');
    expect(rangeAfter((l) => deleteRows(l, 0, 1))).toBe('<xm:f>Data!B1:E4</xm:f>');
    expect(rangeAfter((l) => deleteRows(l, 2, 2))).toBe('<xm:f>Data!B2:E3</xm:f>');
    expect(rangeAfter((l) => insertCols(l, 0, 1))).toBe('<xm:f>Data!C2:F5</xm:f>');
    expect(rangeAfter((l) => insertCols(l, 2, 3))).toBe('<xm:f>Data!B2:H5</xm:f>');
    expect(rangeAfter((l) => deleteCols(l, 2, 1))).toBe('<xm:f>Data!B2:D5</xm:f>');
    expect(rangeAfter((l) => insertRows(l, 0, 1), '$B$2:$E$5')).toBe('<xm:f>$B$3:$E$6</xm:f>');
    expect(rangeAfter((l) => insertRows(l, 0, 1), "Data!$B2:E$5")).toBe('<xm:f>Data!$B3:E$6</xm:f>');
  });

  it('writes a cell as a cell, whole columns and rows as they were, and the open end of a range at the last row or column where it was', () => {
    const w = world();
    const xml = '<xm:sqref>C3 D:E 4:6 A1:A1048576 B2:XFD3</xm:sqref>';
    const anchors = anchorRefs(xml, 'sheet', 'd', w.anchor);
    const d = w.sheets.get('d') as Lines;
    insertRows(d, 0, 1);
    insertCols(d, 0, 1);
    expect(resolveRefs(xml, anchors, 'd', w.resolve).text).toBe('<xm:sqref>D4 E:F 5:7 B2:B1048576 C3:XFD4</xm:sqref>');
    // whole columns have no row ids and whole rows no column ids
    expect(anchors[0].refs?.[1]).toMatchObject({ form: 'cols', c1: 'dc3', c2: 'dc4' });
    expect(anchors[0].refs?.[1].r1).toBeUndefined();
    expect(anchors[0].refs?.[2]).toMatchObject({ form: 'rows', r1: 'dr3', r2: 'dr5' });
    expect(anchors[0].refs?.[2].c1).toBeUndefined();
  });

  it('follows a sheet to the name it has now, quoting it as needed; a prefix the file had not stays without one', () => {
    const w = world();
    const xml = "<xm:f>Data!A1:B2</xm:f><xm:sqref>C1</xm:sqref><xm:f>'My Sheet'!$A$1</xm:f>";
    const anchors = anchorRefs(xml, 'sheet', 'd', w.anchor);
    (w.sheets.get('d') as Lines).name = 'Sales 2026';
    (w.sheets.get('s') as Lines).name = 'Plain_1';
    expect(resolveRefs(xml, anchors, 'd', w.resolve).text).toBe("<xm:f>'Sales 2026'!A1:B2</xm:f><xm:sqref>C1</xm:sqref><xm:f>Plain_1!$A$1</xm:f>");
    (w.sheets.get('d') as Lines).name = 'A1';
    (w.sheets.get('s') as Lines).name = "It's";
    expect(resolveRefs(xml, anchors, 'd', w.resolve).text).toBe("<xm:f>'A1'!A1:B2</xm:f><xm:sqref>C1</xm:sqref><xm:f>'It''s'!$A$1</xm:f>");
    (w.sheets.get('d') as Lines).name = 'R&D';
    expect(resolveRefs(xml, anchors, 'd', w.resolve).text).toContain("<xm:f>'R&amp;D'!A1:B2</xm:f>");
  });

  it('a range on another sheet follows that sheet’s rows, and is told when that sheet is deleted', () => {
    const w = world();
    const xml = '<xm:f>Data!B2:B3</xm:f><xm:f>\'My Sheet\'!B2:B3</xm:f>';
    const anchors = anchorRefs(xml, 'sheet', 'o', w.anchor);
    expect(anchors[1].refs?.[0].sheet).toBe('s');
    insertRows(w.sheets.get('s') as Lines, 0, 1);
    expect(resolveRefs(xml, anchors, 'o', w.resolve).text).toBe('<xm:f>Data!B2:B3</xm:f><xm:f>\'My Sheet\'!B3:B4</xm:f>');
    w.sheets.delete('s');
    const done = resolveRefs(xml, anchors, 'o', w.resolve);
    expect(done.text).toBe(xml);
    expect(done.notes).toEqual([{ range: "'My Sheet'!B2:B3", reason: 'sheet' }]);
  });

  it('keeps a range where the file had it, and tells it, when a corner row or column was deleted, and when the corners crossed', () => {
    const w = world();
    const xml = '<xm:sqref>B2:E5 G1</xm:sqref>';
    const anchors = anchorRefs(xml, 'sheet', 'd', w.anchor);
    const d = w.sheets.get('d') as Lines;
    deleteRows(d, 4, 1);
    const done = resolveRefs(xml, anchors, 'd', w.resolve);
    expect(done.text).toBe(xml);
    expect(done.notes).toEqual([{ range: 'B2:E5', reason: 'deleted' }]);
    // one range of a list moves, the other stays (and is told)
    insertRows(d, 0, 1);
    expect(resolveRefs(xml, anchors, 'd', w.resolve)).toEqual({ text: '<xm:sqref>B2:E5 G2</xm:sqref>', notes: [{ range: 'B2:E5', reason: 'deleted' }] });
    // corners that crossed (the end moved above the start)
    const crossed = anchorRefs('<xm:sqref>B2:B5</xm:sqref>', 'sheet', 'd', world().anchor);
    const w2 = world();
    anchorRefs('<xm:sqref>B2:B5</xm:sqref>', 'sheet', 'd', w2.anchor);
    (w2.sheets.get('d') as Lines).rows.set('dr4', 0);
    expect(resolveRefs('<xm:sqref>B2:B5</xm:sqref>', crossed, 'd', w2.resolve).notes).toEqual([{ range: 'B2:B5', reason: 'deleted' }]);
    // columns too
    const w3 = world();
    const a3 = anchorRefs(xml, 'sheet', 'd', w3.anchor);
    deleteCols(w3.sheets.get('d') as Lines, 1, 1);
    expect(resolveRefs(xml, a3, 'd', w3.resolve).notes).toEqual([{ range: 'B2:E5', reason: 'deleted' }]);
  });

  it('keeps a table or pivot table as it was, wholly, when its range would change size, and moves it when it only moves', () => {
    const w = world();
    const xml = '<table ref="A1:C5"><autoFilter ref="A1:C4"/><sortState ref="A2:C4"/></table>';
    const anchors = anchorRefs(xml, 'table', 'd', w.anchor);
    const d = w.sheets.get('d') as Lines;
    insertRows(d, 0, 3);
    expect(resolveRefs(xml, anchors, 'd', w.resolve, { keepSize: true })).toEqual({ text: '<table ref="A4:C8"><autoFilter ref="A4:C7"/><sortState ref="A5:C7"/></table>', notes: [] });
    insertRows(d, 6, 1);
    const kept = resolveRefs(xml, anchors, 'd', w.resolve, { keepSize: true });
    expect(kept.text).toBe(xml);
    expect(kept.notes.map((n) => n.reason)).toEqual(['size', 'size', 'size']);
    // (without the rule the range simply grows)
    expect(resolveRefs(xml, anchors, 'd', w.resolve).text).toContain('ref="A4:C9"');
    // a column inserted in the width
    const w2 = world();
    const a2 = anchorRefs(xml, 'table', 'd', w2.anchor);
    insertCols(w2.sheets.get('d') as Lines, 1, 1);
    expect(resolveRefs(xml, a2, 'd', w2.resolve, { keepSize: true }).notes.map((n) => n.reason)).toContain('size');
  });

  it('follows the sheet and the range of a pivot cache source, and a source on a sheet that is gone is told', () => {
    const w = world();
    const xml = '<cacheSource type="worksheet"><worksheetSource ref="A1:D6" sheet="Data"/></cacheSource>';
    const anchors = anchorRefs(xml, 'pivotCache', '', w.anchor);
    expect(anchors).toHaveLength(2);
    expect(anchors[1].sheet).toBe('d');
    expect(anchors[0].refs?.[0]).toMatchObject({ sheet: 'd', text: 'A1:D6' });
    expect(anchors[0].refs?.[0].pre).toBeUndefined();
    insertRows(w.sheets.get('d') as Lines, 0, 2);
    (w.sheets.get('d') as Lines).name = 'Sales';
    expect(resolveRefs(xml, anchors, '', w.resolve).text).toBe('<cacheSource type="worksheet"><worksheetSource ref="A3:D8" sheet="Sales"/></cacheSource>');
    w.sheets.delete('d');
    const gone = resolveRefs(xml, anchors, '', w.resolve);
    expect(gone.text).toBe(xml);
    expect(gone.notes).toEqual([{ range: 'A1:D6', reason: 'sheet' }, { range: 'Data', reason: 'sheet' }]);
    // a source that names a sheet the file does not have is kept as written and told
    const unknown = anchorRefs('<worksheetSource ref="A1:B2" sheet="Nope"/>', 'pivotCache', '', world().anchor);
    expect(unknown.map((a) => a.fixed)).toEqual(['A1:B2', 'Nope']);
    // a source that is a name or a table (no ref) has nothing to anchor
    expect(anchorRefs('<worksheetSource name="Tbl"/>', 'pivotCache', '', world().anchor)).toEqual([]);
  });

  it('keeps what is not one plain range as written and tells it: a name, a formula, a union, a 3-D or structured reference, a range on an unknown sheet, an over-long token', () => {
    const w = world();
    const xml = '<xm:f>Total</xm:f><xm:f>Data!A1+B2</xm:f><xm:f>(Data!A1,Data!B2)</xm:f><xm:f>Data[Col]</xm:f><xm:f>Nope!A1</xm:f><xm:sqref>A1 Total</xm:sqref><xm:f> A1</xm:f>' + `<xm:sqref>${'A1 '.repeat(1)}${'Z'.repeat(2000)}</xm:sqref>`;
    const anchors = anchorRefs(xml, 'sheet', 'd', w.anchor);
    expect(anchors.map((a) => a.fixed !== undefined)).toEqual([true, true, true, true, true, true, true, true]);
    const done = resolveRefs(xml, anchors, 'd', w.resolve);
    expect(done.text).toBe(xml);
    expect(done.notes.map((n) => n.reason)).toEqual(Array(8).fill('notPlain'));
    expect(done.notes[0].range).toBe('Total');
  });

  it('says nothing about constants and empty text in an f element, and about a list that is empty', () => {
    const w = world();
    const xml = '<xm:f>0</xm:f><xm:f>33</xm:f><xm:f>-1.5e3</xm:f><xm:f>.5</xm:f><xm:f>"text"</xm:f><xm:f> </xm:f><xm:sqref>   </xm:sqref>';
    const anchors = anchorRefs(xml, 'sheet', 'd', w.anchor);
    expect(anchors).toHaveLength(1);
    expect(anchors[0].fixed).toBe('   ');
  });

  it('keeps a range with no sheet of its own as written when the text is of no sheet (a chart, a pivot cache), and writes an anchor with nothing in it as it was', () => {
    const w = world();
    const anchors = anchorRefs('<c:f>$A$1:$A$3</c:f>', 'chart', '', w.anchor);
    expect(anchors.map((a) => a.fixed)).toEqual(['$A$1:$A$3']);
    expect(resolveRefs('<a>x</a>', [{ start: 3, end: 4 }], '', w.resolve)).toEqual({ text: '<a>x</a>', notes: [] });
  });

  it('makes at most the number of anchors it is allowed', () => {
    const xml = Array.from({ length: 10 }, (_, i) => `<xm:sqref>A${i + 1}</xm:sqref>`).join('');
    expect(anchorRefs(xml, 'sheet', 'd', world().anchor, 4)).toHaveLength(4);
    expect(anchorRefs('<a', 'sheet', 'd', world().anchor)).toEqual([]);
  });

  it('skips an anchor whose places are not in the text, overlap or run backwards (a peer’s value), and writes nothing else', () => {
    const w = world();
    const xml = '<xm:sqref>B2</xm:sqref>';
    const good = anchorRefs(xml, 'sheet', 'd', w.anchor)[0];
    insertRows(w.sheets.get('d') as Lines, 0, 1);
    const bad: OpaqueAnchorData[] = [
      { ...good, start: 3.5 },
      { ...good, start: 5, end: 3 },
      { ...good, start: 5, end: 99 },
      good,
      { ...good, start: 11, end: 13 },
    ];
    expect(resolveRefs(xml, bad, 'd', w.resolve).text).toBe('<xm:sqref>B3</xm:sqref>');
  });

  it('goes with its cell: a sparkline whose cell is wiped is left out whole, with the group and the extension when it was the last; an unwiped or partly wiped one stays', () => {
    const one = (cell: string, data = 'Data!B2:E2'): string => `<x14:sparkline><xm:f>${data}</xm:f><xm:sqref>${cell}</xm:sqref></x14:sparkline>`;
    const wrap = (inner: string): string => `<extLst><ext uri="u"><x14:sparklineGroups><x14:sparklineGroup type="column"><x14:colorSeries rgb="FF000000"/><x14:sparklines>${inner}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`;
    const xml = wrap(one('F2') + one('F3', 'Data!B3:E3'));
    const w = world();
    const anchors = anchorRefs(xml, 'sheet', 'd', w.anchor);
    expect(anchors.filter((a) => a.unit !== undefined)).toHaveLength(2);
    deleteRows(w.sheets.get('d') as Lines, 2, 1); // row 3: the second sparkline's data and cell
    const done = resolveRefs(xml, anchors, 'd', w.resolve);
    expect(done.text).toBe(wrap(one('F2')));
    expect(done.notes).toEqual([{ range: 'F3', reason: 'dropped' }]);
    deleteRows(w.sheets.get('d') as Lines, 1, 1); // row 2: the first
    const none = resolveRefs(xml, anchors, 'd', w.resolve);
    expect(none.text).toBe('');
    expect(none.notes.map((n) => n.reason)).toEqual(['dropped', 'dropped']);
    // a column deleted that was the cell's column
    const wc = world();
    const ac = anchorRefs(wrap(one('F2')), 'sheet', 'd', wc.anchor);
    deleteCols(wc.sheets.get('d') as Lines, 5, 1);
    expect(resolveRefs(wrap(one('F2')), ac, 'd', wc.resolve).text).toBe('');
    // a cell of a range of several rows is not wiped by one row (the range keeps the rest), and an anchor with a unit and no ranges, or one on a deleted sheet, is not dropped
    const wm = world();
    const xm = wrap(one('F2:F4'));
    const am = anchorRefs(xm, 'sheet', 'd', wm.anchor);
    deleteRows(wm.sheets.get('d') as Lines, 1, 1);
    expect(resolveRefs(xm, am, 'd', wm.resolve).notes).toEqual([{ range: 'F2:F4', reason: 'deleted' }, { range: 'Data!B2:E2', reason: 'deleted' }].sort((x, y) => (xm.indexOf(x.range) - xm.indexOf(y.range))));
    expect(resolveRefs('<a>x</a>', [{ start: 3, end: 4, unit: [0, 8] }], 'd', w.resolve)).toEqual({ text: '<a>x</a>', notes: [] });
    const ws = world();
    const as = anchorRefs(wrap(one('F2')), 'sheet', 'd', ws.anchor);
    ws.sheets.delete('d');
    expect(resolveRefs(wrap(one('F2')), as, 'd', ws.resolve).notes.map((n) => n.reason)).toEqual(['sheet', 'sheet']);
    // a unit that is not around its anchor (a peer's value) is ignored
    const bad = anchors.map((a) => ({ ...a, unit: [a.start + 1, a.end] as [number, number] }));
    const wb = world();
    deleteRows(wb.sheets.get('d') as Lines, 1, 2);
    expect(resolveRefs(xml, bad, 'd', wb.resolve).text).toBe(xml);
  });

  it('gives a text with no anchors, or none that changed, back as it was', () => {
    const w = world();
    expect(resolveRefs('<a/>', [], 'd', w.resolve)).toEqual({ text: '<a/>', notes: [] });
    const anchors = anchorRefs('<xm:sqref>B2</xm:sqref>', 'sheet', 'd', w.anchor);
    expect(resolveRefs('<xm:sqref>B2</xm:sqref>', anchors, 'd', w.resolve).text).toBe('<xm:sqref>B2</xm:sqref>');
    // a sheet anchor whose name did not change
    const named = anchorRefs('<dataRef ref="A1" sheet="Data"/>', 'sheet', 'd', w.anchor);
    expect(resolveRefs('<dataRef ref="A1" sheet="Data"/>', named, 'd', w.resolve).text).toBe('<dataRef ref="A1" sheet="Data"/>');
  });
});

describe('sanitizeAnchors', () => {
  const ref = { text: 'B2', form: 'cell', at: [1, 1, 1, 1], r1: 'a', c1: 'b', r2: 'c', c2: 'd', sheet: 's', pre: true, abs: 3 };
  it('rebuilds a good anchor, field by field', () => {
    expect(sanitizeAnchors([{ start: 1, end: 3, refs: [ref] }, { start: 4, end: 5, sheet: 's' }, { start: 6, end: 7, fixed: 'Total' }])).toEqual([
      { start: 1, end: 3, refs: [ref] },
      { start: 4, end: 5, sheet: 's' },
      { start: 6, end: 7, fixed: 'Total' },
    ]);
  });
  it('is undefined for nothing valid, and drops what is not: places out of bounds, refs of a wrong form, ids that poison an object, unbounded counts', () => {
    expect(sanitizeAnchors(undefined)).toBeUndefined();
    expect(sanitizeAnchors({})).toBeUndefined();
    expect(sanitizeAnchors([null, 3, 'x', [], { start: -1, end: 2, sheet: 's' }, { start: 3, end: 2, sheet: 's' }, { start: 1.5, end: 2, sheet: 's' }, { start: 1, end: 9e9, sheet: 's' }, { start: 1, end: 2 }, { start: 1, end: 2, refs: [] }, { start: 1, end: 2, refs: 'x' }, { start: 1, end: 2, fixed: 'x'.repeat(2000) }, { start: 1, end: 2, sheet: '__proto__' }, { start: 1, end: 2, sheet: '' }])).toBeUndefined();
    const bad = [
      null,
      { ...ref, text: '' },
      { ...ref, text: 'x'.repeat(2000) },
      { ...ref, text: 3 },
      { ...ref, form: 'cube' },
      { ...ref, at: [1, 1, 1] },
      { ...ref, at: [-1, 1, 1, 1] },
      { ...ref, at: [1, 1, 2e6, 1] },
      { ...ref, at: [1, 99999, 1, 1] },
      { ...ref, at: [1, 1, 1, 99999] },
    ];
    expect(sanitizeAnchors([{ start: 1, end: 3, refs: bad }])).toBeUndefined();
    const out = sanitizeAnchors([{ start: 1, end: 3, refs: [{ ...ref, sheet: '__proto__', r1: 3, c1: 'constructor', r2: '', c2: 'x'.repeat(100), abs: 99, pre: 'yes', extra: 1 }] }]);
    expect(out).toEqual([{ start: 1, end: 3, refs: [{ text: 'B2', form: 'cell', at: [1, 1, 1, 1] }] }]);
    // (the place of a sparkline: around the anchor and in the text)
    const withUnit = (unit: unknown): unknown => sanitizeAnchors([{ start: 5, end: 8, refs: [ref], unit }]);
    expect(withUnit([1, 20])).toEqual([{ start: 5, end: 8, refs: [ref], unit: [1, 20] }]);
    for (const unit of [[6, 20], [1, 7], [1, 9e9], [1.5, 20], ['a', 20], [1], 'x', [-1, 20]]) expect(withUnit(unit)).toEqual([{ start: 5, end: 8, refs: [ref] }]);
    expect(sanitizeAnchors(Array.from({ length: 20_001 }, (_, i) => ({ start: i, end: i, fixed: 'x' })))).toHaveLength(20_000);
    expect(sanitizeAnchors([{ start: 1, end: 3, refs: Array.from({ length: 5000 }, () => ref) }])?.[0].refs).toHaveLength(4096);
  });
});

describe('moveRowIds', () => {
  const ref = (over: object = {}) => ({ text: 'B2:B6', form: 'range' as const, at: [1, 1, 5, 1] as [number, number, number, number], r1: 'a', c1: 'x', r2: 'b', c2: 'x', ...over });
  const anchors = (...refs: ReturnType<typeof ref>[]): OpaqueAnchorData[] => [{ start: 0, end: 5, refs }, { start: 6, end: 8, fixed: 'Total' }];
  it('puts the id now at a place where the id of a corner was, for the ranges on that sheet only, and gives the same list back when nothing moved', () => {
    const list = anchors(ref(), ref({ sheet: 'other' }), ref({ r1: undefined, form: 'cols' }));
    const moved = moveRowIds(list, 'd', 'd', new Map([['a', 'z'], ['b', 'y']]));
    expect(moved[0].refs?.map((r) => [r.r1, r.r2])).toEqual([['z', 'y'], ['a', 'b'], [undefined, 'y']]);
    // (the others are the same objects, and the text the same)
    expect(moved[1]).toBe(list[1]);
    expect(moved[0].refs?.[1]).toBe(list[0].refs?.[1]);
    // a range with an open end (whole columns end where the sheet does) has one corner to move
    expect(moveRowIds(anchors(ref({ r2: undefined })), 'd', 'd', new Map([['a', 'z']]))[0].refs?.[0]).toMatchObject({ r1: 'z' });
    expect(moveRowIds(anchors(ref({ r2: undefined })), 'd', 'd', new Map([['b', 'z']]))[0].refs?.[0].r2).toBeUndefined();
    // only one corner moved
    expect(moveRowIds(anchors(ref()), 'd', 'd', new Map([['b', 'y']]))[0].refs?.[0]).toMatchObject({ r1: 'a', r2: 'y' });
    expect(moveRowIds(anchors(ref()), 'd', 'd', new Map([['a', 'z']]))[0].refs?.[0]).toMatchObject({ r1: 'z', r2: 'b' });
    // nothing moved: the same list; another sheet: the same list
    expect(moveRowIds(list, 'd', 'd', new Map([['q', 'r']]))).toBe(list);
    expect(moveRowIds(list, 'd', 'elsewhere', new Map([['a', 'z']]))).toBe(list);
    // a range that names the sheet with a prefix of its own is on that sheet whatever the text is of
    expect(moveRowIds(anchors(ref({ sheet: 'o' })), 'd', 'o', new Map([['a', 'z']]))[0].refs?.[0].r1).toBe('z');
  });
});

describe('shrinkRangeCorners (a delete of rows or columns: the corners of a range that stay)', () => {
  const ref = (over: Partial<OpaqueRefData>): OpaqueRefData => ({ text: 'x', form: 'range', r1: 'r2', c1: 'c2', r2: 'r5', c2: 'c5', at: [1, 1, 4, 4], ...over });
  const anchor = (...refs: OpaqueRefData[]): OpaqueAnchorData => ({ start: 0, end: 1, refs });
  const lines = (over: Partial<DeletedLines>): DeletedLines => ({ axis: 'row', target: 'S', gone: new Set(['r2']), after: 'r3', before: 'r1', ...over });
  const first = (out: readonly OpaqueAnchorData[]): OpaqueRefData => (out[0].refs as OpaqueRefData[])[0];

  it('a deleted top corner becomes the line that takes its place, a deleted bottom corner the line before the deleted ones; the other axis is not touched', () => {
    expect(first(shrinkRangeCorners([anchor(ref({}))], 'S', lines({})))).toMatchObject({ r1: 'r3', r2: 'r5', c1: 'c2', c2: 'c5' });
    expect(first(shrinkRangeCorners([anchor(ref({}))], 'S', lines({ gone: new Set(['r5']) })))).toMatchObject({ r1: 'r2', r2: 'r1' });
    expect(first(shrinkRangeCorners([anchor(ref({}))], 'S', lines({ axis: 'col', gone: new Set(['c2']), after: 'c3' })))).toMatchObject({ c1: 'c3', c2: 'c5', r1: 'r2' });
    expect(first(shrinkRangeCorners([anchor(ref({}))], 'S', lines({ axis: 'col', gone: new Set(['c5']), before: 'c4' })))).toMatchObject({ c1: 'c2', c2: 'c4' });
  });

  it('leaves a range of which nothing stays, a corner with no line to move onto, ranges of another sheet, a range with no corner deleted, and anchors with no ranges', () => {
    const list = [anchor(ref({})), anchor(ref({ sheet: 'T' })), { start: 2, end: 3, sheet: 'S' }];
    expect(shrinkRangeCorners(list, 'S', lines({ gone: new Set(['r3']) }))).toBe(list);
    expect(shrinkRangeCorners(list, 'S', lines({ gone: new Set(['r2', 'r5']) }))).toBe(list);
    expect(shrinkRangeCorners(list, 'S', lines({ after: undefined }))).toBe(list);
    expect(shrinkRangeCorners(list, 'S', lines({ gone: new Set(['r5']), before: undefined }))).toBe(list);
    // an open side (whole columns, an end at the last row) has no corner to move, the other side does
    expect(first(shrinkRangeCorners([anchor(ref({ r2: undefined }))], 'S', lines({})))).toMatchObject({ r1: 'r3' });
    expect(first(shrinkRangeCorners([anchor(ref({ r1: undefined }))], 'S', lines({ gone: new Set(['r5']) })))).toMatchObject({ r2: 'r1' });
    expect(shrinkRangeCorners([anchor(ref({ r1: undefined }))], 'S', lines({ gone: new Set(['r5']), before: undefined }))).toEqual([anchor(ref({ r1: undefined }))]);
    // the whole range deleted with an open end
    expect(shrinkRangeCorners([anchor(ref({ r2: undefined }))], 'S', lines({ after: undefined }))).toEqual([anchor(ref({ r2: undefined }))]);
  });

  it('a range of the text with a sheet prefix is the sheet it names, and ranges without one are the sheet the text is of; one anchor with several ranges changes only the ones that need it', () => {
    const out = shrinkRangeCorners([anchor(ref({ sheet: 'S' }), ref({ sheet: 'T' }), ref({ r1: 'r9' }))], 'U', lines({}));
    expect((out[0].refs as OpaqueRefData[]).map((r) => r.r1)).toEqual(['r3', 'r2', 'r9']);
    expect(shrinkRangeCorners([anchor(ref({}))], 'U', lines({}))).toEqual([anchor(ref({}))]);
  });
});
