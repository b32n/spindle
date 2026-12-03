import JSZip from 'jszip';
import { exportXlsx as exportRaw } from './writer';
import { validateNotesPackage } from './validate-notes';
import { importXlsx } from './reader';
import { addNotes, commentsXml, MAX_NOTES, noteWarnings, notesOf, refusesXml, ShapeBlocks, vmlXml } from './write-comments';
import { MAX_COMMENT_CHARS, UNKNOWN_AUTHOR } from './read/comments';
import type { SpreadsheetCommentThread, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';

// Notes the writer puts in the file (S9): comments part, VML drawing, relationships, content types and `<legacyDrawing>`.

const thread = (row: number, col: number, ...comments: Array<[string, string]>): SpreadsheetCommentThread => ({
  row,
  col,
  kind: comments.length > 1 ? 'threaded' : 'note',
  comments: comments.map(([author, text]) => ({ author, text })),
});
const sheetOf = (name: string, threads?: unknown, extra: Partial<SpreadsheetSheet> = {}): SpreadsheetSheet => ({ name, cells: new Map([['0:0', { value: name }]]), threads: threads as SpreadsheetCommentThread[], ...extra });
/** Every package these tests write is checked structurally (validate-notes.ts) as well as read back. */
const exportXlsx = async (options: Parameters<typeof exportRaw>[0]): Promise<Uint8Array> => {
  const bytes = await exportRaw(options);
  expect(await validateNotesPackage(bytes)).toEqual([]);
  return bytes;
};
const files = async (bytes: Uint8Array): Promise<JSZip> => JSZip.loadAsync(bytes);
const text = async (zip: JSZip, name: string): Promise<string> => (zip.file(name) as JSZip.JSZipObject).async('string');

describe('exportXlsx: notes', () => {
  it('writes the comments, the VML shapes, relationships, content types and legacyDrawing, and the reader gets the notes back', async () => {
    const warnings: string[] = [];
    const bytes = await exportXlsx({
      sheets: [sheetOf('A', [thread(2, 1, ['Ann', 'Check <this> & "that"\nsecond line']), thread(0, 0, ['Bob', 'first'])]), sheetOf('B'), sheetOf('C', [thread(5, 5, ['Cy', 'c'])])],
      onWarning: (m) => warnings.push(m),
    });
    const zip = await files(bytes);
    const comments = await text(zip, 'xl/comments1.xml');
    // sorted by cell, authors listed once
    expect(comments).toContain('<author>Bob</author><author>Ann</author>');
    expect(comments.indexOf('ref="A1"')).toBeLessThan(comments.indexOf('ref="B3"'));
    expect(comments).toContain('Check &lt;this&gt; &amp; "that"\nsecond line');
    expect(zip.file('xl/comments2.xml')).toBeNull();
    expect(zip.file('xl/comments3.xml')).not.toBeNull();
    const vml = await text(zip, 'xl/drawings/vmlDrawing1.vml');
    expect(vml).toContain('<x:Row>2</x:Row><x:Column>1</x:Column>');
    expect(vml).toContain('o:idmap v:ext="edit" data="1"');
    expect(await text(zip, 'xl/drawings/vmlDrawing3.vml')).toContain('data="2"');
    const rels = await text(zip, 'xl/worksheets/_rels/sheet1.xml.rels');
    expect(rels).toContain('Target="../comments1.xml"');
    expect(rels).toContain('Target="../drawings/vmlDrawing1.vml"');
    const sheetXml = await text(zip, 'xl/worksheets/sheet1.xml');
    expect(sheetXml).toContain('<legacyDrawing r:id="rIdNotesVml"/></worksheet>');
    expect(sheetXml).toMatch(/<worksheet [^>]*xmlns:r=/);
    const types = await text(zip, '[Content_Types].xml');
    expect(types).toContain('Extension="vml"');
    expect(types).toContain('/xl/comments3.xml');
    expect(warnings).toEqual([]);
    const back = await importXlsx(bytes);
    expect(back.sheets[0].threads).toEqual([
      { row: 0, col: 0, kind: 'note', comments: [{ author: 'Bob', text: 'first' }] },
      { row: 2, col: 1, kind: 'note', comments: [{ author: 'Ann', text: 'Check <this> & "that"\nsecond line' }] },
    ]);
    expect(back.sheets[1].threads).toBeUndefined();
    expect(back.sheets[2].threads?.[0]).toMatchObject({ row: 5, col: 5 });
  });

  it('puts the legacyDrawing before tableParts and extLst, adds to relationships that exist, and declares r only once', async () => {
    const zip = new JSZip();
    await addNotes(zip.file('[Content_Types].xml', '<Types xmlns="x"><Default Extension="vml" ContentType="v"/></Types>').file('xl/worksheets/sheet1.xml', '<worksheet xmlns:r="r"><sheetData/><tableParts count="0"/><extLst/></worksheet>').file('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships><Relationship Id="rId1"/></Relationships>'), [{ part: 'xl/worksheets/sheet1.xml', sheet: sheetOf('A', [thread(0, 0, ['A', 'x'])]) }]);
    const xml = await text(zip, 'xl/worksheets/sheet1.xml');
    expect(xml).toBe('<worksheet xmlns:r="r"><sheetData/><legacyDrawing r:id="rIdNotesVml"/><tableParts count="0"/><extLst/></worksheet>');
    expect(await text(zip, 'xl/worksheets/_rels/sheet1.xml.rels')).toMatch(/rId1"\/><Relationship Id="rIdNotesComments"/);
    // the vml default was there already
    expect((await text(zip, '[Content_Types].xml')).match(/Extension="vml"/g)).toHaveLength(1);
  });

  it('writes a thread as one note with every comment in its text and reports it, resolved state included', async () => {
    const warnings: string[] = [];
    const resolved: SpreadsheetCommentThread = { ...thread(1, 1, ['Ann', 'Question?']), resolved: true };
    const bytes = await exportXlsx({ sheets: [sheetOf('A', [thread(0, 0, ['Ann', 'Question?'], ['Bob', 'Answer.']), resolved, { ...thread(3, 3, ['', 'anon one'], ['', 'anon two']) }])], onWarning: (m) => warnings.push(m) });
    const back = (await importXlsx(bytes)).sheets[0].threads ?? [];
    expect(back[0]).toEqual({ row: 0, col: 0, kind: 'note', comments: [{ author: 'Ann', text: 'Ann:\nQuestion?\n\nBob:\nAnswer.' }] });
    expect(back[1].comments[0].text).toBe('Question?');
    expect(back[2].comments[0].text).toBe(`${UNKNOWN_AUTHOR}:\nanon one\n\n${UNKNOWN_AUTHOR}:\nanon two`);
    expect(warnings).toEqual(['3 comment thread(s) were saved as notes: replies are in the note\'s text, each with its author, a resolved thread is no longer marked, the dates of the comments are not written, and the threads of one cell are one note (threaded comments are not written yet).']);
    // and the second generation is the same file text (a note is stable)
    const again = await exportXlsx({ sheets: [{ name: 'A', cells: new Map(), threads: back }] });
    expect((await importXlsx(again)).sheets[0].threads).toEqual(back);
  });

  it('joins two threads on one cell into one note, every comment naming its author, and counts both threads as flattened', () => {
    const { notes, flattened } = notesOf([thread(1, 1, ['A', 'one']), thread(1, 1, ['B', 'two']), thread(2, 2, ['C', 'alone'])]);
    expect(notes).toEqual([
      { row: 1, col: 1, author: 'A', text: 'A:\none\n\nB:\ntwo' },
      { row: 2, col: 2, author: 'C', text: 'alone' },
    ]);
    expect(flattened).toBe(2);
    // a thread that was flattened already is counted once, not twice, when it is joined
    const both = notesOf([thread(1, 1, ['A', 'q'], ['B', 'a']), { ...thread(1, 1, ['C', 'x']), resolved: true }, thread(1, 1, ['', 'y'])]);
    expect(both.flattened).toBe(3);
    expect(both.notes[0].text).toBe(`A:\nq\n\nB:\na\n\nC:\nx\n\n${UNKNOWN_AUTHOR}:\ny`);
  });

  it('leaves out what cannot be written, checking every value again, and never reads a prototype', () => {
    const hostile: unknown[] = [
      null,
      5,
      { row: -1, col: 0, comments: [{ author: 'a', text: 't' }] },
      { row: 0, col: 16384, comments: [{ author: 'a', text: 't' }] },
      { row: 1.5, col: 0, comments: [{ author: 'a', text: 't' }] },
      { row: 0, col: 0, comments: 'nope' },
      { row: 0, col: 0, comments: [] },
      { row: 0, col: 0, comments: [{ author: 5, text: 't' }, { author: 'a', text: {} }, null] },
      { row: '0', col: 0, comments: [{ author: 'a', text: 't' }] },
      { row: 0, col: 1, comments: [{ author: '__proto__', text: 'a\u0001b\ud800c\r\nd' }, { author: 'constructor', text: 'x'.repeat(MAX_COMMENT_CHARS + 10) }] },
    ];
    const { notes, invalid, flattened } = notesOf(hostile as SpreadsheetCommentThread[]);
    expect(invalid).toBe(12);
    expect(flattened).toBe(1);
    expect(notes).toHaveLength(1);
    expect(notes[0].author).toBe('__proto__');
    expect(notes[0].text.startsWith('__proto__:\nabc\nd\n\nconstructor:\n')).toBe(true);
    expect(notes[0].text).toHaveLength(MAX_COMMENT_CHARS);
    expect(notesOf(undefined)).toEqual({ notes: [], flattened: 0, invalid: 0 });
    expect(notesOf('x' as never).notes).toEqual([]);
  });

  it('cuts a text at 32,767 characters without splitting a pair, and an author at 255', () => {
    const { notes } = notesOf([thread(0, 0, ['a'.repeat(300), 'b'.repeat(MAX_COMMENT_CHARS - 1) + '😀'])]);
    expect(notes[0].text).toBe('b'.repeat(MAX_COMMENT_CHARS - 1));
    expect(notes[0].author).toHaveLength(255);
  });

  it('numbers shape ids in blocks of 1,023 across the file, and writes at most 100,000 notes with a report', async () => {
    const blocks = new ShapeBlocks();
    expect(blocks.take(0)).toEqual([1]);
    expect(blocks.take(1023)).toEqual([2]);
    expect(blocks.take(1024)).toEqual([3, 4]);
    const notes = Array.from({ length: 1025 }, (_, i) => ({ row: i, col: 0, author: 'a', text: 't' }));
    const vml = vmlXml(notes, [7, 8]);
    expect(vml).toContain('data="7,8"');
    expect(vml).toContain('id="_x0000_s7169"');
    expect(vml).toContain('id="_x0000_s8193"');
    expect(new Set(vml.match(/_x0000_s\d+/g)).size).toBe(1025);
    const zip = new JSZip().file('[Content_Types].xml', '<Types></Types>');
    const many = Array.from({ length: MAX_NOTES + 5 }, (_, i) => thread(i, 0, ['a', 't']));
    zip.file('xl/worksheets/sheet1.xml', '<worksheet/>');
    const report = await addNotes(zip, [{ part: 'xl/worksheets/sheet1.xml', sheet: sheetOf('A', many) }, { part: 'xl/worksheets/sheet2.xml', sheet: sheetOf('B', [thread(0, 0, ['a', 't'])]) }]);
    expect(report).toMatchObject({ written: MAX_NOTES, overLimit: 6 });
    expect(noteWarnings(report)).toEqual([`6 note(s) were left out of the file (at most ${MAX_NOTES} are written).`]);
  }, 60_000);

  it('gives the notes of authors past the limit the unknown author, and a part that is not a sheet is skipped', () => {
    const notes = Array.from({ length: 65_540 }, (_, i) => ({ row: i, col: 0, author: `a${i}`, text: 't' }));
    const xml = commentsXml(notes);
    expect(xml.match(/<author>/g)).toHaveLength(65_535);
    expect(xml).toContain(`<author>${UNKNOWN_AUTHOR}</author>`);
    expect(xml).toContain('authorId="65534"');
    expect(commentsXml([{ row: 0, col: 0, author: UNKNOWN_AUTHOR, text: 't' }])).toContain('authorId="0"');
  });

  it('refuses to write the notes of a sheet whose part has no number, counts them and writes nothing', async () => {
    const zip = new JSZip().file('[Content_Types].xml', '<Types></Types>');
    expect(await addNotes(zip, [{ part: 'xl/worksheets/odd.xml', sheet: sheetOf('A', [thread(0, 0, ['a', 't'])]) }])).toMatchObject({ written: 0, refused: 1 });
    expect(Object.keys(zip.files)).toEqual(['[Content_Types].xml']);
  });

  it('refuses to write over a part that is there (a package names a part once), leaving it, the sheet and its relationships as they were', async () => {
    const zip = new JSZip()
      .file('[Content_Types].xml', '<Types></Types>')
      .file('xl/worksheets/sheet1.xml', '<worksheet><sheetData/></worksheet>')
      .file('xl/comments1.xml', '<mine/>')
      .file('xl/worksheets/sheet2.xml', '<worksheet><sheetData/></worksheet>')
      .file('xl/drawings/vmlDrawing2.vml', '<mine/>');
    const report = await addNotes(zip, [
      { part: 'xl/worksheets/sheet1.xml', sheet: sheetOf('A', [thread(0, 0, ['a', 't'])]) },
      { part: 'xl/worksheets/sheet2.xml', sheet: sheetOf('B', [thread(0, 0, ['a', 't']), thread(1, 0, ['a', 'u'])]) },
    ]);
    expect(report).toMatchObject({ written: 0, refused: 3 });
    expect(noteWarnings(report)).toEqual(['3 note(s) were left out of the file: they could not be written safely.']);
    expect(await text(zip, 'xl/comments1.xml')).toBe('<mine/>');
    expect(await text(zip, 'xl/drawings/vmlDrawing2.vml')).toBe('<mine/>');
    expect(await text(zip, 'xl/worksheets/sheet1.xml')).toBe('<worksheet><sheetData/></worksheet>');
    expect(zip.file('xl/worksheets/_rels/sheet1.xml.rels')).toBeNull();
    expect(await text(zip, '[Content_Types].xml')).toBe('<Types></Types>');
  });

  it('knows a text that holds a character XML cannot hold (the guard behind the stripping)', () => {
    expect(refusesXml('fine', 'also <fine> &amp;\n\t\r')).toBe(false);
    for (const bad of ['a\u0000b', 'a\u0008', 'a\u000b', 'a\u001f', 'a\ufffe', 'a\ud800b', 'a\udc00']) expect(refusesXml('fine', bad)).toBe(true);
  });

  it('writes nothing for a sheet with no threads, and reports each kind of omission', async () => {
    const bytes = await exportXlsx({ sheets: [sheetOf('A', [])] });
    expect(Object.keys((await files(bytes)).files).some((n) => n.includes('comments'))).toBe(false);
    expect(noteWarnings({ written: 0, flattened: 0, invalid: 2, overLimit: 0, refused: 0 })).toEqual(['2 comment(s) were left out of the file: no cell of the sheet, or no text.']);
    expect(noteWarnings({ written: 0, flattened: 0, invalid: 0, overLimit: 0, refused: 0 })).toEqual([]);
    expect(noteWarnings({ written: 0, flattened: 0, invalid: 0, overLimit: 0, refused: 3 })).toEqual(['3 note(s) were left out of the file: they could not be written safely.']);
  });

  it('keeps a sheet with a hyperlink (relationships by exceljs) and notes together', async () => {
    const bytes = await exportXlsx({ sheets: [{ name: 'A', cells: new Map([['0:0', { value: 'link', hyperlink: 'https://example.com/' }]]), threads: [thread(1, 1, ['a', 'n'])] }] });
    const rels = await text(await files(bytes), 'xl/worksheets/_rels/sheet1.xml.rels');
    expect(rels).toContain('https://example.com/');
    expect(rels).toContain('rIdNotesVml');
    expect((await importXlsx(bytes)).sheets[0].threads).toHaveLength(1);
  });
});
