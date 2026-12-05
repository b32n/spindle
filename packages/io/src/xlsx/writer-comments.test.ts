import { execFileSync } from 'node:child_process';
import path from 'node:path';
import JSZip from 'jszip';
import { exportXlsx as exportRaw } from './writer';
import { validateXlsxPackage } from './validate-package';
import { importXlsx } from './reader';
import { addComments, commentsOf, commentsXml, MAX_NOTES, MAX_THREADED, noteWarnings, PersonTable, personsXml, ShapeBlocks, threadedXml, vmlXml, type NoteReport } from './write-comments';
import { MAX_COMMENT_CHARS, UNKNOWN_AUTHOR } from './read/comments';
import { NOT_XML } from './xml';
import { guid, isGuid } from './write/guid';
import { PackageBuilder, TYPE } from './write/package';
import { emptySheetReport, writeSheet, type WorksheetChild } from './write/sheet';
import { SharedStrings } from './write/strings';
import { StyleTable } from './write/styles';
import type { SpreadsheetCommentThread, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';

// Notes and threaded comments the writer puts in the file (S9, S14): comments part, VML drawing, threaded comments and persons parts,
// relationships, content types and `<legacyDrawing>`.

const thread = (row: number, col: number, ...comments: Array<[string, string]>): SpreadsheetCommentThread => ({
  row,
  col,
  kind: comments.length > 1 ? 'threaded' : 'note',
  comments: comments.map(([author, text]) => ({ author, text })),
});
const sheetOf = (name: string, threads?: unknown, extra: Partial<SpreadsheetSheet> = {}): SpreadsheetSheet => ({ name, cells: new Map([['0:0', { value: name }]]), threads: threads as SpreadsheetCommentThread[], ...extra });
/** Every package these tests write is checked structurally (validate-package.ts) as well as read back. */
const exportXlsx = async (options: Parameters<typeof exportRaw>[0]): Promise<Uint8Array> => {
  const bytes = await exportRaw(options);
  expect(await validateXlsxPackage(bytes)).toEqual([]);
  return bytes;
};
const files = async (bytes: Uint8Array): Promise<JSZip> => JSZip.loadAsync(bytes);
const text = async (zip: JSZip, name: string): Promise<string> => (zip.file(name) as JSZip.JSZipObject).async('string');
/** `commentsOf` for sheet 1 with its own table of persons. */
const found = (threads: unknown) => {
  const people = new PersonTable();
  return { ...commentsOf(threads as SpreadsheetCommentThread[], 1, (author, id) => people.idOf(author, id)), people };
};
const emptyReport = (): NoteReport => ({ written: 0, flattened: 0, invalid: 0, overLimit: 0 });
const ANN = '{0A1B2C3D-1111-4222-8333-444455556666}';
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}$/;
/** The attributes of every `threadedComment` element of a part, in order. */
const threadedOf = (xml: string): Array<Record<string, string>> =>
  [...xml.matchAll(/<threadedComment ([^>]*)>/g)].map((m) => Object.fromEntries([...m[1].matchAll(/(\w+)="([^"]*)"/g)].map((a) => [a[1], a[2]])));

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
    expect(rels).toContain('Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"');
    expect(rels).toContain('Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"');
    const sheetXml = await text(zip, 'xl/worksheets/sheet1.xml');
    expect(sheetXml).toContain('<legacyDrawing r:id="rId2"/></worksheet>');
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

  it('puts the legacyDrawing before tableParts and extLst, after pageMargins, and declares r once', () => {
    const children: Partial<Record<WorksheetChild, string>> = { tableParts: '<tableParts count="0"/>', extLst: '<extLst/>', legacyDrawing: '<legacyDrawing r:id="rId2"/>' };
    const written = writeSheet(sheetOf('A'), { sheetName: 'A', styles: new StyleTable(), strings: new SharedStrings(), report: emptySheetReport(), selected: true, children, usesRelationships: true });
    const xml = new TextDecoder().decode(written.bytes);
    expect(xml).toMatch(/<pageMargins [^>]*\/><legacyDrawing r:id="rId2"\/><tableParts count="0"\/><extLst\/><\/worksheet>$/);
    expect(xml.match(/xmlns:r=/g)).toHaveLength(1);
  });

  it('adds the notes after the relationships a sheet has (its links), and declares the vml content type once for any number of sheets', async () => {
    const link = new Map([['0:0', { value: 'link', hyperlink: 'https://example.com/' }]]);
    const bytes = await exportXlsx({ sheets: [sheetOf('A', [thread(1, 1, ['a', 'n'])], { cells: link }), sheetOf('B', [thread(0, 0, ['b', 'm'])])] });
    const zip = await files(bytes);
    const rels = await text(zip, 'xl/worksheets/_rels/sheet1.xml.rels');
    expect([...rels.matchAll(/Id="(rId\d+)"[^>]*Target="([^"]*)"/g)].map((m) => [m[1], m[2]])).toEqual([['rId1', 'https://example.com/'], ['rId2', '../comments1.xml'], ['rId3', '../drawings/vmlDrawing1.vml']]);
    expect(await text(zip, 'xl/worksheets/sheet1.xml')).toContain('<legacyDrawing r:id="rId3"/>');
    expect((await text(zip, '[Content_Types].xml')).match(/Extension="vml"/g)).toHaveLength(1);
    expect((await importXlsx(bytes)).sheets[0].threads).toHaveLength(1);
  });

  it('keeps a sheet with a hyperlink and notes together', async () => {
    const bytes = await exportXlsx({ sheets: [{ name: 'A', cells: new Map([['0:0', { value: 'link', hyperlink: 'https://example.com/' }]]), threads: [thread(1, 1, ['a', 'n'])] }] });
    const rels = await text(await files(bytes), 'xl/worksheets/_rels/sheet1.xml.rels');
    expect(rels).toContain('https://example.com/');
    expect(rels).toContain('vmlDrawing1.vml');
    expect((await importXlsx(bytes)).sheets[0].threads).toHaveLength(1);
  });

  it('joins two threads on one cell into one note, every comment naming its author, and counts both threads as flattened', () => {
    const { notes, threaded, flattened } = found([thread(1, 1, ['A', 'one']), thread(1, 1, ['B', 'two']), thread(2, 2, ['C', 'alone'])]);
    expect(threaded).toEqual([]);
    expect(notes).toEqual([
      { row: 1, col: 1, author: 'A', text: 'A:\none\n\nB:\ntwo' },
      { row: 2, col: 2, author: 'C', text: 'alone' },
    ]);
    expect(flattened).toBe(2);
    // threads that would be threaded comments are joined all the same (a cell has one note or one thread), each counted
    const both = found([thread(1, 1, ['A', 'q'], ['B', 'a']), { ...thread(1, 1, ['C', 'x']), resolved: true }, thread(1, 1, ['', 'y'])]);
    expect(both.flattened).toBe(3);
    expect(both.threaded).toEqual([]);
    expect(both.notes).toHaveLength(1);
    expect(both.notes[0].text).toBe(`A:\nq\n\nB:\na\n\nC:\nx\n\n${UNKNOWN_AUTHOR}:\ny`);
    expect(both.people.size).toBe(0);
  });

  it('writes the joined threads of one cell as one note, reports them, and the reader gets one note back', async () => {
    const warnings: string[] = [];
    const bytes = await exportXlsx({ sheets: [sheetOf('A', [thread(1, 1, ['Ann', 'one']), { ...thread(1, 1, ['Bob', 'two']), resolved: true }])], onWarning: (m) => warnings.push(m) });
    const zip = await files(bytes);
    expect(zip.file('xl/threadedComments/threadedComment1.xml')).toBeNull();
    expect(zip.file('xl/persons/person.xml')).toBeNull();
    expect(warnings).toEqual([
      "2 comment thread(s) were saved as notes: the threads of one cell are one note (a cell has one note or one thread in the file), the replies are in the note's text, each with its author, and the dates and the resolved state are not written.",
    ]);
    expect((await importXlsx(bytes)).sheets[0].threads).toEqual([{ row: 1, col: 1, kind: 'note', comments: [{ author: 'Ann', text: 'Ann:\none\n\nBob:\ntwo' }] }]);
  });

  it('leaves out what cannot be written, checking every value again, and never reads a prototype', () => {
    const hostile: unknown[] = [
      null,
      5,
      { row: -1, col: 0, comments: [{ author: 'a', text: 't' }] },
      { row: 0, col: 16384, comments: [{ author: 'a', text: 't' }] },
      { row: 1.5, col: 0, comments: [{ author: 'a', text: 't' }] },
      { row: NaN, col: 0, comments: [{ author: 'a', text: 't' }] },
      { row: 0, col: 0, comments: 'nope' },
      { row: 0, col: 0, comments: [] },
      { row: 0, col: 0, comments: [{ author: 5, text: 't' }, { author: 'a', text: {} }, null] },
      { row: '0', col: 0, comments: [{ author: 'a', text: 't' }] },
      { row: 0, col: 1, comments: [{ author: '__proto__', text: 'a\u0001b\ud800c\r\nd' }] },
      { row: 0, col: 2, comments: [{ author: 'constructor', text: 'x'.repeat(MAX_COMMENT_CHARS + 10) }] },
    ];
    const { notes, threaded, invalid, flattened } = found(hostile);
    expect(invalid).toBe(13);
    expect(flattened).toBe(0);
    expect(threaded).toEqual([]);
    expect(notes).toHaveLength(2);
    expect(notes[0]).toEqual({ row: 0, col: 1, author: '__proto__', text: 'abc\nd' });
    expect(notes[1].author).toBe('constructor');
    expect(notes[1].text).toHaveLength(MAX_COMMENT_CHARS);
    expect(found(undefined)).toMatchObject({ notes: [], threaded: [], flattened: 0, invalid: 0 });
    expect(found('x').notes).toEqual([]);
  });

  it('cuts a text at 32,767 characters without splitting a pair, and an author at 255', () => {
    const { notes } = found([thread(0, 0, ['a'.repeat(300), 'b'.repeat(MAX_COMMENT_CHARS - 1) + '😀'])]);
    expect(notes[0].text).toBe('b'.repeat(MAX_COMMENT_CHARS - 1));
    expect(notes[0].author).toHaveLength(255);
    // (a pair that ends exactly at the limit is kept)
    expect(found([thread(0, 0, ['a', 'b'.repeat(MAX_COMMENT_CHARS - 2) + '😀'])]).notes[0].text).toHaveLength(MAX_COMMENT_CHARS);
  });

  it('numbers shape ids in blocks of 1,023 across the file', () => {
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
  });

  it('anchors a note of the last row and column inside the sheet', () => {
    const vml = vmlXml([{ row: 1_048_575, col: 16_383, author: 'a', text: 't' }, { row: 0, col: 0, author: 'a', text: 't' }], [1]);
    expect(vml).toContain('<x:Anchor>16383, 15, 1048574, 10, 16383, 15, 1048575, 4</x:Anchor>');
    expect(vml).toContain('<x:Anchor>1, 15, 0, 10, 3, 15, 3, 4</x:Anchor>');
  });

  it('writes at most 100,000 notes over the whole file, counts the others and reports them', () => {
    const pkg = new PackageBuilder();
    const many = Array.from({ length: MAX_NOTES + 5 }, (_, i) => thread(i, 0, ['a', 't']));
    const report = emptyReport();
    const blocks = new ShapeBlocks();
    const first = addComments(pkg, pkg.rels('xl/worksheets/sheet1.xml'), 1, found(many), blocks, report.written, report);
    expect(first).toEqual({ legacyDrawing: 'rId2' });
    const second = addComments(pkg, pkg.rels('xl/worksheets/sheet2.xml'), 2, found([thread(0, 0, ['a', 't'])]), blocks, report.written, report);
    expect(second).toBeUndefined();
    expect(report).toEqual({ written: MAX_NOTES, flattened: 0, invalid: 0, overLimit: 6 });
    expect(pkg.has('xl/comments1.xml')).toBe(true);
    expect(pkg.has('xl/comments2.xml')).toBe(false);
    expect(pkg.has('xl/drawings/vmlDrawing2.vml')).toBe(false);
    expect(noteWarnings(report)).toEqual([`6 note(s) were left out of the file (at most ${MAX_NOTES} are written).`]);
  }, 60_000);

  it('takes the threaded comments of a note that is past the limit with it (a thread with no placeholder note is not written)', async () => {
    const pkg = new PackageBuilder();
    const report = emptyReport();
    const three = found([thread(0, 0, ['Ann', 'q'], ['Bob', 'a']), thread(1, 0, ['Ann', 'q2'], ['Bob', 'a2']), thread(2, 0, ['Cy', 'plain'])]);
    expect(three.notes).toHaveLength(3);
    expect(three.threaded).toHaveLength(4);
    addComments(pkg, pkg.rels('xl/worksheets/sheet1.xml'), 1, three, new ShapeBlocks(), MAX_NOTES - 1, report);
    expect(report).toEqual({ written: 1, flattened: 0, invalid: 0, overLimit: 2 });
    const zip = await JSZip.loadAsync(await pkg.toBytes());
    const kept = threadedOf(await text(zip, 'xl/threadedComments/threadedComment1.xml'));
    expect(kept.map((c) => c.ref)).toEqual(['A1', 'A1']);
    expect(await text(zip, 'xl/comments1.xml')).toContain(`<author>tc=${kept[0].id}</author>`);
    // no room at all: nothing is written, not even the parts
    const none = new PackageBuilder();
    const nothing = emptyReport();
    expect(addComments(none, none.rels('xl/worksheets/sheet1.xml'), 1, three, new ShapeBlocks(), MAX_NOTES, nothing)).toBeUndefined();
    expect(nothing).toEqual({ written: 0, flattened: 0, invalid: 0, overLimit: 3 });
    expect(['xl/comments1.xml', 'xl/drawings/vmlDrawing1.vml', 'xl/threadedComments/threadedComment1.xml'].some((n) => none.has(n))).toBe(false);
  });

  it('counts what a sheet could not hold into the report even when nothing is written', () => {
    const pkg = new PackageBuilder();
    const report = emptyReport();
    expect(addComments(pkg, pkg.rels('xl/worksheets/sheet1.xml'), 1, found([null, { row: 0, col: 0, comments: [] }]), new ShapeBlocks(), 0, report)).toBeUndefined();
    expect(report).toEqual({ written: 0, flattened: 0, invalid: 2, overLimit: 0 });
  });

  it('never names a part twice: the part of a sheet that is already in the package is an error of the writer, not a write over it', () => {
    const pkg = new PackageBuilder();
    pkg.add('xl/comments3.xml', '<mine/>');
    expect(() => addComments(pkg, pkg.rels('xl/worksheets/sheet3.xml'), 3, found([thread(0, 0, ['a', 't'])]), new ShapeBlocks(), 0, emptyReport())).toThrow('the package already has the part xl/comments3.xml');
  });

  it('gives the notes of authors past the limit the unknown author', () => {
    const notes = Array.from({ length: 65_540 }, (_, i) => ({ row: i, col: 0, author: `a${i}`, text: 't' }));
    const xml = commentsXml(notes);
    expect(xml.match(/<author>/g)).toHaveLength(65_535);
    expect(xml).toContain(`<author>${UNKNOWN_AUTHOR}</author>`);
    expect(xml).toContain('authorId="65534"');
    expect(commentsXml([{ row: 0, col: 0, author: UNKNOWN_AUTHOR, text: 't' }])).toContain('authorId="0"');
  });

  it('writes a text with a character XML cannot hold (in the text, the author, or both) without it, and the package is valid', async () => {
    const bad = ['a\u0000b', 'a\u0008', 'a\u000b', 'a\u001f', 'a\ufffe', 'a\ud800b', 'a\udc00'];
    const threads = bad.map((b, i) => thread(i, 0, [`au${b}thor`, `te${b}xt`]));
    const bytes = await exportXlsx({ sheets: [sheetOf('A', threads)] });
    const back = (await importXlsx(bytes)).sheets[0].threads ?? [];
    expect(back).toHaveLength(bad.length);
    for (const t of back) {
      expect(t.comments[0].author).toMatch(/^au[a-z]*thor$|^au.?thor$/);
      expect(NOT_XML.test(t.comments[0].text)).toBe(false);
    }
    const zip = await files(bytes);
    expect(NOT_XML.test(await text(zip, 'xl/comments1.xml'))).toBe(false);
  });

  it('writes nothing for a sheet with no threads, and reports each kind of omission', async () => {
    const bytes = await exportXlsx({ sheets: [sheetOf('A', [])] });
    expect(Object.keys((await files(bytes)).files).some((n) => n.includes('comments') || n.includes('persons'))).toBe(false);
    expect(noteWarnings({ written: 0, flattened: 0, invalid: 2, overLimit: 0 })).toEqual(['2 comment(s) were left out of the file: no cell of the sheet, or no text.']);
    expect(noteWarnings(emptyReport())).toEqual([]);
    expect(noteWarnings({ written: 9, flattened: 1, invalid: 1, overLimit: 1 })).toHaveLength(3);
  });
});

describe('exportXlsx: threaded comments', () => {
  const root = '2024-05-01T10:15:00.000Z';
  const threads = (): SpreadsheetCommentThread[] => [
    {
      row: 1,
      col: 1,
      kind: 'threaded',
      resolved: true,
      comments: [
        { author: 'Ann', authorId: ANN.toLowerCase(), text: 'Question <1> & "2"?\nsecond line', date: root },
        { author: 'Bob', text: 'Answer.', date: '2024-05-01T11:00:00+02:00' },
        { author: '', text: 'Anonymous reply' },
      ],
    },
    { row: 0, col: 0, kind: 'note', comments: [{ author: 'Cy', text: 'plain note' }] },
    { row: 4, col: 2, kind: 'threaded', comments: [{ author: 'Ann', authorId: ANN, text: 'alone, still a thread', date: '2024-06-01T00:00:00Z' }] },
  ];

  it('writes a thread with replies as threaded comments with a placeholder note each, and reads it back whole (authors, dates, replies, resolved, person ids)', async () => {
    const warnings: string[] = [];
    const bytes = await exportXlsx({ sheets: [sheetOf('A', threads())], onWarning: (m) => warnings.push(m) });
    expect(warnings).toEqual([]);
    const zip = await files(bytes);
    const tc = threadedOf(await text(zip, 'xl/threadedComments/threadedComment1.xml'));
    expect(tc.map((c) => c.ref)).toEqual(['B2', 'B2', 'B2', 'C5']);
    const [first, second, third, alone] = tc;
    expect(first.id).toMatch(GUID);
    expect(first.parentId).toBeUndefined();
    expect(first.done).toBe('1');
    expect(first.dT).toBe('2024-05-01T10:15:00.000');
    expect(second.parentId).toBe(first.id);
    expect(third.parentId).toBe(first.id);
    expect([second.done, third.done]).toEqual(['0', '0']);
    expect(second.dT).toBe('2024-05-01T09:00:00.000');
    expect(third.dT).toBeUndefined();
    expect(new Set([first.id, second.id, third.id, alone.id]).size).toBe(4);
    expect(alone.done).toBe('0');
    // the person ids: a GUID the model had is kept (upper-cased as the file has them), the others are made from the name
    expect(first.personId).toBe(ANN);
    expect(alone.personId).toBe(ANN);
    expect(second.personId).toBe(guid('person:Bob'));
    expect(third.personId).toBe(guid('person:'));
    // the placeholder notes (author tc={id}) are in the comments part, with the text Excel gives them
    const comments = await text(zip, 'xl/comments1.xml');
    expect(comments).toContain('<authors><author>Cy</author>');
    expect(comments).toContain(`<author>tc=${first.id}</author>`);
    expect(comments).toContain(`<author>tc=${alone.id}</author>`);
    expect(comments).toContain('[Threaded comment]');
    expect(comments).toContain('Comment:\n    Question &lt;1&gt; &amp; "2"?\nsecond line\nReply:\n    Answer.\nReply:\n    Anonymous reply');
    // the relationships and types
    const rels = await text(zip, 'xl/worksheets/_rels/sheet1.xml.rels');
    expect(rels).toContain('Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"');
    expect(await text(zip, 'xl/_rels/workbook.xml.rels')).toContain('Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"');
    const types = await text(zip, '[Content_Types].xml');
    expect(types).toContain(`<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="${TYPE.threadedComments}"/>`);
    expect(types).toContain(`<Override PartName="/xl/persons/person.xml" ContentType="${TYPE.person}"/>`);

    const back = (await importXlsx(bytes)).sheets[0].threads ?? [];
    expect(back).toEqual([
      { row: 0, col: 0, kind: 'note', comments: [{ author: 'Cy', text: 'plain note' }] },
      {
        row: 1,
        col: 1,
        kind: 'threaded',
        resolved: true,
        comments: [
          { author: 'Ann', authorId: ANN, text: 'Question <1> & "2"?\nsecond line', date: root },
          { author: 'Bob', authorId: guid('person:Bob'), text: 'Answer.', date: '2024-05-01T09:00:00.000Z' },
          { author: UNKNOWN_AUTHOR, authorId: guid('person:'), text: 'Anonymous reply' },
        ],
      },
      { row: 4, col: 2, kind: 'threaded', comments: [{ author: 'Ann', authorId: ANN, text: 'alone, still a thread', date: '2024-06-01T00:00:00.000Z' }] },
    ]);
    // the second generation is the same thread, and the same bytes
    const again = await exportXlsx({ sheets: [{ name: 'A', cells: new Map([['0:0', { value: 'A' }]]), threads: back }] });
    expect((await importXlsx(again)).sheets[0].threads).toEqual(back);
    const generation3 = await exportXlsx({ sheets: [{ name: 'A', cells: new Map([['0:0', { value: 'A' }]]), threads: (await importXlsx(again)).sheets[0].threads }] });
    expect(Buffer.from(generation3).equals(Buffer.from(again))).toBe(true);
  });

  it('writes a resolved thread of one comment, and one the editor says is threaded, as threaded comments; a plain note stays a note', () => {
    const resolved = found([{ row: 0, col: 0, kind: 'note', resolved: true, comments: [{ author: 'A', text: 't' }] }]);
    expect(resolved.threaded).toHaveLength(1);
    expect(resolved.threaded[0]).toMatchObject({ id: expect.stringMatching(GUID), done: true, text: 't' });
    expect(found([{ row: 0, col: 0, kind: 'threaded', comments: [{ author: 'A', text: 't' }] }]).threaded).toHaveLength(1);
    const plain = found([thread(0, 0, ['A', 't'])]);
    expect(plain.threaded).toEqual([]);
    expect(plain.notes[0].author).toBe('A');
    // the note of a threaded comment is its placeholder, whose author names the root comment
    expect(resolved.notes[0].author).toBe(`tc=${resolved.threaded[0].id}`);
  });

  it('makes the ids from what they name: the same for the same workbook, different for another cell or sheet, and in the GUID form the reader wants', () => {
    const t = (row: number) => thread(row, 0, ['A', 'q'], ['B', 'a']);
    const ids = (sheetNumber: number, row: number): string[] => commentsOf([t(row)], sheetNumber, () => guid('p')).threaded.map((c) => c.id);
    expect(ids(1, 0)).toEqual(ids(1, 0));
    expect(ids(1, 0)).toHaveLength(2);
    expect(new Set([...ids(1, 0), ...ids(1, 1), ...ids(2, 0)]).size).toBe(6);
    for (const id of [...ids(1, 0), ...ids(2, 5)]) expect(id).toMatch(GUID);
    expect(guid('x')).toBe(guid('x'));
    expect(guid('x')).not.toBe(guid('y'));
    expect(isGuid(guid('x'))).toBe(true);
    expect(isGuid('{not a guid}')).toBe(false);
    expect(isGuid(5)).toBe(false);
  });

  it('keeps the person id only when it is a GUID, and the same name is one person', () => {
    const people = new PersonTable();
    expect(people.idOf('Ann', ANN.toLowerCase())).toBe(ANN);
    expect(people.idOf('Ann', 'not-a-guid')).toBe(guid('person:Ann'));
    expect(people.idOf('Ann', undefined)).toBe(guid('person:Ann'));
    expect(people.idOf('Ann', ANN)).toBe(ANN);
    expect(people.idOf('', undefined)).toBe(guid('person:'));
    expect(people.size).toBe(3);
    expect(people.list()).toEqual([
      { id: ANN, name: 'Ann' },
      { id: guid('person:Ann'), name: 'Ann' },
      { id: guid('person:'), name: UNKNOWN_AUTHOR },
    ]);
  });

  it('writes the persons part once for the workbook: each person once, in the order first met, however many sheets and comments name them', async () => {
    const mk = (a: string, b: string) => thread(0, 0, [a, 'q'], [b, 'a']);
    const bytes = await exportXlsx({ sheets: [sheetOf('A', [mk('Ann', 'Bob')]), sheetOf('B', [mk('Bob', 'Ann'), { ...mk('Cy <&>"', ''), row: 3 }])] });
    const zip = await files(bytes);
    const persons = await text(zip, 'xl/persons/person.xml');
    expect(persons).toBe(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        `<person displayName="Ann" id="${guid('person:Ann')}" userId="Ann" providerId="None"/>` +
        `<person displayName="Bob" id="${guid('person:Bob')}" userId="Bob" providerId="None"/>` +
        `<person displayName="Cy &lt;&amp;&gt;&quot;" id="${guid('person:Cy <&>"')}" userId="Cy &lt;&amp;&gt;&quot;" providerId="None"/>` +
        `<person displayName="${UNKNOWN_AUTHOR}" id="${guid('person:')}" userId="${UNKNOWN_AUTHOR}" providerId="None"/>` +
        '</personList>'
    );
    expect(personsXml([])).toContain('<personList');
    // each sheet has its own threaded comments part and its own ids
    const one = threadedOf(await text(zip, 'xl/threadedComments/threadedComment1.xml'));
    const two = threadedOf(await text(zip, 'xl/threadedComments/threadedComment2.xml'));
    expect(one).toHaveLength(2);
    expect(two).toHaveLength(4);
    expect(one[0].id).not.toBe(two[0].id);
    expect(one[0].personId).toBe(two[1].personId);
    const back = await importXlsx(bytes);
    expect(back.sheets[1].threads?.[1].comments.map((c) => c.author)).toEqual(['Cy <&>"', UNKNOWN_AUTHOR]);
  });

  it('writes the XML of the threaded comments with the namespaces and attributes Excel has', () => {
    const people = new PersonTable();
    const { threaded } = commentsOf([{ row: 2, col: 27, kind: 'threaded', resolved: true, comments: [{ author: 'A', text: 'x < y', date: root }, { author: 'B', text: 'r' }] }], 4, (a, i) => people.idOf(a, i));
    const [r, reply] = threaded;
    expect(threadedXml(threaded)).toBe(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        `<threadedComment ref="AB3" dT="2024-05-01T10:15:00.000" personId="${r.personId}" id="${r.id}" done="1"><text>x &lt; y</text></threadedComment>` +
        `<threadedComment ref="AB3" personId="${reply.personId}" id="${reply.id}" parentId="${r.id}" done="0"><text>r</text></threadedComment>` +
        '</ThreadedComments>'
    );
  });

  it('counts the threads past MAX_THREADED as flattened notes (each placeholder has an author of its own), and the rest stay threaded', () => {
    const many = Array.from({ length: MAX_THREADED + 2 }, (_, i) => thread(i, 0, ['A', `q${i}`], ['B', `a${i}`]));
    const out = found(many);
    expect(out.flattened).toBe(2);
    expect(out.threaded).toHaveLength(2 * MAX_THREADED);
    expect(out.notes).toHaveLength(MAX_THREADED + 2);
    expect(out.notes[MAX_THREADED].author).toBe('A');
    expect(out.notes[MAX_THREADED].text).toBe(`A:\nq${MAX_THREADED}\n\nB:\na${MAX_THREADED}`);
    expect(out.notes[MAX_THREADED - 1].author).toMatch(/^tc=\{/);
    // a lone comment (a resolved one, past the limit) is the note with its text and nothing else
    const lone = found([...many.slice(0, MAX_THREADED), { row: MAX_THREADED, col: 0, kind: 'note', resolved: true, comments: [{ author: 'Z', text: 'only' }] }]);
    expect(lone.flattened).toBe(1);
    expect(lone.notes[MAX_THREADED].text).toBe('only');
  }, 60_000);

  it('writes hostile values of a thread without throwing: __proto__ authors, values that are not text, rows that are not numbers, text over the limit, characters XML cannot hold', async () => {
    const warnings: string[] = [];
    const hostile: unknown[] = [
      { row: 0, col: 0, kind: 'threaded', comments: [{ author: '__proto__', authorId: 7, text: 'a\u0001b\ud800c\r\nd', date: {} }, { author: 'constructor', authorId: '{nope}', text: 'x'.repeat(MAX_COMMENT_CHARS + 10), date: 'not a date' }] },
      { row: NaN, col: 0, kind: 'threaded', comments: [{ author: 'a', text: 't' }, { author: 'b', text: 'u' }] },
      { row: 1, col: 0, kind: 'threaded', comments: [{ author: 'a', text: 't' }, { author: 5, text: 'u' }, { author: 'b', text: null }, null, { author: 'toString', text: 'ok', date: '2024-13-01T00:00:00Z' }] },
      { row: 2, col: 0, kind: 'threaded', comments: [{ author: 'a\u0000'.repeat(300), text: 'long author', date: `2024-01-01T00:00:00Z${' '.repeat(40)}` }, { author: 'b', text: 'r', date: 20240101 }] },
      { row: 3, col: 0, resolved: true, comments: [{ author: 'a', text: 't' }] },
    ];
    const bytes = await exportXlsx({ sheets: [sheetOf('A', hostile)], onWarning: (m) => warnings.push(m) });
    expect(warnings).toEqual(['4 comment(s) were left out of the file: no cell of the sheet, or no text.']);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    const zip = await files(bytes);
    const tc = threadedOf(await text(zip, 'xl/threadedComments/threadedComment1.xml'));
    expect(tc.map((c) => c.ref)).toEqual(['A1', 'A1', 'A2', 'A2', 'A3', 'A3', 'A4']);
    // a person id that is not a GUID (or not text) is made from the name; no date is written for one that is not a date
    expect(tc[0].personId).toBe(guid('person:__proto__'));
    expect(tc[1].personId).toBe(guid('person:constructor'));
    expect(tc.map((c) => c.dT)).toEqual([undefined, undefined, undefined, undefined, undefined, undefined, undefined]);
    expect(tc[6].done).toBe('1');
    const persons = await text(zip, 'xl/persons/person.xml');
    expect(persons).toContain('displayName="__proto__"');
    expect(persons).toContain('displayName="constructor"');
    const back = (await importXlsx(bytes)).sheets[0].threads ?? [];
    expect(back[0].comments[0].text).toBe('abc\nd');
    expect(back[0].comments[1].text).toHaveLength(MAX_COMMENT_CHARS);
    expect(back[1].comments.map((c) => c.author)).toEqual(['a', 'toString']);
    expect(back[2].comments[0].author).toHaveLength(255);
    expect(back[3]).toMatchObject({ row: 3, kind: 'threaded', resolved: true });
  });

  it('cuts the text of a threaded comment and of its placeholder note at 32,767 characters', async () => {
    const bytes = await exportXlsx({ sheets: [sheetOf('A', [thread(0, 0, ['A', 'x'.repeat(MAX_COMMENT_CHARS + 5)], ['B', 'y'.repeat(MAX_COMMENT_CHARS + 5)])])] });
    const zip = await files(bytes);
    const tcXml = await text(zip, 'xl/threadedComments/threadedComment1.xml');
    expect([...tcXml.matchAll(/<text>([^<]*)<\/text>/g)].map((m) => m[1].length)).toEqual([MAX_COMMENT_CHARS, MAX_COMMENT_CHARS]);
    const note = /<comment [^>]*><text><t[^>]*>([^<]*)<\/t>/.exec(await text(zip, 'xl/comments1.xml'));
    expect(note?.[1]).toHaveLength(MAX_COMMENT_CHARS);
  });
  describe('the date of a comment (dT)', () => {
    const dateWritten = (date: unknown): string | undefined => {
      const { threaded } = commentsOf([{ row: 0, col: 0, kind: 'threaded', comments: [{ author: 'A', text: 't', date }] }] as unknown as SpreadsheetCommentThread[], 1, () => ANN);
      return threaded[0].date;
    };
    it('reads a date and time with no zone as UTC, so the bytes are the same in every zone of the machine', () => {
      // the same call in a child process of each zone (a change of `process.env.TZ` in jest does not reach the real clock); the offset says the zone took
      const script = `import { commentsOf } from ${JSON.stringify(path.join(__dirname, 'write-comments.ts'))};
        const dates = ['2024-01-02T03:04:05', '2024-01-02T03:04', '2024-01-02T03:04:05.678', '2024-01-02'];
        const out = dates.map((date) => commentsOf([{ row: 0, col: 0, kind: 'threaded', comments: [{ author: 'A', text: 't', date }] }], 1, () => 'id').threaded[0].date);
        console.log(JSON.stringify({ offset: new Date(2024, 0, 2, 3).getTimezoneOffset(), out }));`;
      const run = (zone: string): { offset: number; out: string[] } =>
        JSON.parse(execFileSync(process.execPath, [path.join(__dirname, '../../../../node_modules/tsx/dist/cli.mjs'), '-e', script], { env: { ...process.env, TZ: zone }, encoding: 'utf8' }).trim().split('\n').pop() as string);
      const zones = ['America/New_York', 'Asia/Tokyo', 'UTC', 'Pacific/Kiritimati'].map(run);
      expect(zones.map((z) => z.offset)).toEqual([300, -540, 0, -840]);
      for (const z of zones) expect(z.out).toEqual(['2024-01-02T03:04:05.000', '2024-01-02T03:04:00.000', '2024-01-02T03:04:05.678', '2024-01-02T00:00:00.000']);
    }, 60_000);

    it('converts a date and time with a zone or an offset to UTC', () => {
      expect(dateWritten('2024-01-02T03:04:05Z')).toBe('2024-01-02T03:04:05.000');
      expect(dateWritten('2024-01-02T03:04:05+02:00')).toBe('2024-01-02T01:04:05.000');
      expect(dateWritten('2024-01-02T03:04:05.5-05:30')).toBe('2024-01-02T08:34:05.500');
    });

    it('writes none for a text that is not ISO 8601, a date that does not exist, a year outside 1 to 9999, a long text and a value that is not text', () => {
      for (const date of ['Jan 2, 2024 03:04', '2024-01-02 03:04:05', '2024-01-02T03:04:05+0200', '2024-13-01T00:00:00Z', '2024-02-30', '0000-01-01T00:00:00Z', '+275760-09-13T00:00:00.000Z', '', 'not a date', `2024-01-01T00:00:00Z${' '.repeat(40)}`, 20240101, null, {}]) {
        expect(dateWritten(date)).toBeUndefined();
      }
      expect(dateWritten('0001-01-01T00:00:00Z')).toBe('0001-01-01T00:00:00.000');
      expect(dateWritten('9999-12-31T23:59:59Z')).toBe('9999-12-31T23:59:59.000');
    });
  });
});
