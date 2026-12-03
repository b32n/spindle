import { DEFAULT_IMPORT_LIMITS } from '../../common/safe-zip';
import { importXlsx } from '../reader';
import { buildThreads, CommentReader, MAX_COMMENT_CHARS, readDate, readNotes, readPersons, readThreaded, UNKNOWN_AUTHOR, type Note, type PartOutcome, type Threaded } from './comments';
import { XlsxPackage } from './package';
import { readBudget } from './sheet';
import { corpus, MAIN_NS, workbookZip } from './test-support';

const outcome = (): PartOutcome => ({ lost: 0, cut: 0, damaged: false, badRef: 0 });
const budget = (limits = {}) => readBudget({ ...DEFAULT_IMPORT_LIMITS, ...limits });

const notesXml = (authors: string[], comments: string): string =>
  `<comments ${MAIN_NS}><authors>${authors.map((a) => `<author>${a}</author>`).join('')}</authors><commentList>${comments}</commentList></comments>`;
const note = (ref: string, author: number | string, text: string): string => `<comment ref="${ref}" authorId="${author}"><text>${text}</text></comment>`;

describe('readNotes', () => {
  it('reads the text of plain and rich notes, not phonetic runs, with the author by position', () => {
    const o = outcome();
    const xml = notesXml(
      ['Ann', 'Bob'],
      note('B2', 0, '<t xml:space="preserve">Line one\r\nLine two</t>') +
        note('C3', 1, '<r><rPr><b/></rPr><t>Bold </t></r><r><t>plain</t></r><rPh sb="0" eb="1"><t>PHONETIC</t></rPh><phoneticPr fontId="1"/>') +
        note('D4', 1, '<t>a&#1;b_x0041_c</t>')
    );
    expect(readNotes(xml, budget(), o)).toEqual([
      { row: 1, col: 1, author: 'Ann', text: 'Line one\nLine two' },
      { row: 2, col: 2, author: 'Bob', text: 'Bold plain' },
      { row: 3, col: 3, author: 'Bob', text: 'abAc' },
    ]);
    expect(o).toEqual(outcome());
  });

  it('gives an unknown author for an index outside the list, a missing or hostile one', () => {
    const xml = notesXml(['Ann'], note('A1', 5, '<t>x</t>') + note('A2', -1, '<t>y</t>') + note('A3', '99999999999', '<t>z</t>') + '<comment ref="A4"><text><t>w</t></text></comment>');
    expect(readNotes(xml, budget(), outcome()).map((n) => n.author)).toEqual([UNKNOWN_AUTHOR, UNKNOWN_AUTHOR, UNKNOWN_AUTHOR, UNKNOWN_AUTHOR]);
  });

  it('counts comments without a cell, keeps an empty author name, a note without text and ignores authors past the limit of positions', () => {
    const o = outcome();
    const xml = notesXml(['', 'x'.repeat(500)], note('ZZZZ9', 0, '<t>no</t>') + note('', 0, '<t>no</t>') + note('A1', 0, '') + '<comment ref="A2" authorId="1"/>');
    const notes = readNotes(xml, budget(), o);
    expect(notes.map((n) => [n.author.length, n.text])).toEqual([[0, ''], [255, '']]);
    expect(o.badRef).toBe(2);
    expect(readNotes(notesXml(['A'], '<comment authorId="0"><text><t>x</t></text></comment>'), budget(), o)).toEqual([]);
    expect(o.badRef).toBe(3);
  });

  it('does not read __proto__ style names as anything but text', () => {
    const xml = notesXml(['__proto__', 'constructor'], note('A1', 0, '<t>toString</t>') + note('A2', 1, '<t>__proto__</t>'));
    const notes = readNotes(xml, budget(), outcome());
    expect(notes.map((n) => [n.author, n.text])).toEqual([['__proto__', 'toString'], ['constructor', '__proto__']]);
    expect(Object.keys({})).toEqual([]);
  });

  it('cuts a text at 32,767 characters (surrogates whole) and counts it', () => {
    const o = outcome();
    const text = 'a'.repeat(MAX_COMMENT_CHARS - 1) + '😀' + 'b'.repeat(100);
    const notes = readNotes(notesXml(['A'], note('A1', 0, `<t>${text}</t>`)), budget(), o);
    expect(notes[0].text).toBe('a'.repeat(MAX_COMMENT_CHARS - 1));
    expect(o.cut).toBe(1);
    // text longer than the gathering room is flagged too
    const huge = readNotes(notesXml(['A'], note('A1', 0, `<t>${'c'.repeat(MAX_COMMENT_CHARS * 9)}</t>`)), budget(), o);
    expect(huge[0].text).toHaveLength(MAX_COMMENT_CHARS);
    expect(o.cut).toBe(2);
    // once over the room, the pieces that follow are not gathered
    const more = readNotes(notesXml(['A'], note('A1', 0, `<t>${'c'.repeat(MAX_COMMENT_CHARS * 9)}</t><r><t>tail</t></r>`)), budget(), o);
    expect(more[0].text).toHaveLength(MAX_COMMENT_CHARS);
  });

  it('admits comments through the count and character budgets, counting the rest as lost', () => {
    const o = outcome();
    const b = budget({ maxComments: 2 });
    const xml = notesXml(['A'], note('A1', 0, '<t>1</t>') + note('A2', 0, '<t>2</t>') + note('A3', 0, '<t>3</t>') + note('A4', 0, '<t>4</t>'));
    expect(readNotes(xml, b, o)).toHaveLength(2);
    expect(o.lost).toBe(2);
    const o2 = outcome();
    const chars = budget({ maxCommentChars: 5 });
    const kept = readNotes(notesXml(['A'], note('A1', 0, '<t>abcdefgh</t>') + note('A2', 0, '<t>zz</t>')), chars, o2);
    expect(kept.map((n) => n.text)).toEqual(['abcde']);
    expect(o2).toMatchObject({ cut: 1, lost: 1 });
  });

  it('notes damage and keeps what precedes it', () => {
    const o = outcome();
    const xml = notesXml(['A'], note('A1', 0, '<t>ok</t>')).replace('</commentList>', '<comment ref="B1"');
    expect(readNotes(xml, budget(), o)).toHaveLength(1);
    expect(o.damaged).toBe(true);
  });

  it('keeps no more than 65,536 authors', () => {
    const authors = Array.from({ length: 65_540 }, (_, i) => `a${i}`);
    const notes = readNotes(notesXml(authors, note('A1', 65_539, '<t>x</t>') + note('A2', 65_535, '<t>y</t>')), budget(), outcome());
    expect(notes.map((n) => n.author)).toEqual([UNKNOWN_AUTHOR, 'a65535']);
  });
});

const tc = (attrs: string, text = 'x'): string => `<threadedComment ${attrs}><text>${text}</text></threadedComment>`;
const tcXml = (body: string): string => `<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">${body}</ThreadedComments>`;

describe('readThreaded and readDate', () => {
  it('reads the attributes and text of threaded comments, mentions ignored', () => {
    const o = outcome();
    const xml = tcXml(
      `<threadedComment ref="C4" dT="2024-05-01T10:15:00.00" personId="{P1}" id="{T1}" done="1"><text>@Bob see this</text><mentions><mention mentionpersonId="{P2}" mentionId="{M}" startIndex="0" length="4"/></mentions></threadedComment>` +
        tc('ref="C4" dT="bad" personId="{P2}" id="{T2}" parentId="{T1}"', 'Done') +
        tc('ref="nope" id="{T3}"')
    );
    expect(readThreaded(xml, budget(), o)).toEqual([
      { id: '{T1}', row: 3, col: 2, personId: '{P1}', done: true, date: '2024-05-01T10:15:00.000Z', text: '@Bob see this' },
      { id: '{T2}', row: 3, col: 2, personId: '{P2}', done: false, parentId: '{T1}', text: 'Done' },
    ]);
    expect(o.badRef).toBe(1);
    expect(readThreaded(tcXml('<threadedComment id="1"><text>x</text></threadedComment>'), budget(), o)).toEqual([]);
    expect(o.badRef).toBe(2);
  });

  it('defaults a missing id and person to empty, budgets and damage as for notes', () => {
    const o = outcome();
    expect(readThreaded(tcXml(tc('ref="A1"') + tc('ref="A2"') + '<threadedComment ref="A3"'), budget({ maxComments: 1 }), o)).toEqual([{ id: '', row: 0, col: 0, personId: '', done: false, text: 'x' }]);
    expect(o).toMatchObject({ lost: 1, damaged: true });
  });

  it('parses dates with or without a zone and fraction, and refuses anything else', () => {
    expect(readDate('2024-05-01T10:15:00')).toBe('2024-05-01T10:15:00.000Z');
    expect(readDate('2024-05-01T10:15:00.5Z')).toBe('2024-05-01T10:15:00.500Z');
    expect(readDate('2024-05-01T10:15:00.123456789+02:00')).toBe('2024-05-01T08:15:00.123Z');
    expect(readDate('2024-02-29T10:00:00')).toBe('2024-02-29T10:00:00.000Z');
    expect(readDate('2024-12-31T23:59:59-23:59')).toBe('2025-01-01T23:58:59.000Z');
    for (const bad of [undefined, '', 'yesterday', '2024-13-45T10:15:00', '2024-05-01T10:15:00 '.repeat(5), '2024-05-01', '2024-02-30T10:00:00', '2023-02-29T10:00:00Z', '2024-04-31T10:00:00', '2024-05-01T24:00:00', '2024-05-01T10:60:00', '2024-05-01T10:00:60', '2024-05-01T10:00:00+99:99']) expect(readDate(bad)).toBeUndefined();
  });
});

describe('readPersons', () => {
  it('maps ids to names, the first of a repeated id, and never reads a prototype', () => {
    const xml = `<personList xmlns="x"><person displayName="Ann" id="{1}" userId="u" providerId="None"/><person displayName="Other" id="{1}"/><person id="__proto__" displayName="P"/><person displayName="no id"/><person id="{2}"/></personList>`;
    const persons = readPersons(xml);
    expect([...persons]).toEqual([['{1}', 'Ann'], ['__proto__', 'P'], ['{2}', '']]);
    expect(persons.get('toString')).toBeUndefined();
  });

  it('keeps at most 65,536 persons', () => {
    const xml = `<personList>${Array.from({ length: 65_540 }, (_, i) => `<person id="p${i}" displayName="n"/>`).join('')}</personList>`;
    expect(readPersons(xml).size).toBe(65_536);
  });
});

const T = (id: string, parent?: string, extra: Partial<Threaded> = {}): Threaded => ({ id, row: 0, col: 0, personId: 'p', done: false, text: id, ...(parent === undefined ? {} : { parentId: parent }), ...extra });
const N = (author: string, text = 'n'): Note => ({ row: 1, col: 1, author, text });

describe('buildThreads', () => {
  const persons = new Map([['p', 'Pat']]);

  it('puts the notes first, then each thread with its replies in file order, the root deciding place and state', () => {
    const { threads, promoted } = buildThreads([N('Ann')], [T('r', undefined, { row: 4, col: 5, done: true, date: '2024-01-01T00:00:00.000Z' }), T('x', undefined, { row: 9 }), T('a', 'r', { row: 7 }), T('b', 'a')], persons);
    expect(promoted).toBe(0);
    expect(threads.map((t) => [t.kind, t.row, t.col, t.resolved, t.comments.map((c) => c.text)])).toEqual([
      ['note', 1, 1, undefined, ['n']],
      ['threaded', 4, 5, true, ['r', 'a', 'b']],
      ['threaded', 9, 0, undefined, ['x']],
    ]);
    expect(threads[1].comments[0]).toEqual({ author: 'Pat', authorId: 'p', text: 'r', date: '2024-01-01T00:00:00.000Z' });
  });

  it('leaves out the placeholder note of a threaded comment present, in any case, and keeps the note without it', () => {
    const { threads } = buildThreads([N('tc={ABC}'), N('tc={DEF}'), N('Ann')], [T('{abc}')], persons);
    expect(threads.map((t) => t.comments[0].author)).toEqual(['tc={DEF}', 'Ann', 'Pat']);
  });

  it('shows a person the file does not list, or one with no name, as the unknown author, with no id for an empty one', () => {
    const { threads } = buildThreads([], [T('a', undefined, { personId: 'ghost' }), T('b', undefined, { personId: '' }), T('c', undefined, { personId: 'q' })], new Map([['q', '']]));
    expect(threads.map((t) => t.comments[0])).toEqual([
      { author: UNKNOWN_AUTHOR, authorId: 'ghost', text: 'a' },
      { author: UNKNOWN_AUTHOR, text: 'b' },
      { author: UNKNOWN_AUTHOR, authorId: 'q', text: 'c' },
    ]);
  });

  it('treats a missing parent and a self parent as roots of their own and opens a loop at one comment (each counted), without looping', () => {
    const { threads, promoted, looped } = buildThreads([], [T('m', 'ghost'), T('s', 's'), T('a', 'b'), T('b', 'a'), T('c', 'a')], persons);
    expect(promoted).toBe(2);
    expect(looped).toBe(1);
    expect(threads.map((t) => t.comments.map((c) => c.text))).toEqual([['m'], ['s'], ['a', 'b', 'c']]);
  });

  it('resolves a long chain, a repeated id (replies name the first) and hostile ids, in linear time', () => {
    const chain: Threaded[] = [T('0')];
    for (let i = 1; i < 50_000; i++) chain.push(T(String(i), String(i - 1)));
    const { threads } = buildThreads([], [...chain, T('__proto__'), T('toString', '__proto__'), T('0', undefined, { text: 'dup' }), T('z', '0')], persons);
    expect(threads).toHaveLength(3);
    expect(threads[0].comments).toHaveLength(50_001);
    expect(threads[1].comments.map((c) => c.text)).toEqual(['__proto__', 'toString']);
    expect(threads[2].comments.map((c) => c.text)).toEqual(['dup']);
  });
});

async function open(parts: Record<string, string>, sheetRel: Array<[string, string, string]> = []): Promise<XlsxPackage> {
  const rels = sheetRel.map(([id, type, target]) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`).join('');
  return XlsxPackage.open(
    await workbookZip('<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>', [['rId1', 'worksheet', 'worksheets/sheet1.xml']], {
      'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS}><sheetData/></worksheet>`,
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
      ...parts,
    })
  );
}

const ref = (over: { comments?: string; threadedComments?: string[] }) => ({ name: 'S', sheetId: 1, state: 'visible' as const, relId: 'r', kind: 'worksheet', rels: [], commentParts: { threadedComments: [], ...over } });

describe('CommentReader', () => {
  it('reads each part once and warns for a part a second sheet names, the persons only when needed', async () => {
    const pkg = await open({
      'xl/comments1.xml': notesXml(['A'], note('A1', 0, '<t>one</t>')),
      'xl/threadedComments/t1.xml': tcXml(tc('ref="B1" id="{1}" personId="{p}"', 'hi')),
      'xl/persons/person.xml': '<personList><person id="{p}" displayName="Pat"/></personList>',
    });
    const warnings: string[] = [];
    const reader = new CommentReader(pkg, budget({}), 'xl/persons/person.xml', (m) => warnings.push(m));
    const parts = { comments: 'xl/comments1.xml', threadedComments: ['xl/threadedComments/t1.xml'] };
    const first = await reader.read(ref(parts));
    expect(first.map((t) => [t.kind, t.comments[0].author])).toEqual([['note', 'A'], ['threaded', 'Pat']]);
    expect(await reader.read(ref(parts))).toEqual([]);
    reader.close();
    expect(warnings).toHaveLength(2);
    // a part that is not in the package (or no part at all) gives nothing
    expect(await reader.read(ref({ comments: 'xl/none.xml', threadedComments: ['xl/none2.xml'] }))).toEqual([]);
    expect(await reader.read(ref({}))).toEqual([]);
    // no persons part: the authors are unknown
    const lone = new CommentReader(pkg, budget({}), undefined, () => undefined);
    expect((await lone.read(ref({ threadedComments: ['xl/threadedComments/t1.xml'] })))[0].comments[0].author).toBe(UNKNOWN_AUTHOR);
  });

  it('reports what is cut, lost, damaged or anchored nowhere, as warnings and loss items', async () => {
    const long = 'a'.repeat(MAX_COMMENT_CHARS + 5);
    const pkg = await open({
      'xl/comments1.xml': notesXml(['A'], note('A1', 0, `<t>${long}</t>`) + note('A2', 0, '<t>b</t>') + note('??', 0, '<t>c</t>')).replace('</comments>', '<broken'),
      'xl/threadedComments/t1.xml': tcXml(tc('ref="B2" id="3" parentId="9"') + tc('ref="B1" id="1" parentId="2"') + tc('ref="B1" id="2" parentId="1"') + tc('ref="B4" id="4"')),
    });
    const warnings: string[] = [];
    const reader = new CommentReader(pkg, budget({ maxComments: 5 }), undefined, (m) => warnings.push(m));
    await reader.read(ref({ comments: 'xl/comments1.xml', threadedComments: ['xl/threadedComments/t1.xml'] }));
    reader.close();
    expect(warnings.join('\n')).toMatch(/1 comment\(s\) were not imported/);
    expect(warnings.join('\n')).toMatch(/cut at 32767/);
    expect(warnings.join('\n')).toMatch(/name no cell/);
    expect(warnings.join('\n')).toMatch(/1 loop\(s\) of replies/);
    expect(warnings.join('\n')).toMatch(/1 reply\(ies\) name a comment that is not in the file and are shown as comments of their own/);
    expect(warnings.join('\n')).toMatch(/not well-formed/);
    expect(pkg.loss.items().map((i) => i.label).sort()).toEqual(['comment(s) cut at 32,767 characters', 'comment(s) not imported']);
  });
});

describe('importXlsx with comments', () => {
  it('imports the notes and the threaded comment of the comments fixture, the placeholder note left out', async () => {
    const result = await importXlsx(corpus('comments.xlsx'));
    const threads = result.sheets[0].threads ?? [];
    expect(threads.map((t) => [t.kind, t.comments.length])).toEqual([['note', 1], ['note', 1], ['threaded', 2]]);
    expect(result.limitLoss).toEqual([]);
  });

  it('reads the notes other producers write (openpyxl, xlsxwriter, LibreOffice)', async () => {
    for (const file of ['openpyxl-comment.xlsx', 'xlsxwriter-rich.xlsx', 'libreoffice-rich.xlsx']) {
      expect((await importXlsx(corpus(file))).sheets[0].threads).toHaveLength(1);
    }
  });
});
