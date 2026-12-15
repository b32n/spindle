import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { importXlsx } from '../reader';
import { importXlsxInWorker } from './client';
import { outcome } from './probes/diff-logic';
import { book, grid, links, merges, num, randomBook, rowOf, run, type BookSpec } from './stream-support';
import { channelWorker, wireProblem } from './test-support';

// ---------------------------------------------------------------------------
// The streaming reader against the reader of the calling thread, and against the digests of master's reader (`stream-oracle.json`, recorded from master with
// `RECORD_STREAM_ORACLE=1` before the streaming change: the whole result of each named package as one digest, key order and map order included).
// Each package is read through the worker in chunks of 1, 2, 3, 4, 5 and 2,000 cells (a sheet of a few cells is one chunk, a sheet of 9 is three) and with one
// chunk in flight, and the outcome (the digest of the result, or the refusal) must be the one of the calling thread, which must be the recorded one.
// The shapes are the ones a stream could get wrong: merges over cells already sent, links over them, a cell reference twice (the first one already sent),
// cells out of order, a cell budget that cuts in the middle of a chunk, the elements that come after `sheetData`, and a sheet whose cells are all dropped.
// ---------------------------------------------------------------------------

const ORACLE_FILE = resolve(__dirname, 'stream-oracle.json');
const RECORD = process.env.RECORD_STREAM_ORACLE === '1';
const oracle: Record<string, string> = RECORD ? {} : JSON.parse(readFileSync(ORACLE_FILE, 'utf8'));

interface Case {
  spec: BookSpec;
  options?: { limits?: Record<string, number>; memoryBudget?: number };
}

const CHUNKS = [1, 2, 3, 4, 5, undefined];

const one = (data: string, tail?: string, extra: Partial<BookSpec['sheets'][number]> = {}): BookSpec => ({ sheets: [{ data, tail, ...extra }] });

const LINKS = { rId1: 'https://example.com/a', rId2: 'mailto:me@example.com', rId3: 'javascript:alert(1)' };

/** A sheet of 12 rows x 4 columns (48 cells: 12 chunks of 4) as the body of most cases. */
const BIG = grid(12, 4);

const CASES: Record<string, Case> = {
  // sizes around the chunk (4)
  'no cells': { spec: one('') },
  'empty rows only': { spec: one(rowOf(1) + rowOf(2) + rowOf(5)) },
  'one cell': { spec: one(run(1)) },
  'chunk minus one': { spec: one(run(3)) },
  'exactly a chunk': { spec: one(run(4)) },
  'chunk plus one': { spec: one(run(5)) },
  'two chunks exactly': { spec: one(run(8)) },
  'two chunks plus one': { spec: one(run(9)) },
  'many chunks': { spec: one(BIG) },
  // merges
  'merge over cells already sent': { spec: one(BIG, merges('A1:D6')) },
  'merge over the first cell only': { spec: one(BIG, merges('A1:B1')) },
  'merge over the buffered tail': { spec: one(BIG, merges('B11:C12')) },
  'merge over everything': { spec: one(BIG, merges('A1:XFD1048576')) },
  'merge over the sent and the buffered': { spec: one(BIG, merges('A9:D12', 'B3:C4')) },
  'overlapping merges': { spec: one(BIG, merges('A1:C3', 'B2:D4', 'B2:B2')) },
  'merge that starts where another covers': { spec: one(BIG, merges('A1:B2', 'B2:C3')) },
  'merge over no cell': { spec: one(BIG, merges('Z50:AA60')) },
  'merges before sheetData': { spec: { sheets: [{ data: BIG, head: merges('A1:B6') }] } },
  'merges over a sheet cut by the budget': { spec: one(BIG, merges('A1:B6')), options: { limits: { maxTotalCells: 10 } } },
  'merges past the range budget': { spec: one(BIG, merges('A1:B2', 'A4:B5', 'D1:D2')), options: { limits: { maxRanges: 1 } } },
  'a merge and the extent after it': { spec: one(run(40, 5), merges('A5:E8'), { head: '<cols><col min="1" max="40" width="9"/></cols>' }) },
  'merge over the last column': { spec: one(BIG, merges('D1:D12')), options: { limits: { maxColumns: 2 } } },
  // hyperlinks
  'links over cells already sent': { spec: one(BIG, links(['A1:D6', 'r:id="rId1"']), { links: LINKS }) },
  'links over the buffered tail': { spec: one(BIG, links(['A11:D12', 'r:id="rId2" tooltip="t"']), { links: LINKS }) },
  'overlapping links, the last wins': { spec: one(BIG, links(['A1:D12', 'r:id="rId1"'], ['B2:C3', 'r:id="rId2" tooltip="x"'], ['C3:C3', 'location="S1!B2"']), { links: LINKS }) },
  'link refused': { spec: one(BIG, links(['A1:D3', 'r:id="rId3"']), { links: LINKS }) },
  'link of a missing relationship': { spec: one(BIG, links(['A1', 'r:id="rId9"']), { links: LINKS }) },
  'link over a merged cell': { spec: one(BIG, merges('A1:B6') + links(['A1:D12', 'r:id="rId1"']), { links: LINKS }) },
  'links over a million cells': { spec: one(BIG, links(['A1:XFD1048576', 'r:id="rId1"']), { links: LINKS }) },
  'links before sheetData': { spec: { sheets: [{ data: BIG, head: links(['A1:B6', 'r:id="rId1"']), links: LINKS }] } },
  'links past the range budget': { spec: one(BIG, links(['A1', 'r:id="rId1"'], ['A2', 'r:id="rId2"']), { links: LINKS }), options: { limits: { maxRanges: 1 } } },
  // duplicates and order
  'a cell twice in a row': { spec: one(rowOf(1, num(0, 0, 1), num(0, 0, 2), num(0, 1, 3))) },
  'a cell sent already, again': { spec: one(run(8) + rowOf(3, num(0, 1, 'again'), num(2, 2, 'twice'))) },
  'a cell again in the buffer': { spec: one(run(6) + rowOf(7, num(1, 1, 'again'))) },
  'a cell three times': { spec: one(run(9) + rowOf(10, num(0, 0, 7), num(0, 0, 8)) + rowOf(11, num(0, 0, 9))) },
  'a duplicate that is merged away': { spec: one(run(8) + rowOf(9, num(0, 1, 'again')), merges('A1:B2')) },
  'a duplicate that is linked': { spec: one(run(8) + rowOf(9, num(0, 1, 'again')), links(['A1:D2', 'r:id="rId1"']), { links: LINKS }) },
  'rows going back up': { spec: one(rowOf(5, num(4, 0)) + rowOf(4, num(3, 0)) + rowOf(3, num(2, 0)) + rowOf(2, num(1, 0)) + rowOf(1, num(0, 0)) + run(6)) },
  'columns going back': { spec: one(rowOf(1, num(0, 3), num(0, 2), num(0, 1), num(0, 0)) + run(8)) },
  'disorder after many chunks': { spec: one(run(20) + rowOf(2, num(1, 1, 'back'), num(1, 7, 'new')) + rowOf(30, num(29, 0))) },
  'cells without a reference follow the previous': { spec: one('<row r="1"><c><v>1</v></c><c><v>2</v></c><c><v>3</v></c><c><v>4</v></c><c><v>5</v></c></row><row><c><v>6</v></c></row>') },
  'a reference twice by position': { spec: one('<row r="1"><c r="A1"><v>1</v></c><c><v>2</v></c></row><row r="1"><c r="B1"><v>3</v></c><c r="A1"><v>4</v></c></row>' + run(6)) },
  // the budget
  'cut in the middle of a chunk': { spec: one(BIG), options: { limits: { maxTotalCells: 10 } } },
  'cut at a chunk end': { spec: one(BIG), options: { limits: { maxTotalCells: 8 } } },
  'cut at the first cell': { spec: one(BIG), options: { limits: { maxTotalCells: 0 } } },
  'cut with duplicates counted': { spec: one(run(6) + rowOf(7, num(0, 0, 1), num(0, 0, 2), num(0, 0, 3), num(0, 0, 4), num(0, 0, 5))), options: { limits: { maxTotalCells: 9 } } },
  'a memory budget': { spec: one(BIG), options: { memoryBudget: 512 * 9 } },
  'scan budget': { spec: one(BIG), options: { limits: { maxScannedElements: 20 } } },
  'two sheets, the second cut': { spec: { sheets: [{ data: run(7) }, { data: run(9) }] }, options: { limits: { maxTotalCells: 11 } } },
  'a sheet after the budget is spent': { spec: { sheets: [{ data: run(7) }, { data: run(9) }, { data: run(2) }] }, options: { limits: { maxTotalCells: 7 } } },
  'a sheet after the budget is spent, with nothing to cut': { spec: { sheets: [{ data: run(7) }, { data: '' }] }, options: { limits: { maxTotalCells: 7 } } },
  // what is around the cells
  'filters, rules and validations after the cells': {
    spec: one(
      BIG,
      '<autoFilter ref="A1:D12"><filterColumn colId="1"><filters><filter val="1"/></filters></filterColumn></autoFilter>' +
        '<conditionalFormatting sqref="A1:B3"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>' +
        '<dataValidations count="1"><dataValidation type="whole" sqref="B1:B4"><formula1>1</formula1></dataValidation></dataValidations>' +
        merges('A1:A3') +
        '<pageMargins left="1" right="1" top="1" bottom="1" header="0.5" footer="0.5"/>'
    ),
  },
  'a sheet that is not well-formed after some cells': { spec: one(run(9) + '<row r="3"><c r="A3"><v>1</v></c><c r="B3"') },
  'a sheet cut off inside the cells': { spec: one(run(9) + '<row r="3"><c r="A3"><v>1</v></c><c r="B3"><v>5') },
  'shared strings, inline strings, formulas and dates': {
    spec: {
      strings: ['one', 'two & three', 'x'.repeat(1500)],
      sheets: [
        {
          data:
            rowOf(1, '<c r="A1" t="s"><v>0</v></c>', '<c r="B1" t="s"><v>1</v></c>', '<c r="C1" t="s"><v>2</v></c>', '<c r="D1" t="s"><v>9</v></c>', '<c r="E1" t="inlineStr"><is><t>in</t></is></c>') +
            rowOf(2, '<c r="A2"><f t="shared" ref="A2:A6" si="0">A1+1</f><v>1</v></c>', '<c r="B2"><f>SUM(A1:A2)</f><v>3</v></c>', '<c r="C2" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>', '<c r="D2" t="b"><v>1</v></c>', '<c r="E2" t="e"><v>#N/A</v></c>') +
            rowOf(3, '<c r="A3"><f t="shared" si="0"/><v>2</v></c>', '<c r="B3"><f t="array" ref="B3:B4">A1:A2</f><v>1</v></c>', '<c r="C3" t="d"><v>2020-02-30</v></c>', '<c r="D3" t="d"><v>2020-02-29</v></c>', '<c r="E3"/>') +
            rowOf(4, '<c r="A4"><f t="shared" si="0"/><v>3</v></c>', '<c r="B4"><f>1/0</f></c>', '<c r="C4" s="9"><v>1</v></c>', '<c r="D4"><v>1e5</v></c>', '<c r="E4"><v>x</v></c>'),
        },
      ],
    },
  },
  'two sheets with merges and links in each': {
    spec: { sheets: [{ data: BIG, tail: merges('A1:C3') + links(['A5:D6', 'r:id="rId1"']), links: LINKS }, { data: run(13), tail: merges('A2:D3'), links: LINKS }, { data: '' }] },
  },
  'an empty sheet between full ones': { spec: { sheets: [{ data: run(9) }, { data: '' }, { data: run(5), tail: merges('A1:B1') }] } },
  'two small sheets': { spec: { sheets: [{ data: run(5) }, { data: run(5), head: '' }] } },
};

const NAMES = Object.keys(CASES);

/** The package of a case, and its options. */
const build = async (name: string): Promise<{ bytes: Uint8Array; options: Case['options'] }> => ({ bytes: await book(CASES[name].spec), options: CASES[name].options });

describe('the streamed read gives the result of master\'s reader', () => {
  afterAll(() => {
    if (RECORD) writeFileSync(ORACLE_FILE, `${JSON.stringify(oracle, null, 1)}\n`);
  });

  it('has the cases the streaming has to get right', () => {
    expect(NAMES.length).toBeGreaterThanOrEqual(55);
  });

  it.each(NAMES)('%s', async (name) => {
    const { bytes, options } = await build(name);
    const direct = await outcome(() => importXlsx(bytes, options));
    expect(direct.startsWith('ok ')).toBe(true);
    if (RECORD) oracle[name] = direct;
    else expect(direct).toBe(oracle[name]);
    for (const chunkCells of CHUNKS) {
      for (const credit of [1, undefined]) {
        const worker = channelWorker();
        const viaWorker = await outcome(() => importXlsxInWorker(bytes, { ...options, createWorker: () => worker, chunkCells, credit }));
        expect({ chunkCells, credit, viaWorker }).toEqual({ chunkCells, credit, viaWorker: direct });
        expect(worker.terminated).toBe(1);
        for (const message of worker.received) expect(wireProblem(message)).toBeUndefined();
      }
    }
    // (twelve reads of the package through the worker: more than the default 5 s on a loaded box under coverage)
  }, 60_000);

  // random packages: the same, for 150 seeds, the calling thread's result being the reference (and, recorded from master, the oracle)
  const SEEDS = Array.from({ length: 150 }, (_, i) => i);
  it.each(SEEDS)('a random package, seed %i', async (seed) => {
    const { bytes, options } = await randomBook(seed);
    const direct = await outcome(() => importXlsx(bytes, options));
    expect(direct.startsWith('ok ')).toBe(true);
    if (RECORD) oracle[`seed ${seed}`] = direct;
    else expect(direct).toBe(oracle[`seed ${seed}`]);
    for (const chunkCells of [1, 3, 4, undefined]) {
      const viaWorker = await outcome(() => importXlsxInWorker(bytes, { ...options, createWorker: () => channelWorker(), chunkCells }));
      expect({ seed, chunkCells, viaWorker }).toEqual({ seed, chunkCells, viaWorker: direct });
    }
  });
});

describe('the corpus, in chunks of one cell with one chunk in flight', () => {
  const ROOT = resolve(__dirname, '../../../../..');
  const DIRS = ['fixtures/xlsx', 'e2e/fixtures', 'packages/io/src/xlsx/oracle'];
  const FILES = DIRS.flatMap((dir) =>
    readdirSync(resolve(ROOT, dir))
      .filter((name) => name.endsWith('.xlsx'))
      .map((name) => [`${dir}/${name}`, resolve(ROOT, dir, name)] as const)
  );
  it.each(FILES)('%s', async (_name, file) => {
    const bytes = new Uint8Array(readFileSync(file));
    const direct = await outcome(() => importXlsx(bytes));
    const viaWorker = await outcome(() => importXlsxInWorker(bytes, { createWorker: () => channelWorker(), chunkCells: 1, credit: 1 }));
    expect(viaWorker).toBe(direct);
  });
});
