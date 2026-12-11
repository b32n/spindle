import { serialize } from 'node:v8';
import { MAX_CHARS_PER_MESSAGE, MAX_TABLE_STRINGS, MIN_INTERNED_CHARS, STRING_KEY, StringRestorer, StringTable } from './intern';
import { importXlsx } from '../reader';
import { importXlsxInWorker } from './client';
import { exportXlsx } from '../writer';
import { MAIN_NS } from '../read/test-support';
import { SHAPES } from '../read/hostile/shapes';
import { channelWorker, digestOf } from './test-support';
import { PROTOCOL_VERSION, type WorkerMessage } from './protocol';
import { serveImport, type WorkerPort } from './serve';
import type { SpreadsheetCell } from '@b32nio/spindle-shared/export/xlsx';

const LONG = 'x'.repeat(MIN_INTERNED_CHARS);
const standIn = (id: number): unknown => ({ [STRING_KEY]: id });

describe('StringTable', () => {
  it('replaces each string of MIN_INTERNED_CHARS or more by a stand-in, once per distinct string, leaves shorter ones, and does not change its argument', () => {
    const table = new StringTable();
    const other = 'y'.repeat(MIN_INTERNED_CHARS + 5);
    const value = { a: LONG, b: [LONG, 'short', other], c: new Map<string, unknown>([['k', LONG]]), d: new Set<unknown>([LONG, 7, 'z']), n: null, u: new Uint8Array(2), deep: { deeper: { s: other } } };
    const out = table.encode(value);
    expect(out).not.toBe(value);
    // the argument is as it was
    expect(value.a).toBe(LONG);
    expect(value.b[0]).toBe(LONG);
    expect(out.a).toEqual(standIn(0));
    expect(out.b).toEqual([standIn(0), 'short', standIn(1)]);
    expect(out.c.get('k')).toEqual(standIn(0));
    expect([...out.d]).toEqual([standIn(0), 7, 'z']);
    expect(out.deep.deeper.s).toEqual(standIn(1));
    expect(out.u).toBe(value.u);
    expect(table.take()).toEqual({ first: 0, list: [LONG, other] });
    expect(table.take()).toBeUndefined();
    // the next strings continue the numbering
    const next = table.encode({ s: LONG, t: 'w'.repeat(MIN_INTERNED_CHARS * 2) });
    expect(next.s).toEqual(standIn(0));
    expect(next.t).toEqual(standIn(2));
    expect(table.take()).toEqual({ first: 2, list: ['w'.repeat(MIN_INTERNED_CHARS * 2)] });
  });

  it('hands out the strings in batches of at most MAX_CHARS_PER_MESSAGE characters (one string at least), numbered on from each other', () => {
    const table = new StringTable();
    const half = MAX_CHARS_PER_MESSAGE / 2;
    const big = 'b'.repeat(MAX_CHARS_PER_MESSAGE + 1);
    // two halves fit one message to the character, the next half starts another; a string over the limit goes alone; then a short one
    table.encode(['a'.repeat(half), 'b'.repeat(half), 'c'.repeat(half), big, LONG]);
    const taken: Array<{ first: number; chars: number; n: number }> = [];
    for (let batch = table.take(); batch !== undefined; batch = table.take()) taken.push({ first: batch.first, chars: batch.list.reduce((n, s) => n + s.length, 0), n: batch.list.length });
    expect(taken).toEqual([
      { first: 0, chars: MAX_CHARS_PER_MESSAGE, n: 2 },
      { first: 2, chars: half, n: 1 },
      { first: 3, chars: MAX_CHARS_PER_MESSAGE + 1, n: 1 },
      { first: 4, chars: MIN_INTERNED_CHARS, n: 1 },
    ]);
    expect(table.take()).toBeUndefined();
    // strings met between two takes of one drain continue the numbering
    table.encode(['a'.repeat(MIN_INTERNED_CHARS + 1), 'b'.repeat(MIN_INTERNED_CHARS + 2)]);
    expect(table.take()?.first).toBe(5);
  });

  it('returns what holds no long string as it is, and takes a long string given alone', () => {
    const plain = { a: ['x', { b: new Map([['k', 'v']]) }], s: new Set(['q']) };
    expect(new StringTable().encode(plain)).toBe(plain);
    expect(new StringTable().encode(LONG)).toEqual(standIn(0));
    expect(new StringTable().encode('short')).toBe('short');
  });

  it('copes with frozen objects, an object that many places hold (looked at once), keys that are __proto__, and keeps the key order', () => {
    const table = new StringTable();
    const frozen = Object.freeze({ z: 1, target: LONG, a: 2 });
    const shared = { s: LONG };
    const hostile = JSON.parse(`{"__proto__": {"s": "${LONG}"}, "constructor": 1}`);
    const out = table.encode({ frozen, x: shared, y: shared, hostile });
    expect(Object.keys(out.frozen)).toEqual(['z', 'target', 'a']);
    expect(out.frozen.target).toEqual(standIn(0));
    expect(out.x).toBe(out.y);
    expect(Object.keys(out.hostile)).toEqual(['__proto__', 'constructor']);
    expect(Object.getPrototypeOf(out.hostile)).toBe(Object.prototype);
    expect(Object.getOwnPropertyDescriptor(out.hostile, '__proto__')?.value).toEqual({ s: standIn(0) });
    expect(frozen.target).toBe(LONG);
    // the same object once more in another call is looked at again
    expect(new StringTable().encode(frozen).target).toEqual(standIn(0));
  });

  it('refuses a value deeper than it walks, and one that already looks like a stand-in (the reader makes none)', () => {
    let deep: Record<string, unknown> = { s: LONG };
    for (let i = 0; i < 2_000; i++) deep = { inner: deep };
    expect(() => new StringTable().encode(deep)).toThrow(/deeper/);
    expect(() => new StringTable().encode({ x: standIn(3) })).toThrow(/looks like a table string/);
    // an object with that key and others, or an array or map, is not one
    expect(() => new StringTable().encode({ x: { [STRING_KEY]: 1, other: 2 }, y: [standIn], z: new Map() })).not.toThrow();
  });
});

describe('StringRestorer', () => {
  it('puts the strings back where the stand-ins are, in place, so every place holds the one string', () => {
    const r = new StringRestorer();
    expect(r.add(0, [LONG, 'second'])).toBe(true);
    expect(r.size).toBe(2);
    const value = { a: standIn(0), b: [standIn(1), standIn(0), 5], c: new Map([['k', standIn(0)]]), d: new Set([standIn(1)]), keep: { [STRING_KEY]: 0, more: 1 } };
    expect(r.restore(value)).toBe(value);
    expect(value.a).toBe(LONG);
    expect(value.b).toEqual(['second', LONG, 5]);
    expect(value.c.get('k')).toBe(LONG);
    expect([...value.d]).toEqual(['second']);
    expect(value.keep).toEqual({ [STRING_KEY]: 0, more: 1 });
    expect(r.restore(standIn(1))).toBe('second');
    expect(r.restore('plain')).toBe('plain');
  });

  it('is undefined for a stand-in that names no string, with a number that is not a whole number from 0, or not a number', () => {
    const r = new StringRestorer();
    r.add(0, ['a']);
    for (const id of [1, -1, 0.5, '0', null, NaN]) expect(r.restore({ x: standIn(id as number) })).toBeUndefined();
    expect(r.restore({ x: standIn(0) })).toEqual({ x: 'a' });
  });

  it('adds only what the table expects next: from the number it has, a non-empty list of strings, within the most strings', () => {
    const r = new StringRestorer();
    expect(r.add(1, ['a'])).toBe(false);
    expect(r.add(0, [])).toBe(false);
    expect(r.add(0, 'a')).toBe(false);
    expect(r.add(0, ['a', 5])).toBe(false);
    expect(r.add(0, ['a'])).toBe(true);
    expect(r.add(0, ['b'])).toBe(false);
    expect(r.add(1, new Array(MAX_TABLE_STRINGS).fill('s'))).toBe(false);
    expect(r.size).toBe(1);
  });

  it('takes a table update of 200,000 strings (a spread of that many into one call exhausts the stack)', () => {
    const r = new StringRestorer();
    expect(r.add(0, new Array(200_000).fill('s'))).toBe(true);
    expect(r.size).toBe(200_000);
    expect(r.restore({ x: standIn(199_999) })).toEqual({ x: 's' });
  });
});

/** A workbook of `n` cells that all hold one string of `chars` characters (the file keeps it once, in its shared strings), as a file. */
async function sharedStringBook(n: number, chars: number): Promise<Uint8Array> {
  const cells = new Map<string, SpreadsheetCell>();
  const text = 'q'.repeat(chars);
  for (let i = 0; i < n; i++) cells.set(`${i}:0`, { value: text });
  return exportXlsx({ sheets: [{ name: 'S', cells }] });
}

describe('the hostile shapes of many long shared strings', () => {
  it('hold 130,000 distinct strings of 1,030 characters, the second also naming each from one cell', () => {
    const unused = SHAPES['sst-130k-long-unused']();
    const text = unused['xl/sharedStrings.xml'] as string;
    // (each `<si><t>` + 1,030 characters + `</t></si>` is 1,046 characters)
    expect(text.length).toBe(`<sst ${MAIN_NS}>`.length + 130_000 * 1_046 + '</sst>'.length);
    expect(text).toContain('<si><t>0129999');
    expect(text).not.toContain('<si><t>0130000');
    const used = SHAPES['sst-130k-long-cells']();
    expect(used['xl/sharedStrings.xml']).toBe(text);
    const sheet = used['xl/worksheets/sheet1.xml'] as string;
    expect(sheet).toContain('<c r="A130000" t="s"><v>129999</v></c>');
    expect(sheet).not.toContain('A130001');
  });
});

describe('long strings on the wire', () => {
  it('many distinct long strings cross in several bounded strings messages that the page side takes together', async () => {
    const cells = new Map<string, SpreadsheetCell>();
    for (let i = 0; i < 9_000; i++) cells.set(`${i}:0`, { value: `${i}`.padStart(MIN_INTERNED_CHARS, 'v') });
    const bytes = await exportXlsx({ sheets: [{ name: 'S', cells }] });
    const worker = channelWorker();
    const result = await importXlsxInWorker(bytes, { createWorker: () => worker, chunkCells: 1_000_000 });
    expect(digestOf(result)).toBe(digestOf(await importXlsx(bytes)));
    const lists = worker.received.filter((m) => (m as WorkerMessage).type === 'strings').map((m) => (m as { list: string[] }).list);
    // 9,000 strings of 1,024 characters are 9.2 million characters: three messages of at most 4,096 strings
    expect(lists.map((l) => l.length)).toEqual([4_096, 4_096, 808]);
    for (const list of lists) expect(list.reduce((n, s) => n + s.length, 0)).toBeLessThanOrEqual(MAX_CHARS_PER_MESSAGE);
  }, 60_000);

  it('a string that many cells share crosses once: the messages are a few times its size, not the number of cells times it', async () => {
    const bytes = await sharedStringBook(300, 30_000);
    const posted: WorkerMessage[] = [];
    let end!: () => void;
    const finished = new Promise<void>((resolve) => (end = resolve));
    const port: WorkerPort = {
      onmessage: null,
      postMessage: (m) => {
        posted.push(m as WorkerMessage);
        if ((m as WorkerMessage).type === 'cells') {
          const chunks = posted.filter((p) => p.type === 'cells').length;
          queueMicrotask(() => port.onmessage?.({ data: { v: PROTOCOL_VERSION, type: 'ack', chunks } }));
        }
        if ((m as WorkerMessage).type === 'done') end();
      },
    };
    serveImport(port);
    port.onmessage?.({ data: { v: PROTOCOL_VERSION, type: 'import', bytes, options: { chunkCells: 50 } } });
    await finished;
    const wire = posted.reduce((n, m) => n + serialize(m).length, 0);
    // 300 cells x 30,000 characters is 9 MB written cell by cell; once, it is about 30 KB
    expect(wire).toBeLessThan(200_000);
    expect(posted.filter((m) => m.type === 'strings')).toHaveLength(1);
  });

  it('the result is the one the calling thread gives, with the strings in every cell', async () => {
    const bytes = await sharedStringBook(120, 5_000);
    const direct = await importXlsx(bytes);
    const viaWorker = await importXlsxInWorker(bytes, { createWorker: () => channelWorker(), chunkCells: 25 });
    expect(digestOf(viaWorker)).toBe(digestOf(direct));
    expect(viaWorker.sheets[0].cells.get('119:0')?.value).toBe('q'.repeat(5_000));
  });
});
