import { parseCellKey, parseCellKeyInto } from './cell-key';

// The parsers the open used before `parseCellKeyInto`: the oracle every key is compared against.
/** `toSheetData`: `key.split(':')` and `Number` of the first two parts (a missing part is `undefined`, so `NaN`). */
function oldToSheetData(key: string): { row: number; col: number } {
  const [rowStr, colStr] = key.split(':');
  return { row: Number(rowStr), col: Number(colStr) };
}

const same = (a: number, b: number): boolean => Object.is(a, b);

function parsed(key: string): { row: number; col: number } {
  const out = { row: -1, col: -1 };
  parseCellKeyInto(key, out);
  return out;
}

/** What `loadSteps` decides on the old parse: the cell is skipped unless both are finite. */
const oldKept = (key: string): { row: number; col: number } | undefined => {
  const { row, col } = parseCellKey(key);
  return Number.isFinite(row) && Number.isFinite(col) ? { row, col } : undefined;
};

const EDGE_KEYS = [
  '', ':', '0:0', '1:2', '12:345', '99999:9999', '1:', ':1', 'a:b', '1:b', 'a:2', '1:2:3', '1:2:', '::', '1::2', ':1:2',
  '01:02', '007:0', '0:00000000000000000000', '-1:2', '1:-2', '-0:0', '+1:2', '1.5:2', '1:2.5', '.5:.5', '5.:5.',
  '1e3:2', '1:2e3', '1E3:2', '0x1:2', '1:0x1f', '0b11:1', '0o7:1', ' 1:2', '1 :2', '1: 2', '1:2 ', '\t1:2', '1:2\n', ' 1:2',
  'Infinity:1', '1:Infinity', '-Infinity:1', 'NaN:1', 'null:1', 'undefined:1', '1_000:2', '1,000:2',
  '٣:٤', '１:２', '1:2\u0000', '\u0000', '9'.repeat(15) + ':' + '9'.repeat(15), '9'.repeat(16) + ':1', '1:' + '9'.repeat(16),
  '9007199254740991:1', '9007199254740992:1', '9007199254740993:1', '1:9007199254740993', '1' + '0'.repeat(20) + ':1', '1' + '0'.repeat(400) + ':1',
  '0'.repeat(30) + '5:7', '1:' + '0'.repeat(30) + '5', '100000000000000:1', '999999999999999:999999999999999', '1000000000000000:1',
  '1048575:16383', '1048576:16384', '4294967295:4294967296', '2147483648:1',
];

describe('parseCellKeyInto: the same numbers as the split and Number parse of the open before it', () => {
  it.each(EDGE_KEYS.map((key) => [JSON.stringify(key.length > 40 ? key.slice(0, 20) + '...' : key), key]))('%s', (_label, key) => {
    const old = oldToSheetData(key);
    const now = parsed(key);
    expect(same(now.row, old.row)).toBe(true);
    expect(same(now.col, old.col)).toBe(true);
  });

  it('keeps the loadSteps decision (a cell is kept only when both numbers are finite) for every edge key', () => {
    for (const key of EDGE_KEYS) {
      const old = oldKept(key);
      const now = parsed(key);
      const kept = Number.isFinite(now.row) && Number.isFinite(now.col);
      expect(kept).toBe(old !== undefined);
      if (old) {
        expect(same(now.row, old.row)).toBe(true);
        expect(same(now.col, old.col)).toBe(true);
      }
    }
  });

  it('agrees with the old parse for every key of a generated family (digit counts 0 to 18, the separators, signs, letters)', () => {
    const digits = (n: number, ch: string): string => ch.repeat(n);
    const seps = [':', '', '::', ';', '/'];
    const fills = ['0', '1', '9', '5'];
    let count = 0;
    for (let a = 0; a <= 18; a++) {
      for (let b = 0; b <= 18; b++) {
        for (const sep of seps) {
          for (const f of fills) {
            const key = digits(a, f) + sep + digits(b, f === '0' ? '7' : f);
            const old = oldToSheetData(key);
            const now = parsed(key);
            if (!same(now.row, old.row) || !same(now.col, old.col)) throw new Error(`differs for ${JSON.stringify(key)}: ${JSON.stringify(now)} against ${JSON.stringify(old)}`);
            count++;
          }
        }
      }
    }
    expect(count).toBe(19 * 19 * seps.length * fills.length);
  });

  it('agrees with the old parse for 200,000 random keys over a small alphabet that has every kind of character in it', () => {
    // (a fixed generator: the run is the same every time)
    let seed = 0x2545f491;
    const next = (): number => {
      seed ^= seed << 13;
      seed ^= seed >>> 17;
      seed ^= seed << 5;
      return (seed >>> 0) / 0x100000000;
    };
    const alphabet = '0123456789:::-+.eExXabf _\t\n ٣';
    for (let i = 0; i < 200_000; i++) {
      const len = Math.floor(next() * 22);
      let key = '';
      for (let k = 0; k < len; k++) key += alphabet[Math.floor(next() * alphabet.length)];
      const old = oldToSheetData(key);
      const now = parsed(key);
      if (!same(now.row, old.row) || !same(now.col, old.col)) throw new Error(`differs for ${JSON.stringify(key)}: ${JSON.stringify(now)} against ${JSON.stringify(old)}`);
      const oldK = oldKept(key);
      if ((oldK !== undefined) !== (Number.isFinite(now.row) && Number.isFinite(now.col))) throw new Error(`the keep decision differs for ${JSON.stringify(key)}`);
    }
  });

  it('agrees for random canonical keys (the keys a file has) up to the sheet limits and past them', () => {
    let seed = 0x9e3779b9;
    const next = (): number => {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      return seed / 0x100000000;
    };
    for (let i = 0; i < 100_000; i++) {
      const row = Math.floor(next() * 10 ** Math.floor(next() * 17));
      const col = Math.floor(next() * 10 ** Math.floor(next() * 17));
      const key = `${row}:${col}`;
      const old = oldToSheetData(key);
      const now = parsed(key);
      if (!same(now.row, old.row) || !same(now.col, old.col)) throw new Error(`differs for ${key}`);
    }
  });

  it('agrees for 100,000 random keys of up to 25 digits a part (past 15 digits the digit loop is not trusted, so the numbers are `Number`\'s)', () => {
    let seed = 0x7f4a7c15;
    const next = (): number => {
      seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
      return seed / 0x100000000;
    };
    const digits = (n: number): string => {
      let out = '';
      for (let i = 0; i < n; i++) out += Math.floor(next() * 10);
      return out;
    };
    for (let i = 0; i < 100_000; i++) {
      const key = `${digits(1 + Math.floor(next() * 25))}:${digits(1 + Math.floor(next() * 25))}`;
      const old = oldToSheetData(key);
      const now = parsed(key);
      if (!same(now.row, old.row) || !same(now.col, old.col)) throw new Error(`differs for ${key}`);
    }
  });

  it('writes both numbers into the object it is given and returns nothing', () => {
    const out = { row: 7, col: 7 };
    expect(parseCellKeyInto('3:4', out)).toBeUndefined();
    expect(out).toEqual({ row: 3, col: 4 });
    // (the slow path writes both too: a key with no colon has a NaN column, as `Number(undefined)` is)
    parseCellKeyInto('5', out);
    expect(out.row).toBe(5);
    expect(out.col).toBeNaN();
  });
});
