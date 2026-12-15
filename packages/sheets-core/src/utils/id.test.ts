let generateId: (length?: number) => string;

const ALPHABET = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';

/** The id as generated before the pool: one `getRandomValues` call of its own, the bytes taken 5 bits each. */
function idFrom(bytes: Uint8Array, at: number, length: number): string {
  let id = '';
  for (let i = 0; i < length; i++) id += ALPHABET[bytes[at + i] & 31];
  return id;
}

describe('generateId', () => {
  let spy: jest.SpyInstance;
  let calls: number[];
  let next: number;

  /** A `getRandomValues` that fills with a counter, so the characters an id gets can be told. */
  beforeEach(() => {
    // (a fresh module for each test: the pool starts spent)
    jest.resetModules();
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    generateId = (require('./id') as typeof import('./id')).generateId;
    calls = [];
    next = 0;
    spy = jest.spyOn(globalThis.crypto, 'getRandomValues').mockImplementation(((array: Uint8Array) => {
      calls.push(array.length);
      for (let i = 0; i < array.length; i++) array[i] = next++ & 0xff;
      return array;
    }) as never);
  });
  afterEach(() => spy.mockRestore());

  it('is 12 characters of the alphabet by default and the length asked for otherwise', () => {
    expect(generateId()).toMatch(/^[0-9A-HJKMNP-TV-Z]{12}$/);
    expect(generateId(5)).toHaveLength(5);
    expect(generateId(100)).toHaveLength(100);
  });

  it('takes the characters from the bytes in order, 5 bits of each, and never uses a byte twice', () => {
    const bytes = new Uint8Array(4096);
    for (let i = 0; i < bytes.length; i++) bytes[i] = i & 0xff;
    // (341 ids of 12 bytes fit in the 4096-byte pool: 4092 bytes, the next id takes a new pool)
    for (let n = 0; n < 341; n++) expect(generateId()).toBe(idFrom(bytes, n * 12, 12));
    expect(calls).toEqual([4096]);
    // the 342nd id does not fit in the 4 bytes that are left: it is the start of a new fill, whose bytes follow the counter
    const nextBytes = new Uint8Array(4096);
    for (let i = 0; i < nextBytes.length; i++) nextBytes[i] = (4096 + i) & 0xff;
    expect(generateId()).toBe(idFrom(nextBytes, 0, 12));
    expect(calls).toEqual([4096, 4096]);
  });

  it('calls the platform once for hundreds of ids, not once for each', () => {
    for (let n = 0; n < 1000; n++) generateId();
    // (1000 ids of 12 bytes: 12,000 bytes, three fills of the pool of 4,096 at 341 ids each)
    expect(calls).toEqual([4096, 4096, 4096]);
  });

  it('serves ids of other lengths from the same pool, and a refill happens when the next does not fit', () => {
    generateId(4090);
    expect(calls).toEqual([4096]);
    generateId(6);
    expect(calls).toEqual([4096]);
    generateId(1);
    expect(calls).toEqual([4096, 4096]);
  });

  it('gives a length of its own call to what the pool cannot serve (0, 4097, negative, fractional, NaN), as before', () => {
    expect(generateId(0)).toBe('');
    expect(calls[calls.length - 1]).toBe(0);
    expect(generateId(4097)).toHaveLength(4097);
    expect(calls[calls.length - 1]).toBe(4097);
    expect(() => generateId(-1)).toThrow(/Invalid typed array length/);
    expect(generateId(Number.NaN)).toBe('');
    // a fractional length: the typed array has its integer part and the loop runs once more, over a byte that is not there (the character of `undefined & 31`)
    expect(generateId(2.5)).toBe(`${ALPHABET[(next - 2) & 31]}${ALPHABET[(next - 1) & 31]}${ALPHABET[0]}`);
  });

  it('is unique and well spread over a hundred thousand ids with the real random source', () => {
    spy.mockRestore();
    const seen = new Set<string>();
    const counts = new Array(32).fill(0);
    for (let n = 0; n < 100_000; n++) {
      const id = generateId();
      seen.add(id);
      counts[ALPHABET.indexOf(id[n % 12])]++;
    }
    expect(seen.size).toBe(100_000);
    // (3,125 of each character expected; 5 sigma is about 270)
    for (const c of counts) expect(Math.abs(c - 100_000 / 32)).toBeLessThan(400);
  });
});
