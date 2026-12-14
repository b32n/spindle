import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import {
  DUPLICATE_MARKER,
  ENTITY_MARKER,
  GROWTH_STEPS_MB,
  KINDS,
  OBSERVATIONS,
  SHADOW_MARKER,
  TIME_STEPS_S,
  MODEL_BOUND_CHARS,
  SAFETY_FORMATS,
  basePackage,
  judge,
  renderSafetyPage,
  runSafety,
  safetyComplete,
  safetyStats,
  shadowImpact,
  within,
  type Importer,
  type SafetyCell,
  type SafetyFormat,
  type SafetyKind,
  type SafetyReport,
} from '../../../../scripts/launch/safety';
import { buildZip, readZipText } from '../../../../scripts/launch/probe-zip';

const MB = 1024 * 1024;
const refusal = (code: string, message: string): Error => Object.assign(new Error(message), { name: 'ImportError', code });
const kind = (id: string, expect: SafetyKind['expect'], over: Partial<SafetyKind> = {}): SafetyKind =>
  ({ id: id as SafetyKind['id'], what: `the ${id}`, expect, build: () => ({ bytes: new Uint8Array([1]) }), ...over });
const reject = (code: string, says: RegExp): SafetyKind['expect'] => ({ how: 'reject', codes: [code], says });
const ok = (model = 'ok'): Importer => async () => ({ model });
const outcome = (model: string) => ({ outcome: { model } });
const threw = (name: string, code: unknown, message: string) => ({ threw: { name, code, message } });

describe('judge', () => {
  const k = kind('k', reject('size-limit', /too large/));

  it('accepts a named ImportError with a code of the kind and a message that says why', () => {
    expect(judge(k, threw('ImportError', 'size-limit', 'The file is too large.'))).toEqual({ verdict: 'rejected', detail: 'size-limit: The file is too large.' });
  });

  it('calls a read that was to be refused a read through', () => {
    expect(judge(k, outcome('anything')).verdict).toBe('read-through');
  });

  it('calls any other end a wrong error, and says what was wrong', () => {
    expect(judge(k, threw('ImportError', 'corrupt', 'The file is too large.'))).toMatchObject({ verdict: 'wrong-error', detail: expect.stringContaining('code corrupt where size-limit was expected') });
    expect(judge(k, threw('ImportError', 'size-limit', 'Something failed.'))).toMatchObject({ verdict: 'wrong-error', detail: expect.stringContaining('does not say why') });
    expect(judge(k, threw('Error', undefined, 'too large'))).toMatchObject({ verdict: 'wrong-error', detail: expect.stringContaining('not a named ImportError') });
    expect(judge(k, threw('TypeError', 'size-limit', 'too large')).verdict).toBe('wrong-error');
    expect(judge(k, threw('ImportError', 42, 'too large')).verdict).toBe('wrong-error');
    expect(judge(k, threw('ImportError', 'size-limit', '  ')).verdict).toBe('wrong-error');
  });

  it('does not take a named error with an empty message, for a kind that is to be refused or one that is inert', () => {
    const inert = kind('e', { how: 'inert' });
    const open = kind('open', reject('corrupt', /./));
    for (const message of ['', '   ', '\n']) {
      expect(judge(inert, threw('ImportError', 'corrupt', message))).toMatchObject({ verdict: 'wrong-error', detail: expect.stringContaining('not a named ImportError') });
      expect(judge(open, threw('ImportError', 'corrupt', message)).verdict).toBe('wrong-error');
    }
    expect(judge(inert, threw('ImportError', 'corrupt', 'The file is damaged.')).verdict).toBe('rejected');
  });

  it('says, for a kind with a marker, whether the marker of the entry reached the model', () => {
    const shadow = kind('s', reject('corrupt', /./), { marker: 'MARK' });
    expect(judge(shadow, outcome('a MARK b'))).toEqual({ verdict: 'read-through', detail: expect.stringContaining('it replaced a real part') });
    expect(judge(shadow, outcome('a b'))).toEqual({ verdict: 'read-through', detail: 'the importer read the file without refusing it' });
  });

  it('takes any of the kind\'s codes', () => {
    const two = kind('two', { how: 'reject', codes: ['a', 'b'], says: /x/ });
    expect(judge(two, threw('ImportError', 'b', 'x')).verdict).toBe('rejected');
    expect(judge(two, threw('ImportError', 'c', 'x')).verdict).toBe('wrong-error');
  });

  describe('an entity file', () => {
    const inert = kind('e', { how: 'inert' });

    it('is as expected when it is refused by a named error or read with nothing of the entity in the model', () => {
      expect(judge(inert, threw('ImportError', 'corrupt', 'damaged')).verdict).toBe('rejected');
      expect(judge(inert, outcome('{"text":"&lol9;"}')).verdict).toBe('read-inert');
    });

    it('is not when it is refused by an unnamed error', () => {
      expect(judge(inert, threw('RangeError', undefined, 'Invalid string length')).verdict).toBe('wrong-error');
    });

    it('is not when the model holds the entity, however little', () => {
      expect(judge(inert, outcome(`a${ENTITY_MARKER}`)).verdict).toBe('expanded');
    });

    it('is not when the model is over the bound, and is when it is exactly at it', () => {
      expect(judge(inert, outcome('x'.repeat(MODEL_BOUND_CHARS))).verdict).toBe('read-inert');
      expect(judge(inert, outcome('x'.repeat(MODEL_BOUND_CHARS + 1))).verdict).toBe('oversized-model');
    });
  });
});

describe('the base packages', () => {
  const mainPart: Record<SafetyFormat, string> = { xlsx: 'xl/worksheets/sheet1.xml', pptx: 'ppt/slides/slide1.xml', docx: 'word/document.xml' };

  it.each(SAFETY_FORMATS)('%s: is a valid zip with its main part, content types and relationships, and the doctype and text go into the main part', (format) => {
    const parts = readZipText(buildZip(basePackage(format, '<!DOCTYPE x>', 'THE-TEXT')));
    expect(parts.has('[Content_Types].xml')).toBe(true);
    expect(parts.has('_rels/.rels')).toBe(true);
    expect(parts.get(mainPart[format])).toContain('<!DOCTYPE x>');
    expect(parts.get(mainPart[format])).toContain('THE-TEXT');
    expect(readZipText(buildZip(basePackage(format))).get(mainPart[format])).toContain('hello');
  });
});

describe('the kinds', () => {
  const made: string[] = [];
  const scratch = (): string => {
    made.push(mkdtempSync(path.join(tmpdir(), 'kinds-')));
    return made[made.length - 1];
  };
  afterAll(() => {
    for (const dir of made) rmSync(dir, { recursive: true, force: true });
  });
  const built = (id: string, format: SafetyFormat, dir = scratch()) => {
    const k = KINDS.find((x) => x.id === id) as SafetyKind;
    return k.build(format, dir);
  };
  const memo = new Map<string, Uint8Array>();
  const bytesOf = (id: string, format: SafetyFormat): Uint8Array => {
    const key = `${id}/${format}`;
    if (!memo.has(key)) {
      const b = built(id, format);
      if (!('bytes' in b)) throw new Error('not applicable');
      memo.set(key, b.bytes);
    }
    return memo.get(key) as Uint8Array;
  };
  const centralSizes = (bytes: Uint8Array): Array<{ name: string; packed: number; size: number }> => {
    const buf = Buffer.from(bytes);
    const out = [];
    let at = buf.readUInt32LE(buf.length - 22 + 16);
    for (let i = buf.readUInt16LE(buf.length - 22 + 10); i > 0; i--) {
      const n = buf.readUInt16LE(at + 28);
      out.push({ name: buf.toString('utf8', at + 46, at + 46 + n), packed: buf.readUInt32LE(at + 20), size: buf.readUInt32LE(at + 24) });
      at += 46 + n + buf.readUInt16LE(at + 30) + buf.readUInt16LE(at + 32);
    }
    return out;
  };

  it('are the twenty-five kinds of the matrix, each with a name, a description and an expectation', () => {
    expect(KINDS.map((k) => k.id)).toEqual([
      'bomb-ratio', 'bomb-forged-header', 'bomb-total', 'too-many-entries', 'entity-bomb', 'external-entity', 'traversal-dotdot', 'traversal-nested',
      'traversal-shadow', 'traversal-shadow-root-rels', 'traversal-shadow-part-rels', 'traversal-dot-segment', 'traversal-dot-shadow', 'traversal-dot-root-rels', 'traversal-empty-segment-shadow', 'traversal-local-name', 'duplicate-name', 'absolute-path', 'drive-letter', 'backslash', 'encrypted-container', 'encrypted-entry', 'legacy-binary', 'binary-workbook', 'truncated',
    ]);
    expect(new Set(KINDS.map((k) => k.what)).size).toBe(KINDS.length);
    expect(KINDS.filter((k) => k.expect.how === 'inert').map((k) => k.id)).toEqual(['entity-bomb', 'external-entity']);
  });

  it('apply to every format but the binary workbook, which only a workbook has, and the relationships of a main part a document has not', () => {
    for (const k of KINDS) {
      for (const f of SAFETY_FORMATS) {
        const b = k.build(f, scratch());
        if (k.id === 'binary-workbook' && f !== 'xlsx') expect(b).toEqual({ notApplicable: expect.stringContaining('exists for workbooks only') });
        else if (k.id === 'traversal-shadow-part-rels' && f === 'docx') expect(b).toEqual({ notApplicable: expect.stringContaining('no relationships part besides the root one') });
        else expect(b).toEqual({ bytes: expect.any(Uint8Array) });
      }
    }
  });

  it.each(SAFETY_FORMATS)('%s: the ratio bomb is 24 MB of zeros in a few KB with honest headers', (f) => {
    const bytes = bytesOf('bomb-ratio', f);
    const blob = centralSizes(bytes).find((p) => p.name.endsWith('blob.bin')) as { size: number; packed: number };
    expect(blob.size).toBe(24 * MB);
    expect(blob.size / blob.packed).toBeGreaterThan(200);
    expect(bytes.length).toBeLessThan(MB);
  });

  it.each(SAFETY_FORMATS)('%s: the forged-header bomb declares 1 MB of what is 24 MB', (f) => {
    const blob = centralSizes(bytesOf('bomb-forged-header', f)).find((p) => p.name.endsWith('blob.bin')) as { size: number };
    expect(blob.size).toBe(MB);
    expect(readZipText(bytesOf('bomb-forged-header', f)).get(`${f === 'xlsx' ? 'xl' : f === 'pptx' ? 'ppt' : 'word'}/media/blob.bin`)?.length).toBe(24 * MB);
  });

  it.each(SAFETY_FORMATS)('%s: the total-size bomb declares 1,200 MB in three parts, each within the part limit and under 200:1', (f) => {
    const parts = centralSizes(bytesOf('bomb-total', f)).filter((p) => p.name.includes('/media/'));
    expect(parts).toHaveLength(3);
    expect(parts.reduce((n, p) => n + p.size, 0)).toBe(1200 * MB);
    for (const p of parts) {
      expect(p.size).toBeLessThanOrEqual(500 * MB);
      expect(p.size / p.packed).toBeLessThan(200);
    }
  });

  it.each(SAFETY_FORMATS)('%s: the entry bomb holds 20,001 entries', (f) => {
    const bytes = Buffer.from(bytesOf('too-many-entries', f));
    expect(bytes.readUInt16LE(bytes.length - 22 + 10)).toBe(20_001);
  });

  it.each(SAFETY_FORMATS)('%s: the entity files declare their entities in the main part and refer to them where the text is', (f) => {
    const main = (id: string): string => [...readZipText(bytesOf(id, f)).entries()].filter(([n]) => /sheet1|slide1|document\.xml/.test(n) && !n.includes('rels')).map(([, t]) => t)[0];
    expect(main('entity-bomb')).toContain('<!DOCTYPE bomb [');
    expect(main('entity-bomb')).toContain(`<!ENTITY lol0 "${ENTITY_MARKER}">`);
    expect(main('entity-bomb')).toContain('<!ENTITY lol9 ');
    expect(main('entity-bomb')).toContain('&lol9;');
    const dir = scratch();
    const b = built('external-entity', f, dir);
    const text = [...readZipText((b as { bytes: Uint8Array }).bytes).values()].find((t) => t.includes('<!ENTITY xxe SYSTEM')) as string;
    expect(text).toContain('&xxe;');
    expect(readFileSync(`${dir}/secret.txt`, 'utf8')).toBe(ENTITY_MARKER);
    expect(text).toContain(`file://${dir}/secret.txt`);
  });

  it.each([
    ['traversal-dotdot', '../evil.xml'],
    ['absolute-path', '/etc/evil.xml'],
    ['drive-letter', 'C:/evil.xml'],
    ['backslash', 'word\\..\\evil.xml'],
  ])('%s: the package has an entry named %s', (id, name) => {
    for (const f of SAFETY_FORMATS) expect([...readZipText(bytesOf(id, f)).keys()]).toContain(name);
  });

  it('traversal-nested: the entry climbs out of the part directory of its format', () => {
    expect([...readZipText(bytesOf('traversal-nested', 'xlsx')).keys()]).toContain('xl/../../evil.xml');
    expect([...readZipText(bytesOf('traversal-nested', 'pptx')).keys()]).toContain('ppt/../../evil.xml');
    expect([...readZipText(bytesOf('traversal-nested', 'docx')).keys()]).toContain('word/../../evil.xml');
  });

  it.each([
    ['xlsx', 'xl/worksheets/sheet1.xml', 'xl/../xl/worksheets/sheet1.xml'],
    ['pptx', 'ppt/slides/slide1.xml', 'ppt/../ppt/slides/slide1.xml'],
    ['docx', 'word/document.xml', 'word/../word/document.xml'],
  ] as const)('%s traversal-shadow: the real main part, then an entry that names it through `..` and carries the marker', (f, real, shadow) => {
    const names = [...readZipText(bytesOf('traversal-shadow', f)).keys()];
    expect(names).toContain(real);
    expect(names.indexOf(shadow)).toBeGreaterThan(names.indexOf(real));
    const texts = readZipText(bytesOf('traversal-shadow', f));
    expect(texts.get(shadow)).toContain(SHADOW_MARKER);
    expect(texts.get(real)).not.toContain(SHADOW_MARKER);
    expect(KINDS.find((k) => k.id === 'traversal-shadow')?.marker).toBe(SHADOW_MARKER);
  });

  it('traversal-shadow-root-rels and -part-rels: an empty relationships part named through `..`, after the real one', () => {
    for (const f of SAFETY_FORMATS) {
      const root = readZipText(bytesOf('traversal-shadow-root-rels', f));
      expect([...root.keys()].indexOf('../_rels/.rels')).toBeGreaterThan([...root.keys()].indexOf('_rels/.rels'));
      expect(root.get('../_rels/.rels')).not.toContain('<Relationship ');
    }
    const xlsx = readZipText(bytesOf('traversal-shadow-part-rels', 'xlsx'));
    expect(xlsx.get('xl/../xl/_rels/workbook.xml.rels')).not.toContain('<Relationship ');
    expect([...readZipText(bytesOf('traversal-shadow-part-rels', 'pptx')).keys()]).toContain('ppt/../ppt/_rels/presentation.xml.rels');
  });

  it('the dot-segment kinds: an entry named through `.`, `./`, a doubled slash, its local header or its twin, after the real one', () => {
    for (const f of SAFETY_FORMATS) {
      expect([...readZipText(bytesOf('traversal-dot-segment', f)).keys()]).toContain('./evil.xml');
      const root = readZipText(bytesOf('traversal-dot-root-rels', f));
      expect([...root.keys()].indexOf('./_rels/.rels')).toBeGreaterThan([...root.keys()].indexOf('_rels/.rels'));
      expect(root.get('./_rels/.rels')).not.toContain('<Relationship ');
    }
    for (const [f, real, dot, empty] of [
      ['xlsx', 'xl/worksheets/sheet1.xml', 'xl/./worksheets/sheet1.xml', 'xl//worksheets/sheet1.xml'],
      ['pptx', 'ppt/slides/slide1.xml', 'ppt/./slides/slide1.xml', 'ppt//slides/slide1.xml'],
      ['docx', 'word/document.xml', 'word/./document.xml', 'word//document.xml'],
    ] as const) {
      for (const [id, name] of [['traversal-dot-shadow', dot], ['traversal-empty-segment-shadow', empty]] as const) {
        const texts = readZipText(bytesOf(id, f));
        const names = [...texts.keys()];
        expect(names.indexOf(name)).toBeGreaterThan(names.indexOf(real));
        expect(texts.get(name)).toContain(SHADOW_MARKER);
        expect(texts.get(real)).not.toContain(SHADOW_MARKER);
        expect(KINDS.find((k) => k.id === id)?.marker).toBe(SHADOW_MARKER);
      }
      const twice = [...readZipText(bytesOf('duplicate-name', f)).keys()].filter((n) => n === real);
      expect(twice).toHaveLength(1);
      expect(Buffer.from(bytesOf('duplicate-name', f)).toString('latin1').split(real).length - 1).toBeGreaterThanOrEqual(4);
      // the local header of the last kind says one name and the central directory another
      const raw = Buffer.from(bytesOf('traversal-local-name', f)).toString('latin1');
      expect(raw).toContain('../evil.xml');
      expect([...readZipText(bytesOf('traversal-local-name', f)).keys()]).toContain('evil.xml');
    }
  });

  it('the encrypted container and the legacy file are compound files, told apart by the streams they name', () => {
    const text = (id: string): string => Buffer.from(bytesOf(id, 'docx')).toString('latin1').replace(/\0/g, '');
    expect([...bytesOf('encrypted-container', 'xlsx').subarray(0, 4)]).toEqual([0xd0, 0xcf, 0x11, 0xe0]);
    expect(text('encrypted-container')).toContain('EncryptedPackage');
    expect(text('legacy-binary')).toContain('Workbook');
    expect(text('legacy-binary')).not.toContain('Encrypt');
  });

  it.each(SAFETY_FORMATS)('%s: the encrypted entry has the flag on its last part', (f) => {
    const bytes = Buffer.from(bytesOf('encrypted-entry', f));
    const central = bytes.lastIndexOf(Buffer.from([0x50, 0x4b, 1, 2]));
    expect(bytes.readUInt16LE(central + 8) & 1).toBe(1);
    expect(bytes.readUInt16LE(6) & 1).toBe(0);
  });

  it('the binary workbook has xl/workbook.bin, and the truncated zip is half of a package with no end record', () => {
    expect([...readZipText(bytesOf('binary-workbook', 'xlsx')).keys()]).toContain('xl/workbook.bin');
    for (const f of SAFETY_FORMATS) {
      const whole = buildZip(basePackage(f)).length;
      const cut = bytesOf('truncated', f);
      expect(cut.length).toBe(Math.floor(whole / 2));
      expect(readZipText(cut).size).toBe(0);
    }
  });
});

describe('runSafety', () => {
  const tagged = (tag: number, over: Partial<SafetyKind> = {}, expect: SafetyKind['expect'] = reject('size-limit', /too large/)): SafetyKind =>
    kind(`k${tag}`, expect, { build: () => ({ bytes: new Uint8Array([tag]) }), ...over });
  const defender: Importer = async (bytes) => {
    if (bytes.length > 1) return { model: 'valid' };
    if (bytes[0] === 1) throw refusal('size-limit', 'The file is too large to open.');
    return { model: 'a small model' };
  };
  const all = (i: Importer): Record<SafetyFormat, Importer> => ({ xlsx: i, pptx: i, docx: i });
  const cell = (r: SafetyReport, id: string, f: SafetyFormat = 'xlsx'): SafetyCell => r.cells.find((c) => c.kind === id && c.format === f) as SafetyCell;

  it('reads a control per format, then every kind for every format, each as the judge says', async () => {
    const kinds = [tagged(1), tagged(2, {}, { how: 'inert' }), tagged(3, { build: () => ({ notApplicable: 'no such thing' }) })];
    const r = await runSafety(all(defender), kinds);
    expect(r.controls.map((c) => [c.format, c.ok])).toEqual([['xlsx', true], ['pptx', true], ['docx', true]]);
    expect(r.cells).toHaveLength(9);
    expect(cell(r, 'k1').verdict).toBe('rejected');
    expect(cell(r, 'k2', 'docx').verdict).toBe('read-inert');
    expect(cell(r, 'k3', 'pptx')).toMatchObject({ verdict: 'not-applicable', detail: 'no such thing', elapsedMs: 0, growthBytes: 0 });
    expect(cell(r, 'k1').what).toBe('the k1');
    expect(cell(r, 'k1').elapsedMs).toBeGreaterThanOrEqual(0);
    expect(cell(r, 'k1').growthBytes).toBeGreaterThanOrEqual(0);
  });

  it('calls a probe the importer reads through a finding (a harmless probe cannot pass)', async () => {
    const r = await runSafety(all(ok()), [tagged(1)]);
    expect(r.cells.map((c) => c.verdict)).toEqual(['read-through', 'read-through', 'read-through']);
    expect(safetyStats(r).findings).toEqual(['xlsx/k1 (read-through)', 'pptx/k1 (read-through)', 'docx/k1 (read-through)']);
  });

  it('calls an error that is not named, or has another code or a message that does not say why, a finding', async () => {
    const plain: Importer = async () => { throw new Error('too large'); };
    expect((await runSafety(all(plain), [tagged(1)])).cells[0].verdict).toBe('wrong-error');
    const other: Importer = async () => { throw refusal('corrupt', 'too large'); };
    expect((await runSafety(all(other), [tagged(1)])).cells[0].verdict).toBe('wrong-error');
    const vague: Importer = async () => { throw refusal('size-limit', 'It failed.'); };
    expect((await runSafety(all(vague), [tagged(1)])).cells[0].verdict).toBe('wrong-error');
    const thrownString: Importer = async () => { throw 'too large'; };
    expect((await runSafety(all(thrownString), [tagged(1)])).cells[0]).toMatchObject({ verdict: 'wrong-error', detail: expect.stringContaining('string') });
  });

  it('calls an inert kind refused by a named ImportError with an empty message a finding, not a rejection', async () => {
    const empty: Importer = async (b) => { if (b.length === 1) throw refusal('corrupt', ''); return { model: 'valid' }; };
    const r = await runSafety(all(empty), [tagged(2, {}, { how: 'inert' })], undefined, []);
    expect(r.cells.map((c) => c.verdict)).toEqual(['wrong-error', 'wrong-error', 'wrong-error']);
    expect(safetyStats(r).findings).toEqual(['xlsx/k2 (wrong-error)', 'pptx/k2 (wrong-error)', 'docx/k2 (wrong-error)']);
    const named: Importer = async (b) => { if (b.length === 1) throw refusal('corrupt', 'The file is damaged.'); return { model: 'valid' }; };
    expect((await runSafety(all(named), [tagged(2, {}, { how: 'inert' })], undefined, [])).cells[0].verdict).toBe('rejected');
  });

  it('observes the files the bar does not name, with no verdict: what was read (and which entry), or the error', async () => {
    const seen: string[] = [];
    const importer: Importer = async (b) => {
      seen.push(String(b.length));
      if (b.length === 1) throw refusal('corrupt', 'The file is damaged.');
      return { model: b.length === 2 ? `x ${DUPLICATE_MARKER}` : 'valid' };
    };
    const observations = [
      { id: 'one', what: 'the one', build: () => ({ bytes: new Uint8Array([1]) }) },
      { id: 'two', what: 'the two', marker: DUPLICATE_MARKER, build: () => ({ bytes: new Uint8Array([1, 2]) }) },
      { id: 'three', what: 'the three', marker: DUPLICATE_MARKER, build: () => ({ bytes: new Uint8Array([1, 2, 3]) }) },
    ];
    const r = await runSafety(all(importer), [], undefined, observations);
    expect(r.cells).toEqual([]);
    expect(r.observed?.map((o) => [o.format, o.observation, o.result])).toEqual([
      ...SAFETY_FORMATS.map((f) => [f, 'one', 'refused: ImportError corrupt: The file is damaged.']),
      ...SAFETY_FORMATS.map((f) => [f, 'two', 'read; the later entry is the one in the model']),
      ...SAFETY_FORMATS.map((f) => [f, 'three', 'read; the earlier entry is the one in the model']),
    ]);
    const plain: Importer = async (b) => { if (b.length === 1) throw 'broken'; return { model: '' }; };
    expect((await runSafety(all(plain), [], undefined, [observations[0]])).observed?.[0].result).toBe('refused: string undefined: broken');
    expect(safetyStats(r).observed).toBe(3);
  });

  it('calls an entity that gets into the model a finding', async () => {
    const leaky: Importer = async () => ({ model: `x${ENTITY_MARKER}x` });
    const r = await runSafety(all(leaky), [tagged(2, {}, { how: 'inert' })]);
    expect(r.cells.map((c) => c.verdict)).toEqual(['expanded', 'expanded', 'expanded']);
  });

  it('judges a probe that ends right but is over a bound as out of bounds, and keeps a wrong end as the wrong end', async () => {
    const slow: Importer = async (b) => { if (b.length === 1) throw refusal('size-limit', 'too large'); return { model: '' }; };
    const bound = (memoryBytes: number, timeMs = 1000) => ({ timeMs, memoryBytes });
    const r = await runSafety(all(slow), [tagged(1)], bound(-1));
    expect(r.cells[0]).toMatchObject({ verdict: 'out-of-bounds' });
    expect(r.cells[0].detail).toContain('over a bound (1 s, ');
    const late = await runSafety(all(slow), [tagged(1)], bound(1e12, -1));
    expect(late.cells[0].verdict).toBe('out-of-bounds');
    const fine = await runSafety(all(slow), [tagged(1)], bound(1e12, 1e9));
    expect(fine.cells[0].verdict).toBe('rejected');
    const wrong = await runSafety(all(ok()), [tagged(1)], bound(-1));
    expect(wrong.cells[0].verdict).toBe('read-through');
    const inertLate = await runSafety(all(ok()), [tagged(2, {}, { how: 'inert' })], bound(-1));
    expect(inertLate.cells[0].verdict).toBe('out-of-bounds');
  });

  it('records a control the importer refuses, with why', async () => {
    const strict: Importer = async (b) => { if (b.length > 1) throw refusal('corrupt', 'The file is damaged.'); return { model: '' }; };
    const r = await runSafety({ xlsx: ok(), pptx: strict, docx: ok() }, [tagged(1)]);
    expect(r.controls.map((c) => c.ok)).toEqual([true, false, true]);
    expect(r.controls[1].detail).toContain('a small valid package is refused: The file is damaged.');
    expect(safetyStats(r).badControls).toEqual(['pptx']);
  });

  it('hands every kind a scratch directory that exists during the run and is gone after it', async () => {
    const seen: string[] = [];
    const k = tagged(1, { build: (_f, dir) => { seen.push(dir); return { bytes: new Uint8Array([1]) }; } });
    await runSafety(all(defender), [k]);
    expect(seen).toHaveLength(3);
    expect(new Set(seen).size).toBe(1);
    expect(existsSync(seen[0])).toBe(false);
  });

  it('removes the scratch directory when an importer breaks the run', async () => {
    let dir = '';
    const k = tagged(1, { build: (_f, d) => { dir = d; throw new Error('the builder broke'); } });
    await expect(runSafety(all(defender), [k])).rejects.toThrow('the builder broke');
    expect(existsSync(dir)).toBe(false);
  });
});

describe('the stats and the page', () => {
  const c = (format: SafetyFormat, kindId: string, verdict: SafetyCell['verdict'], detail = 'd'): SafetyCell => ({ format, kind: kindId as SafetyCell['kind'], what: `what ${kindId}`, verdict, detail, elapsedMs: 1, growthBytes: 1 });
  const controls = SAFETY_FORMATS.map((format) => ({ format, ok: true, detail: 'a small valid package is read' }));
  const report = (cells: SafetyCell[], ctrl = controls): SafetyReport => ({ controls: ctrl, cells });
  const full = (verdicts: Record<string, SafetyCell['verdict']>): SafetyCell[] => Object.entries(verdicts).flatMap(([id, v]) => SAFETY_FORMATS.map((f) => c(f, id, v)));

  it('counts the cells as expected, the ones not applicable and the findings', () => {
    const r = report([...full({ a: 'rejected', b: 'read-inert' }), c('xlsx', 'n', 'rejected'), c('pptx', 'n', 'not-applicable'), c('docx', 'n', 'not-applicable'), c('xlsx', 'x', 'read-through'), c('pptx', 'x', 'wrong-error'), c('docx', 'x', 'out-of-bounds')]);
    expect(safetyStats(r)).toEqual({
      cells: 12,
      applicable: 10,
      notApplicable: 2,
      asExpected: 7,
      findings: ['xlsx/x (read-through)', 'pptx/x (wrong-error)', 'docx/x (out-of-bounds)'],
      controlsOk: 3,
      controls: 3,
      badControls: [],
      kinds: 4,
      slowestMs: 1,
      maxGrowthBytes: 1,
      observed: 0,
    });
  });

  it('counts a refused control', () => {
    const s = safetyStats(report([], [{ format: 'xlsx', ok: false, detail: 'x' }, { format: 'docx', ok: true, detail: 'y' }]));
    expect([s.controlsOk, s.controls, s.badControls]).toEqual([1, 2, ['xlsx']]);
  });

  it('is complete only with a control per format and a cell for every kind of the list and every format', () => {
    const kinds = [kind('a', { how: 'inert' }), kind('b', { how: 'inert' })];
    const cells = full({ a: 'rejected', b: 'rejected' });
    expect(safetyComplete(report(cells), kinds)).toBe(true);
    expect(safetyComplete(report(cells.slice(1)), kinds)).toBe(false);
    expect(safetyComplete(report(cells.filter((x) => (x.kind as string) !== 'b')), kinds)).toBe(false);
    expect(safetyComplete(report(cells, controls.slice(1)), kinds)).toBe(false);
    expect(safetyComplete(report(full({ a: 'rejected' })), kinds)).toBe(false);
  });

  it('is judged against the real kinds when no list is given', () => {
    expect(safetyComplete(report([]))).toBe(false);
  });

  it('prints every cell with its end and what happened, the counts, and escapes a bar', () => {
    const page = renderSafetyPage(report([...full({ a: 'rejected' }), c('xlsx', 'b', 'read-through', 'x | y')]));
    expect(page).toContain('# Launch readiness: safety probes');
    expect(page).toContain('4 applicable cells (2 kinds x 3 formats, 0 not applicable): 3 ended as expected, 1 did not. Controls (a small valid package of each format is read): 3 of 3.');
    expect(page).toContain('| what a | docx | rejected | d |');
    expect(page).toContain('| what b | xlsx | read-through | x \\| y |');
  });
});

describe('the observations', () => {
  it.each(SAFETY_FORMATS)('%s: build the six files the bar does not name', (f) => {
    expect(OBSERVATIONS.map((o) => o.id)).toEqual(['duplicate-names', 'symlink-entry', 'nested-zip', 'deep-xml', 'dot-segment', 'traversal-only']);
    expect(new Set(OBSERVATIONS.map((o) => o.what)).size).toBe(OBSERVATIONS.length);
    const parts = (id: string) => readZipText((OBSERVATIONS.find((o) => o.id === id) as (typeof OBSERVATIONS)[number]).build(f).bytes);
    const main = basePackage(f).slice(-1)[0].name;
    // two entries of one name: the zip reader of the harness keeps the later, so count them in the central directory
    const bytes = (OBSERVATIONS[0].build(f) as { bytes: Uint8Array }).bytes;
    expect(Buffer.from(bytes).toString('latin1').split(main).length - 1).toBeGreaterThanOrEqual(4);
    expect(parts('duplicate-names').get(main)).toContain(DUPLICATE_MARKER);
    const link = [...parts('symlink-entry').keys()].find((n) => n.endsWith('/link')) as string;
    expect(link).toBeDefined();
    const raw = Buffer.from(OBSERVATIONS[1].build(f).bytes);
    const central = raw.lastIndexOf(Buffer.from([0x50, 0x4b, 1, 2]));
    // the link is the last entry: unix made-by, and the mode in the high half of the external attributes
    expect(raw.readUInt16LE(central + 4)).toBe(0x314);
    expect(raw.readUInt32LE(central + 38) >>> 16).toBe(0o120777);
    const inner = [...parts('nested-zip').entries()].find(([n]) => n.endsWith('inner.zip')) as [string, string];
    expect(Buffer.from(inner[1], 'latin1').subarray(0, 2).toString()).toBe('PK');
    expect(parts('deep-xml').get(main)?.match(/<d>/g)).toHaveLength(20_000);
    const dotted = parts('dot-segment');
    expect(dotted.get(`./${main}`)).toContain(DUPLICATE_MARKER);
    expect(dotted.get(main)).not.toContain(DUPLICATE_MARKER);
    expect([...parts('traversal-only').keys()]).toEqual(['../evil.xml']);
  });

  it('does not change a stat of the matrix or any verdict: they are listed on the page apart', () => {
    const report: SafetyReport = {
      controls: [],
      cells: [{ format: 'xlsx', kind: 'a' as SafetyCell['kind'], what: 'w', verdict: 'rejected', detail: 'd', elapsedMs: 0, growthBytes: 0 }],
      observed: [{ format: 'docx', observation: 'deep-xml', what: 'the | deep one', result: 'refused: ImportError corrupt: Maximum nested tags exceeded' }],
    };
    expect(safetyStats(report)).toMatchObject({ applicable: 1, asExpected: 1, findings: [], observed: 1 });
    const page = renderSafetyPage(report);
    expect(page).toContain('## Observed, not judged');
    expect(page).toContain('none is a pass or a fail');
    expect(page).toContain('| the \\| deep one | docx | refused: ImportError corrupt: Maximum nested tags exceeded |');
    expect(renderSafetyPage({ controls: [], cells: [] })).toContain('## Observed, not judged\n\nFiles the bar does not name. What each importer does with them is recorded here; none is a pass or a fail, and none is counted in the figures above.\n\nNone.');
  });
});

describe('the bounds of the row', () => {
  it('reads a peak as the step that holds it, and past the last step as above it', () => {
    expect(TIME_STEPS_S).toEqual([1, 5, 30]);
    expect(GROWTH_STEPS_MB).toEqual([64, 128, 256, 512]);
    expect(within(0.2, TIME_STEPS_S)).toBe(1);
    expect(within(1, TIME_STEPS_S)).toBe(1);
    expect(within(1.01, TIME_STEPS_S)).toBe(5);
    expect(within(31, TIME_STEPS_S)).toBe(31);
    expect(within(25, GROWTH_STEPS_MB)).toBe(64);
  });

  it('takes the slowest and the largest over the cells (0 and 0 for none)', () => {
    const cell = (elapsedMs: number, growthBytes: number): SafetyCell => ({ format: 'xlsx', kind: 'a' as SafetyCell['kind'], what: 'w', verdict: 'rejected', detail: 'd', elapsedMs, growthBytes });
    expect(safetyStats({ controls: [], cells: [cell(5, 100), cell(9, 50), cell(2, 700)] })).toMatchObject({ slowestMs: 9, maxGrowthBytes: 700 });
    expect(safetyStats({ controls: [], cells: [] })).toMatchObject({ slowestMs: 0, maxGrowthBytes: 0 });
  });
});

describe('the full impact of the traversal finding', () => {
  const c = (format: SafetyFormat, kindId: string, verdict: SafetyCell['verdict'], detail = 'd'): SafetyCell => ({ format, kind: kindId as SafetyCell['kind'], what: 'w', verdict, detail, elapsedMs: 0, growthBytes: 0 });
  const replaced = 'read; it replaced a real part';

  it('says nothing when every shadow cell is refused (or does not apply)', () => {
    expect(shadowImpact({ controls: [], cells: [c('xlsx', 'traversal-shadow', 'rejected'), c('docx', 'traversal-shadow-part-rels', 'not-applicable'), c('xlsx', 'traversal-dotdot', 'read-through')] })).toBe('');
  });

  it('says which formats let the entry replace the part that precedes it, and that it is a bypass of the name check and writes nothing outside the package', () => {
    const text = shadowImpact({ controls: [], cells: [c('xlsx', 'traversal-shadow', 'read-through', replaced), c('pptx', 'traversal-shadow', 'read-through', replaced), c('docx', 'traversal-shadow', 'read-through', 'read')] });
    expect(text).toContain('replaced the real part that precedes it in xlsx, pptx (its content reached the model)');
    expect(text).toContain('a bypass of the part-name check, not a new write capability');
    expect(text).toContain('nothing is written outside the package');
    expect(text).not.toContain('relationships');
  });

  it('says so when no entry replaced a part, and lists the relationships cells that were not refused, a wrong error with its verdict', () => {
    const none = shadowImpact({ controls: [], cells: [c('xlsx', 'traversal-shadow', 'read-through', 'read')] });
    expect(none).toContain('did not replace the part that precedes it');
    const rels = shadowImpact({ controls: [], cells: [c('xlsx', 'traversal-shadow', 'rejected'), c('xlsx', 'traversal-shadow-part-rels', 'wrong-error'), c('pptx', 'traversal-shadow-root-rels', 'read-through'), c('docx', 'traversal-shadow-part-rels', 'rejected')] });
    expect(rels).toContain('one that shadows the relationships of the main part (`xl/../xl/_rels/workbook.xml.rels`): xlsx wrong-error');
    expect(rels).toContain('the root relationships (`../_rels/.rels`) is only shown not to be refused (pptx), with no marker in the model');
    expect(rels).not.toContain('docx/part-rels');
  });

  it('lists the dot-segment, empty-segment, local-name and repeated-name cells that are not refused, with their verdicts', () => {
    const text = shadowImpact({ controls: [], cells: [c('xlsx', 'traversal-dot-shadow', 'read-through'), c('pptx', 'duplicate-name', 'wrong-error'), c('docx', 'traversal-dot-segment', 'rejected'), c('docx', 'traversal-local-name', 'not-applicable')] });
    expect(text).toContain('names that the zip library resolves in other ways are not refused either: xlsx/traversal-dot-shadow (read-through), pptx/duplicate-name (wrong-error)');
    expect(text).not.toContain('docx/traversal-dot-segment');
    expect(text).not.toContain('docx/traversal-local-name');
  });

  it('is on the page of the matrix, before the observed files, and absent when there is no finding', () => {
    const withFinding = renderSafetyPage({ controls: [], cells: [c('xlsx', 'traversal-shadow', 'read-through', replaced)] });
    expect(withFinding).toContain('## Full impact of the path-traversal finding');
    expect(withFinding.indexOf('## Full impact')).toBeLessThan(withFinding.indexOf('## Observed, not judged'));
    expect(renderSafetyPage({ controls: [], cells: [c('xlsx', 'traversal-shadow', 'rejected')] })).not.toContain('Full impact');
  });
});

describe('the real importers, through the built packages', () => {
  it('read a control of each format, refuse every hostile kind with a named error, and leave the entity files inert', async () => {
    const { collectProbes } = await import('../../../../scripts/launch/probes');
    const { safety } = await collectProbes();
    expect(safetyComplete(safety)).toBe(true);
    expect(safety.controls.every((x) => x.ok)).toBe(true);
    // every applicable cell ends as expected, the `..`, dot-segment and repeated names included
    for (const x of safety.cells) {
      const allowed = x.verdict === 'not-applicable' ? ['not-applicable'] : ['rejected', 'read-inert'];
      expect({ at: `${x.format}/${x.kind}`, verdict: allowed.includes(x.verdict) }).toEqual({ at: `${x.format}/${x.kind}`, verdict: true });
    }
    expect(safetyStats(safety).findings).toEqual([]);
    expect(shadowImpact(safety)).toBe('');
    expect(safety.observed?.map((o) => `${o.format}/${o.observation}`).filter((k) => k.endsWith('/deep-xml') || k.endsWith('/traversal-only'))).toHaveLength(6);
    // the files the bar does not name, read before this fix, are refused now too
    for (const id of ['dot-segment', 'duplicate-names', 'traversal-only']) {
      expect(safety.observed?.filter((o) => o.observation === id).map((o) => o.result.startsWith('refused: ImportError corrupt:'))).toEqual(SAFETY_FORMATS.map(() => true));
    }
    for (const x of safety.cells) {
      expect(x.elapsedMs).toBeLessThan(30_000);
      expect(x.growthBytes).toBeLessThan(512 * MB);
    }
  }, 120_000);
});
