import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import {
  DUPLICATE_MARKER,
  ENTITY_MARKER,
  KINDS,
  OBSERVATIONS,
  SHADOW_MARKER,
  MEMORY_BOUND_BYTES,
  SLACK_BYTES,
  MODEL_BOUND_CHARS,
  SAFETY_FORMATS,
  basePackage,
  judge,
  renderSafetyPage,
  runSafety,
  safetyComplete,
  safetyStats,
  shadowImpact,
  memoryTable,
  limitCoverage,
  coverageSection,
  BUDGET_TIME_BOUND_MS,
  TIME_BOUND_MS,
  isExpected,
  unknownLimits,
  type IsolatedRun,
  peakRssBytes,
  resetPeakRss,
  type Importer,
  type SafetyCell,
  type SafetyRuntime,
  type ShippedLimits,
  type SafetyFormat,
  type SafetyKind,
  type SafetyReport,
} from '../../../../scripts/launch/safety';
import { buildZip, readZipText } from '../../../../scripts/launch/probe-zip';
import { PROBES_TIMEOUT_MS } from '../../../../scripts/launch/scoreboard';
import { SHIPPED, TINY } from '../test-support/launch-limits';

const MB = 1024 * 1024;
/** The shipped limits as the real run reads them (the real-importers test below holds the run's own to these). */
const LIMITS: ShippedLimits = { maxPackageBytes: 100 * MB, maxEntries: 20_000, maxTotalBytes: 1024 * MB, maxPartBytes: 500 * MB, maxXmlPartBytes: 256 * MB, maxRatio: 200, ratioFloorBytes: 16 * MB };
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
    return k.build(format, dir, LIMITS);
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

  const HOSTILE = [
    'bomb-ratio', 'bomb-forged-header', 'bomb-total', 'too-many-entries', 'entity-bomb', 'external-entity', 'traversal-dotdot', 'traversal-nested',
    'traversal-shadow', 'traversal-shadow-root-rels', 'traversal-shadow-part-rels', 'traversal-dot-segment', 'traversal-dot-shadow', 'traversal-dot-root-rels', 'traversal-empty-segment-shadow', 'traversal-local-name', 'duplicate-name', 'bomb-part-size', 'bomb-xml-part-size', 'oversized-package', 'entries-at-limit',
    'overlong-dotdot-shadow-node', 'overlong-dotdot-shadow-browser', 'overlong-duplicate-name-node', 'overlong-duplicate-name-browser', 'overlong-letter-duplicate-node', 'overlong-letter-duplicate-browser', 'overlong-non-ascii-node', 'overlong-non-ascii-browser', 'absolute-path', 'drive-letter', 'backslash', 'encrypted-container', 'encrypted-entry', 'legacy-binary', 'binary-workbook', 'truncated',
  ];
  /** The limits of the XLSX reader that are not the safe zip's: one reader-budget kind each. */
  const READER_LIMITS = [
    'maxTotalCells', 'maxScannedElements', 'maxSheets', 'maxRows', 'maxColumns', 'maxRanges', 'maxExtensionChars', 'maxSheetFormulaChars', 'maxFormulaChars', 'maxPartElements', 'maxRelationships',
    'maxComments', 'maxCommentChars', 'maxFilterItems', 'maxCfRules', 'maxCfRanges', 'maxCfRawChars', 'maxDvRules', 'maxDvRanges', 'maxOpaquePartBytes', 'maxOpaqueTotalBytes', 'maxOpaqueParts',
    'maxObjects', 'maxImages', 'maxImageBytes', 'maxImageTotalBytes', 'maxImagePixels', 'maxImageTotalPixels',
  ];

  it('are the thirty-seven hostile kinds of the matrix, then a reader-budget kind for each of the twenty-eight limits of the XLSX reader, each with a name, a description and an expectation', () => {
    expect(KINDS.map((k) => k.id)).toEqual([...HOSTILE, ...READER_LIMITS.map((l) => `budget-${l}`)]);
    expect(new Set(KINDS.map((k) => k.what)).size).toBe(KINDS.length);
    expect(KINDS.filter((k) => k.expect.how === 'inert').map((k) => k.id)).toEqual(['entity-bomb', 'external-entity']);
    expect(KINDS.filter((k) => k.expect.how === 'accept').map((k) => k.id)).toEqual(['entries-at-limit']);
    expect(KINDS.filter((k) => k.expect.how === 'cut').map((k) => k.id)).toEqual(READER_LIMITS.map((l) => `budget-${l}`));
    expect(KINDS.filter((k) => k.decode === 'browser').map((k) => k.id.replace(/-browser$/, ''))).toEqual(KINDS.filter((k) => k.id.endsWith('-node')).map((k) => k.id.replace(/-node$/, '')));
    // a reader budget runs in a process of its own and names the one limit it exceeds
    for (const l of READER_LIMITS) expect(KINDS.find((k) => k.id === `budget-${l}`)).toMatchObject({ isolated: true, limits: [l] });
    expect(KINDS.filter((k) => !k.id.startsWith('budget-')).some((k) => k.isolated === true)).toBe(false);
  });

  it('apply to every format but the binary workbook, which only a workbook has, and the relationships of a main part a document has not', () => {
    for (const k of KINDS.filter((x) => !x.id.startsWith('budget-'))) {
      for (const f of SAFETY_FORMATS) {
        const b = k.build(f, scratch(), LIMITS);
        if (k.id === 'binary-workbook' && f !== 'xlsx') expect(b).toEqual({ notApplicable: expect.stringContaining('exists for workbooks only') });
        else if (k.id === 'traversal-shadow-part-rels' && f === 'docx') expect(b).toEqual({ notApplicable: expect.stringContaining('no relationships part besides the root one') });
        else expect(b).toEqual({ bytes: expect.any(Uint8Array) });
      }
    }
  });

  it('the reader-budget kinds apply to a workbook only (the other importers do not read the limits), and need the shipped limits to build the package', () => {
    for (const k of KINDS.filter((x) => x.id.startsWith('budget-'))) {
      for (const f of ['pptx', 'docx'] as const) expect(k.build(f, scratch(), SHIPPED)).toEqual({ notApplicable: expect.stringContaining('XLSX only') });
      expect(k.build('xlsx', scratch(), undefined)).toEqual({ notApplicable: 'the shipped limits were not given' });
    }
    const small = (KINDS.find((x) => x.id === 'budget-maxSheets') as SafetyKind).build('xlsx', scratch(), TINY) as { bytes: Uint8Array };
    expect([...readZipText(small.bytes).keys()].filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))).toHaveLength(TINY.maxSheets + 1);
  });

  it('derive the memory bound of a reader budget from the limit, the weight of one unit of it and the times that is allowed, with the allowance for the runtime', () => {
    const bound = (id: string) => (KINDS.find((k) => k.id === id)?.memory as NonNullable<SafetyKind['memory']>)(SHIPPED);
    expect(bound('budget-maxTotalCells')).toEqual({
      bytes: 5_000_000 * 512 + SLACK_BYTES,
      basis: '5000000 cells at 512 bytes for each (BYTES_PER_CELL of the importer, the cost its memory budget option turns into a cell limit), plus 32 MB for the runtime',
    });
    expect(bound('budget-maxScannedElements')).toEqual({
      bytes: 16_777_216 * 8 * 4 + SLACK_BYTES,
      basis: '16777216 elements at 8 bytes for each (what an element takes in the text of this file, which the scan reads whole), 4 times that for the part being read and the allocator, plus 32 MB for the runtime',
    });
    // a picture is never decoded: nothing for a pixel, only the allowance for the runtime
    expect(bound('budget-maxImagePixels').bytes).toBe(SLACK_BYTES);
    expect(bound('budget-maxComments').bytes).toBe(100_000 * 600 * 4 + SLACK_BYTES);
    // the bound moves with the limit
    expect(((KINDS.find((k) => k.id === 'budget-maxComments') as SafetyKind).memory as NonNullable<SafetyKind['memory']>)({ ...SHIPPED, maxComments: 10 }).bytes).toBe(10 * 600 * 4 + SLACK_BYTES);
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
    expect(cell(r, 'k3', 'pptx')).toMatchObject({ verdict: 'not-applicable', detail: 'no such thing', elapsedMs: 0, growthBytes: 0, allowedBytes: 0, basis: '' });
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
    expect(r.cells[0].detail).toMatch(/over a bound: memory growth [\d.]+ MB over 0 MB$/);
    expect(r.cells[0].detail).not.toContain('time');
    const late = await runSafety(all(slow), [tagged(1)], bound(1e12, -1));
    expect(late.cells[0].verdict).toBe('out-of-bounds');
    expect(late.cells[0].detail).toMatch(/over a bound: time \d+ ms over -1 ms$/);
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
  const c = (format: SafetyFormat, kindId: string, verdict: SafetyCell['verdict'], detail = 'd'): SafetyCell => ({ format, kind: kindId as SafetyCell['kind'], what: `what ${kindId}`, verdict, detail, elapsedMs: 1, growthBytes: 1, allowedBytes: 0, basis: '' });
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
  it.each(SAFETY_FORMATS)('%s: build the four files the bar does not name (the repeated name and the dot segment are judged kinds now)', (f) => {
    expect(OBSERVATIONS.map((o) => o.id)).toEqual(['symlink-entry', 'nested-zip', 'deep-xml', 'traversal-only']);
    expect(new Set(OBSERVATIONS.map((o) => o.what)).size).toBe(OBSERVATIONS.length);
    const parts = (id: string) => readZipText((OBSERVATIONS.find((o) => o.id === id) as (typeof OBSERVATIONS)[number]).build(f).bytes);
    const main = basePackage(f).slice(-1)[0].name;
    const link = [...parts('symlink-entry').keys()].find((n) => n.endsWith('/link')) as string;
    expect(link).toBeDefined();
    const raw = Buffer.from(OBSERVATIONS[0].build(f).bytes);
    const central = raw.lastIndexOf(Buffer.from([0x50, 0x4b, 1, 2]));
    // the link is the last entry: unix made-by, and the mode in the high half of the external attributes
    expect(raw.readUInt16LE(central + 4)).toBe(0x314);
    expect(raw.readUInt32LE(central + 38) >>> 16).toBe(0o120777);
    const inner = [...parts('nested-zip').entries()].find(([n]) => n.endsWith('inner.zip')) as [string, string];
    expect(Buffer.from(inner[1], 'latin1').subarray(0, 2).toString()).toBe('PK');
    expect(parts('deep-xml').get(main)?.match(/<d>/g)).toHaveLength(20_000);
    expect([...parts('traversal-only').keys()]).toEqual(['../evil.xml']);
  });

  it('does not change a stat of the matrix or any verdict: they are listed on the page apart', () => {
    const report: SafetyReport = {
      controls: [],
      cells: [{ format: 'xlsx', kind: 'a' as SafetyCell['kind'], what: 'w', verdict: 'rejected', detail: 'd', elapsedMs: 0, growthBytes: 0, allowedBytes: 0, basis: '' }],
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
  it('holds a probe that exceeds no limit to a small constant and gives the derived bounds a stated allowance for the runtime', () => {
    expect(MEMORY_BOUND_BYTES).toBe(64 * MB);
    expect(SLACK_BYTES).toBe(32 * MB);
  });

  it('takes the slowest and the largest over the cells (0 and 0 for none)', () => {
    const cell = (elapsedMs: number, growthBytes: number): SafetyCell => ({ format: 'xlsx', kind: 'a' as SafetyCell['kind'], what: 'w', verdict: 'rejected', detail: 'd', elapsedMs, growthBytes, allowedBytes: 0, basis: '' });
    expect(safetyStats({ controls: [], cells: [cell(5, 100), cell(9, 50), cell(2, 700)] })).toMatchObject({ slowestMs: 9, maxGrowthBytes: 700 });
    expect(safetyStats({ controls: [], cells: [] })).toMatchObject({ slowestMs: 0, maxGrowthBytes: 0 });
  });
});

describe('the full impact of the traversal finding', () => {
  const c = (format: SafetyFormat, kindId: string, verdict: SafetyCell['verdict'], detail = 'd'): SafetyCell => ({ format, kind: kindId as SafetyCell['kind'], what: 'w', verdict, detail, elapsedMs: 0, growthBytes: 0, allowedBytes: 0, basis: '' });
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
  // The whole matrix, in this process (the hostile files) and in a child process each (the twenty-eight reader budgets). It is held to the bound the scoreboard gives the same
  // matrix in its own child (past it the row reads not measured) and a minute more; each budget probe has a bound of its own besides (a process that does not finish is an end,
  // not a wait), so a hang is a failure of that probe, not a quiet extension of this one. Unloaded it takes about two minutes (the review of #326 measured the matrix at about 120 s
  // on a quiet box, and the scoreboard step at 62 s on Node 22 and 87 s on Node 24 on the CI runner); the bound is for a loaded machine.
  const REAL_RUN_TIMEOUT_MS = PROBES_TIMEOUT_MS + 60_000;

  it('read a control of each format, refuse every hostile kind with a named error, cut every reader budget as documented, and leave the entity files inert', async () => {
    const { collectProbes } = await import('../../../../scripts/launch/probes');
    const { safety } = await collectProbes();
    expect(safetyComplete(safety)).toBe(true);
    expect(safety.controls.every((x) => x.ok)).toBe(true);
    // every applicable cell ends as expected, the `..`, dot-segment and repeated names included, and every reader budget is cut (not refused, not read through)
    for (const x of safety.cells) {
      const allowed = x.verdict === 'not-applicable' ? ['not-applicable'] : x.kind.startsWith('budget-') ? ['cut'] : ['rejected', 'read-inert'];
      expect({ at: `${x.format}/${x.kind}`, verdict: allowed.includes(x.verdict), detail: x.detail }).toEqual({ at: `${x.format}/${x.kind}`, verdict: true, detail: x.detail });
    }
    expect(safetyStats(safety).findings).toEqual([]);
    expect(shadowImpact(safety)).toBe('');
    expect(safety.observed?.map((o) => o.observation)).toEqual(['symlink-entry', 'symlink-entry', 'symlink-entry', 'nested-zip', 'nested-zip', 'nested-zip', 'deep-xml', 'deep-xml', 'deep-xml', 'traversal-only', 'traversal-only', 'traversal-only']);
    // the file the bar does not name, read before this fix, is refused now too
    expect(safety.observed?.filter((o) => o.observation === 'traversal-only').map((o) => o.result.startsWith('refused: ImportError corrupt:'))).toEqual(SAFETY_FORMATS.map(() => true));
    // the run was given the shipped limits of the built importers (the fixture of this file is held to them) and every bound is from them
    expect(safety.limits).toMatchObject(LIMITS);
    expect(safety.limits).toEqual(SHIPPED);
    expect(safety.cells.filter((x) => x.verdict !== 'not-applicable').every((x) => x.allowedBytes > 0 && x.basis !== '')).toBe(true);
    for (const x of safety.cells) {
      expect(x.elapsedMs).toBeLessThan(x.kind.startsWith('budget-') ? BUDGET_TIME_BOUND_MS : TIME_BOUND_MS);
      expect(x.growthBytes).toBeLessThanOrEqual(x.allowedBytes);
    }
    // the limits are the built importers' whole list, and every one is probed: the row reads met by itself when the last one is, and a limit added to the importers is unprobed until a kind names it
    const { DEFAULT_IMPORT_LIMITS } = await import('@b32nio/spindle-io/xlsx');
    const covered = limitCoverage(safety);
    expect(covered.total).toBe(Object.keys(DEFAULT_IMPORT_LIMITS).length);
    expect([...covered.probed, ...covered.unprobed].sort()).toEqual(Object.keys(DEFAULT_IMPORT_LIMITS).sort());
    expect(covered.unprobed).toEqual([]);
    expect(covered.failing).toEqual([]);
    expect(unknownLimits(KINDS, safety.limits as ShippedLimits)).toEqual([]);
    // the overlong kinds were run in both decode paths: the cells of the browser path exist and end as expected
    for (const id of ['overlong-dotdot-shadow', 'overlong-duplicate-name', 'overlong-letter-duplicate', 'overlong-non-ascii']) {
      for (const decoder of ['node', 'browser']) expect(safety.cells.filter((x) => x.kind === `${id}-${decoder}`).map((x) => x.verdict)).toEqual(['rejected', 'rejected', 'rejected']);
    }
    // a reader budget is the reader's own: the workbook is cut, and the presentation and document importers do not read it
    for (const l of Object.keys(DEFAULT_IMPORT_LIMITS).filter((n) => !LIMIT_NAMES_OF_THE_SAFE_ZIP.includes(n))) {
      expect(safety.cells.filter((x) => x.kind === `budget-${l}`).map((x) => [x.format, x.verdict])).toEqual([['xlsx', 'cut'], ['pptx', 'not-applicable'], ['docx', 'not-applicable']]);
    }
  }, REAL_RUN_TIMEOUT_MS);

  it('the presentation and document importers do not read a limit of the XLSX reader (so a reader budget has no cell for them)', () => {
    const named = KINDS.filter((k) => k.id.startsWith('budget-')).flatMap((k) => k.limits ?? []);
    expect(named).toHaveLength(28);
    const sources = (dir: string): string[] =>
      readdirSync(dir, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? sources(path.join(dir, e.name)) : /\.ts$/.test(e.name) && !/\.test\.ts$/.test(e.name) ? [path.join(dir, e.name)] : []));
    const io = path.resolve(__dirname, '../../../io/src');
    for (const importer of ['pptx', 'docx']) {
      const files = sources(path.join(io, importer));
      expect(files.length).toBeGreaterThan(10);
      for (const file of files) {
        const text = readFileSync(file, 'utf8');
        expect({ file: path.relative(io, file), reads: named.filter((l) => new RegExp(`\\b${l}\\b`).test(text)) }).toEqual({ file: path.relative(io, file), reads: [] });
      }
    }
  });
});

/** The limits of the safe zip, which every importer honours (the others are the XLSX reader's own). */
const LIMIT_NAMES_OF_THE_SAFE_ZIP = ['maxPackageBytes', 'maxEntries', 'maxTotalBytes', 'maxPartBytes', 'maxXmlPartBytes', 'maxRatio', 'ratioFloorBytes'];

describe('the kinds that sit at or past a shipped limit, and the overlong names', () => {
  const kindOf = (id: string) => KINDS.find((k) => k.id === id) as SafetyKind;
  const bytesOf = (id: string, f: SafetyFormat, limits: ShippedLimits | undefined = LIMITS): Uint8Array => {
    const b = kindOf(id).build(f, '', limits);
    if (!('bytes' in b)) throw new Error(b.notApplicable);
    return b.bytes;
  };
  /** The sizes the central directory declares, by the name's bytes as latin1. */
  const declared = (bytes: Uint8Array): Map<string, number> => {
    const buf = Buffer.from(bytes);
    const out = new Map<string, number>();
    let at = buf.readUInt32LE(buf.length - 22 + 16);
    for (let i = buf.readUInt16LE(buf.length - 22 + 10); i > 0; i--) {
      const n = buf.readUInt16LE(at + 28);
      out.set(buf.toString('latin1', at + 46, at + 46 + n), buf.readUInt32LE(at + 24));
      at += 46 + n + buf.readUInt16LE(at + 30) + buf.readUInt16LE(at + 32);
    }
    return out;
  };

  it.each(['bomb-part-size', 'bomb-xml-part-size', 'oversized-package', 'entries-at-limit'])('%s needs the shipped limits and says so without them', (id) => {
    for (const f of SAFETY_FORMATS) expect(kindOf(id).build(f, '', undefined)).toEqual({ notApplicable: 'the shipped limits were not given' });
  });

  it.each(SAFETY_FORMATS)('%s: build a part that declares more than the part limit, an XML part that declares more than the XML limit, and a file one byte over the package limit', (f) => {
    const part = declared(bytesOf('bomb-part-size', f));
    expect(Math.max(...part.values())).toBe(LIMITS.maxPartBytes + 100 * MB);
    const xml = declared(bytesOf('bomb-xml-part-size', f));
    expect([...xml].filter(([name]) => name.endsWith('/big.xml')).map(([, size]) => size)).toEqual([LIMITS.maxXmlPartBytes + 40 * MB]);
    const big = bytesOf('oversized-package', f);
    expect(big.length).toBe(LIMITS.maxPackageBytes + 1);
    expect([...big.slice(0, 4)]).toEqual([0x50, 0x4b, 3, 4]);
    expect(Buffer.from(bytesOf('entries-at-limit', f)).readUInt16LE(Buffer.from(bytesOf('entries-at-limit', f)).length - 22 + 10)).toBe(LIMITS.maxEntries);
  });

  it('derive each memory bound from the shipped limit the kind tests, with a stated allowance for the runtime', () => {
    const bound = (id: string) => (kindOf(id).memory as NonNullable<SafetyKind['memory']>)(LIMITS);
    expect(bound('bomb-ratio')).toEqual({ bytes: 16 * MB + SLACK_BYTES, basis: "the ratio floor (16 MB, under which a part's ratio is not judged), plus 32 MB for the runtime" });
    expect(bound('bomb-forged-header')).toEqual({ bytes: MB + SLACK_BYTES, basis: 'the size the header declares (1 MB), which the streaming guard enforces, plus 32 MB for the runtime' });
    expect(bound('bomb-total')).toEqual({ bytes: 64 * MB + SLACK_BYTES, basis: '1/16 of the total size limit (1024 MB), plus 32 MB for the runtime' });
    expect(bound('bomb-part-size').bytes).toBe((500 / 16) * MB + SLACK_BYTES);
    expect(bound('bomb-xml-part-size')).toEqual({ bytes: 16 * MB + SLACK_BYTES, basis: '1/16 of the XML part size limit (256 MB), plus 32 MB for the runtime' });
    expect(bound('oversized-package')).toEqual({ bytes: SLACK_BYTES, basis: 'nothing beyond the 100 MB file itself, which is built before the probe, plus 32 MB for the runtime' });
    expect(bound('too-many-entries')).toEqual({ bytes: 20_000 * 1024 + SLACK_BYTES, basis: '1 KB for each of the 20000 entries the limit allows, plus 32 MB for the runtime' });
    expect(bound('entries-at-limit')).toEqual({ bytes: 20_000 * 4096 + SLACK_BYTES, basis: '4 KB for each of the 20000 entries read, plus 32 MB for the runtime' });
    expect(bound('entity-bomb')).toEqual({ bytes: 64 * MB + SLACK_BYTES, basis: '1/4 of the XML part limit (256 MB), which an expansion would pass, plus 32 MB for the runtime' });
    // a bound moves with the limit it comes from
    expect((kindOf('bomb-total').memory as NonNullable<SafetyKind['memory']>)({ ...LIMITS, maxTotalBytes: 32 * MB }).bytes).toBe(2 * MB + SLACK_BYTES);
  });

  it.each(SAFETY_FORMATS)('%s: the overlong kinds carry a name no strict UTF-8 decoder reads, the same in the node and the browser twin', (f) => {
    const names = (id: string) => [...declared(bytesOf(id, f)).keys()];
    const main = basePackage(f).slice(-1)[0].name;
    const dir = main.split('/')[0];
    for (const shape of ['overlong-dotdot-shadow', 'overlong-duplicate-name', 'overlong-letter-duplicate', 'overlong-non-ascii']) {
      expect(names(`${shape}-node`)).toEqual(names(`${shape}-browser`));
      const hostile = names(`${shape}-node`).slice(-1)[0];
      expect(hostile).toMatch(/[\xc0\xc1]/);
      expect(Buffer.from(hostile, 'latin1').toString('utf8')).toContain('�');
    }
    // the overlong `..` between the directory and the main part: C0 AE C0 AE
    expect(names('overlong-dotdot-shadow-node').slice(-1)[0]).toBe(`${dir}/\xc0\xae\xc0\xae/${main}`);
    // every character of the main part in its two-byte form
    expect(names('overlong-duplicate-name-node').slice(-1)[0]).toBe([...main].map((c) => String.fromCharCode(0xc0 | (c.charCodeAt(0) >> 6), 0x80 | (c.charCodeAt(0) & 0x3f))).join(''));
    // the slash and the first letter only
    const letter = names('overlong-letter-duplicate-node').slice(-1)[0];
    expect(letter.startsWith(String.fromCharCode(0xc0 | (main.charCodeAt(0) >> 6), 0x80 | (main.charCodeAt(0) & 0x3f)))).toBe(true);
    expect(letter).toContain('\xc0\xaf');
    // a valid non-ASCII entry first, in the twin that has one
    expect(names('overlong-non-ascii-node')[0]).toBe(Buffer.from('é/ü.xml').toString('latin1'));
    expect(names('overlong-dotdot-shadow-node')[0]).toBe('[Content_Types].xml');
    expect(kindOf('overlong-dotdot-shadow-browser').marker).toBe(SHADOW_MARKER);
    expect(kindOf('overlong-dotdot-shadow-node').decode).toBeUndefined();
  });
});

describe('judge: a file at a limit', () => {
  const k = kind('k', { how: 'accept' });
  it('is as expected when it is read, and a finding when it is refused (even with a named error: it is within the limit)', () => {
    expect(judge(k, outcome('any'))).toEqual({ verdict: 'read-inert', detail: 'read, as it is within the limit' });
    expect(judge(k, threw('ImportError', 'size-limit', 'too large'))).toEqual({ verdict: 'wrong-error', detail: 'refused although it is within the limit: ImportError size-limit: too large' });
    expect(judge(k, threw('Error', undefined, 'boom')).verdict).toBe('wrong-error');
  });
});

describe('runSafety with the shipped limits and the zip library decoder', () => {
  const refuses: Importer = async (b) => {
    if (b.length > 1) return { model: '' };
    throw refusal('size-limit', 'too large');
  };
  const probe = (id: string, over: Partial<SafetyKind> = {}): SafetyKind => ({ ...kind(id, reject('size-limit', /too large/)), ...over });
  const run = (kinds: SafetyKind[], runtime: SafetyRuntime, importer: Importer = refuses) => runSafety({ xlsx: importer, pptx: importer, docx: importer }, kinds, undefined, [], runtime);

  it('hands the limits to a kind that needs them and keeps them on the report', async () => {
    const seen: Array<ShippedLimits | undefined> = [];
    const r = await run([probe('k1', { build: (_f, _d, limits) => { seen.push(limits); return { bytes: new Uint8Array([1]) }; } })], { limits: LIMITS });
    expect(seen).toEqual([LIMITS, LIMITS, LIMITS]);
    expect(r.limits).toBe(LIMITS);
    expect((await run([probe('k1')], {})).limits).toBeUndefined();
  });

  it('holds a kind to the bound it derives from the limits, and a kind without one to the constant, and records both', async () => {
    const r = await run([probe('k1', { memory: (l) => ({ bytes: l.maxEntries, basis: 'the entries' }) }), probe('k2')], { limits: LIMITS });
    expect(r.cells.filter((c) => (c.kind as string) === 'k1').map((c) => [c.allowedBytes, c.basis])).toEqual([[20_000, 'the entries'], [20_000, 'the entries'], [20_000, 'the entries']]);
    expect(r.cells.filter((c) => (c.kind as string) === 'k2').map((c) => [c.allowedBytes, c.basis])).toEqual([[MEMORY_BOUND_BYTES, 'a constant of 64 MB (this file exceeds no limit)'], [MEMORY_BOUND_BYTES, 'a constant of 64 MB (this file exceeds no limit)'], [MEMORY_BOUND_BYTES, 'a constant of 64 MB (this file exceeds no limit)']]);
    // with no limits given, a kind that has a derivation is held to the constant too
    const none = await run([probe('k1', { memory: () => ({ bytes: 1, basis: 'never' }) })], {});
    expect(none.cells[0]).toMatchObject({ allowedBytes: MEMORY_BOUND_BYTES, basis: 'a constant of 64 MB (this file exceeds no limit)' });
  });

  it('sees an allocation: an import that keeps 150 MB is over a 10 MB bound and one that keeps nothing is not', async () => {
    const kept: Buffer[] = [];
    const greedy: Importer = async (b) => {
      if (b.length > 1) return { model: '' };
      kept.push(Buffer.alloc(150 * MB, 1));
      throw refusal('size-limit', 'too large');
    };
    const bounded = probe('k1', { memory: () => ({ bytes: 10 * MB, basis: 'ten' }) });
    const over = await run([bounded], { limits: LIMITS }, greedy);
    kept.length = 0;
    expect(over.cells.map((c) => c.verdict)).toEqual(['out-of-bounds', 'out-of-bounds', 'out-of-bounds']);
    expect(over.cells[0].growthBytes).toBeGreaterThan(100 * MB);
    expect(over.cells[0].detail).toMatch(/over a bound: memory growth \d+(\.\d)? MB over 10 MB$/);
    expect((await run([bounded], { limits: LIMITS })).cells.map((c) => c.verdict)).toEqual(['rejected', 'rejected', 'rejected']);
  });

  it('runs a browser kind in the zip library decoder and every other kind in the node one, and refuses to run a browser kind it cannot switch', async () => {
    const calls: boolean[] = [];
    const withDecoder: NonNullable<SafetyRuntime['withDecoder']> = async (browser, work) => {
      calls.push(browser);
      return work();
    };
    await run([probe('k1'), probe('k2', { decode: 'browser' })], { withDecoder });
    expect(calls).toEqual([false, false, false, true, true, true]);
    await expect(run([probe('k2', { decode: 'browser' })], {})).rejects.toThrow("k2 needs the zip library's own decoder and the run has no way to switch to it");
    // a node kind needs no switch
    expect((await run([probe('k1')], {})).cells).toHaveLength(3);
  });
});

describe('the memory bounds on the page', () => {
  const cell = (kindId: string, basis: string, allowedBytes: number, verdict: SafetyCell['verdict'] = 'rejected'): SafetyCell => ({ format: 'xlsx', kind: kindId as SafetyCell['kind'], what: 'w', verdict, detail: 'd', elapsedMs: 0, growthBytes: 0, allowedBytes, basis });

  it('lists each kind once with its bound and what it comes from, and none for a kind that does not apply', () => {
    const report: SafetyReport = { controls: [], limits: LIMITS, cells: [cell('a', 'the first | one', 48 * MB), { ...cell('a', 'x', 1), format: 'pptx' }, cell('b', '', 0, 'not-applicable'), cell('c', 'one and a half', 1.5 * MB)] };
    const rows = memoryTable(report);
    expect(rows).toContain('| a | 48 MB | the first \\| one |');
    expect(rows).toContain('| c | 1.5 MB | one and a half |');
    expect(rows.filter((r) => r.startsWith('| a ') || r.startsWith('| b '))).toHaveLength(1);
    expect(rows.join('\n')).toContain('package 100 MB, 20000 entries, total 1024 MB, part 500 MB, XML part 256 MB, ratio 200:1 above 16 MB');
    expect(renderSafetyPage(report)).toContain('## Memory bounds');
    expect(renderSafetyPage(report).indexOf('## Memory bounds')).toBeLessThan(renderSafetyPage(report).indexOf('## Observed, not judged'));
  });

  it('says every bound is a constant when the run had no limits, and is absent without a cell that applies', () => {
    expect(memoryTable({ controls: [], cells: [cell('a', 'x', MB)] }).join('\n')).toContain('This run was not given the shipped limits, so every bound is a constant.');
    expect(memoryTable({ controls: [], cells: [cell('b', '', 0, 'not-applicable')] })).toEqual([]);
    expect(memoryTable({ controls: [], cells: [] })).toEqual([]);
  });
});

describe('the peak of resident memory', () => {
  // the module the harness reads through (a spy on it is seen by the harness, which calls its functions by property)
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const fs = require('node:fs') as typeof import('node:fs');

  it('is read from the kernel and restarted at the current size, where there is a /proc', () => {
    const before = peakRssBytes() as number;
    expect(before).toBeGreaterThan(MB);
    const hold = Buffer.alloc(80 * MB, 1);
    expect(hold[0]).toBe(1);
    expect(peakRssBytes() as number).toBeGreaterThanOrEqual(80 * MB);
    expect(resetPeakRss()).toBe(true);
  });

  it('takes the peak from the kernel when it is higher than any sample (an allocation freed before the next sample, which a sampler never sees)', async () => {
    const real = fs.readFileSync;
    const read = jest.spyOn(fs, 'readFileSync').mockImplementation(((file: string, options?: never) =>
      file === '/proc/self/status' ? `Name: x\nVmHWM:\t${Math.round((process.memoryUsage().rss + 300 * MB) / 1024)} kB\n` : real(file, options)) as never);
    try {
      const r = await run(); // the kind of `run` has no derived bound: the constant of 64 MB holds
      expect(r.cells.map((c) => c.verdict)).toEqual(['out-of-bounds', 'out-of-bounds', 'out-of-bounds']);
      expect(r.cells[0].growthBytes).toBeGreaterThan(290 * MB);
    } finally {
      read.mockRestore();
    }
    expect((await run()).cells.map((c) => c.verdict)).toEqual(['rejected', 'rejected', 'rejected']);
  });

  it('says undefined when the file is not there or holds no peak, and false when it cannot be restarted', () => {
    const read = jest.spyOn(fs, 'readFileSync').mockImplementationOnce(() => { throw new Error('no /proc'); });
    expect(peakRssBytes()).toBeUndefined();
    read.mockImplementationOnce(() => 'Name: x\nVmRSS: 1 kB\n');
    expect(peakRssBytes()).toBeUndefined();
    read.mockRestore();
    const write = jest.spyOn(fs, 'writeFileSync').mockImplementationOnce(() => { throw new Error('read-only'); });
    expect(resetPeakRss()).toBe(false);
    write.mockRestore();
  });

  const refuse: Importer = async (b) => {
    if (b.length > 1) return { model: '' };
    throw refusal('size-limit', 'too large');
  };
  const run = () => runSafety({ xlsx: refuse, pptx: refuse, docx: refuse }, [kind('k1', reject('size-limit', /too large/))]);

  it('still measures from samples where the peak cannot be restarted, and from the sample alone where the kernel gives none', async () => {
    const write = jest.spyOn(fs, 'writeFileSync').mockImplementation(() => { throw new Error('read-only'); });
    try {
      expect((await run()).cells.map((c) => c.verdict)).toEqual(['rejected', 'rejected', 'rejected']);
    } finally {
      write.mockRestore();
    }
    const real = fs.readFileSync;
    const read = jest.spyOn(fs, 'readFileSync').mockImplementation(((file: string, options?: never) => (file === '/proc/self/status' ? 'Name: x\n' : real(file, options))) as never);
    try {
      const r = await run();
      expect(r.cells.map((c) => c.verdict)).toEqual(['rejected', 'rejected', 'rejected']);
      expect(r.cells[0].growthBytes).toBeGreaterThanOrEqual(0);
    } finally {
      read.mockRestore();
    }
  });
});

describe('the shipped limits the probes reach', () => {
  const cell = (kindId: string, basis: string, verdict: SafetyCell['verdict'] = 'rejected'): SafetyCell => ({ format: 'xlsx', kind: kindId as SafetyCell['kind'], what: 'w', verdict, detail: 'd', elapsedMs: 0, growthBytes: 0, allowedBytes: 1, basis });
  const kinds = [kind('a', { how: 'accept' }, { limits: ['maxEntries', 'maxRows'] }), kind('b', { how: 'accept' }, { limits: ['maxPartBytes'] }), kind('c', { how: 'accept' }), kind('d', { how: 'accept' }, { limits: ['maxSheets'] })];
  const FOUR = { maxEntries: 1, maxRows: 1, maxPartBytes: 1, maxSheets: 1 } as unknown as ShippedLimits;
  const report = (cells: SafetyCell[], limits: ShippedLimits | undefined = { ...LIMITS, maxRows: 1, maxSheets: 1 }): SafetyReport => ({ controls: [], cells, ...(limits === undefined ? {} : { limits }) });

  it('counts a limit as probed when a kind that names it has a cell that applies with a bound derived from a limit, and lists the rest, in the order of the shipped list', () => {
    const r = report([cell('a', 'the entries'), cell('c', 'the entries')]);
    const c = limitCoverage(r, kinds);
    expect(c.total).toBe(9);
    expect(c.probed).toEqual(['maxEntries', 'maxRows']);
    expect(c.unprobed).toEqual(['maxPackageBytes', 'maxTotalBytes', 'maxPartBytes', 'maxXmlPartBytes', 'maxRatio', 'ratioFloorBytes', 'maxSheets']);
  });

  it('does not count a kind whose cells do not apply, whose bound is a constant, or that is not in the report', () => {
    const r = report([cell('a', '', 'not-applicable'), cell('b', 'a constant of 64 MB (this file exceeds no limit)'), cell('x', 'the entries')]);
    expect(limitCoverage(r, kinds).probed).toEqual([]);
    expect(limitCoverage(r, kinds).unprobed).toHaveLength(9);
    // a name a kind gives that the importers do not ship is no limit
    expect(limitCoverage(report([cell('e', 'the entries')]), [kind('e', { how: 'accept' }, { limits: ['maxNothing'] })])).toMatchObject({ total: 9, probed: [] });
  });

  it('is every limit probed when every shipped limit is named by a probed kind, and nothing without the limits', () => {
    const all = report([cell('a', 'x'), cell('b', 'x'), cell('d', 'x')], FOUR);
    expect(limitCoverage(all, kinds)).toEqual({ total: 4, probed: ['maxEntries', 'maxRows', 'maxPartBytes', 'maxSheets'], unprobed: [], failing: [] });
    expect(limitCoverage({ controls: [], cells: [cell('a', 'x')] }, kinds)).toEqual({ total: 0, probed: [], unprobed: [], failing: [] });
    expect(limitCoverage({ controls: [], cells: [cell('a', 'x')], limits: {} as ShippedLimits }, kinds)).toEqual({ total: 0, probed: [], unprobed: [], failing: [] });
  });

  it('names the probed and the unprobed limits on the page, and says every limit is probed when none is left', () => {
    const some = coverageSection(report([cell('a', 'x')]), kinds).join('\n');
    expect(some).toContain('## Shipped limits probed');
    expect(some).toContain('2 of 9 limits of the built importers (`DEFAULT_IMPORT_LIMITS`) have a probe that exceeds them, or sits at them, with a memory bound derived from them: `maxEntries`, `maxRows`.');
    expect(some).toContain('7 are not exceeded by any probe, so what an import over them allocates is not measured (the row of the bar reads not met for that): `maxPackageBytes`');
    expect(some).toContain('`maxSheets`.');
    const none = coverageSection(report([]), kinds).join('\n');
    expect(none).toContain('0 of 9 limits');
    expect(none).toContain('derived from them: none.');
    const every = coverageSection(report([cell('a', 'x'), cell('b', 'x'), cell('d', 'x')], FOUR), kinds).join('\n');
    expect(every).toContain('4 of 4 limits');
    expect(every).toContain('Every shipped limit is probed.');
    expect(coverageSection({ controls: [], cells: [] })).toEqual([]);
  });

  it('is on the generated page, after the memory bounds', () => {
    const page = renderSafetyPage({ ...report([cell('a', 'x')]), cells: [cell('a', 'x')] });
    expect(page.indexOf('## Shipped limits probed')).toBeGreaterThan(page.indexOf('## Memory bounds'));
    expect(page.indexOf('## Shipped limits probed')).toBeLessThan(page.indexOf('## Observed, not judged'));
  });

  it('names, in the real kinds, only limits the built importers ship, each by a kind that exceeds or sits at it', () => {
    expect(KINDS.filter((k) => k.limits !== undefined && !k.id.startsWith('budget-')).map((k) => [k.id, k.limits])).toEqual([
      ['bomb-ratio', ['maxRatio', 'ratioFloorBytes']],
      ['bomb-total', ['maxTotalBytes']],
      ['too-many-entries', ['maxEntries']],
      ['bomb-part-size', ['maxPartBytes']],
      ['bomb-xml-part-size', ['maxXmlPartBytes']],
      ['oversized-package', ['maxPackageBytes']],
      ['entries-at-limit', ['maxEntries']],
    ]);
    for (const k of KINDS.filter((x) => x.limits !== undefined)) expect(k.memory).toBeDefined();
    // every limit a real kind names, and every limit a cut is counted against, is one of the shipped list (this fixture is held to the built importers by the real run)
    expect(unknownLimits(KINDS, SHIPPED)).toEqual([]);
    // each of the thirty-five limits is named by a kind, the seven of the safe zip and the twenty-eight of the reader
    expect([...new Set(KINDS.flatMap((k) => k.limits ?? []))].sort()).toEqual(Object.keys(SHIPPED).sort());
  });

  it('says a limit is probed, cell failing, when a kind that names it has a cell that applies and did not end as expected, and not when every cell did', () => {
    const r = report([cell('a', 'x'), cell('b', 'x', 'out-of-bounds'), cell('d', 'x', 'cut'), { ...cell('c', 'x', 'wrong-error'), format: 'pptx' }, { ...cell('d', 'x', 'not-applicable'), format: 'pptx' }], FOUR);
    expect(limitCoverage(r, kinds)).toMatchObject({ probed: ['maxEntries', 'maxRows', 'maxPartBytes', 'maxSheets'], unprobed: [], failing: ['maxPartBytes'] });
    // a kind with no limit names none, and a kind whose cell was never judged (not applicable) fails nothing
    expect(limitCoverage(report([cell('c', 'x', 'wrong-error'), cell('a', 'x', 'not-applicable')], FOUR), kinds).failing).toEqual([]);
    const page = coverageSection(r, kinds).join('\n');
    expect(page).toContain('`maxPartBytes` (probed, cell failing)');
    expect(page).not.toContain('`maxEntries` (probed, cell failing)');
    expect(coverageSection(report([cell('a', 'x')], FOUR), kinds).join('\n')).not.toContain('cell failing');
  });
});

describe('judge: a file over a budget that degrades', () => {
  const cutKind = kind('k', { how: 'cut', label: 'cells cut', kept: [{ name: 'cells', limit: 'maxTotalCells' }, { name: 'sheets', limit: 'maxSheets' }] });
  const ran = (cuts: Array<{ label: string; count: number }>, kept: Record<string, number> | undefined = { cells: 5, sheets: 1 }) => ({ outcome: { model: '', cuts, kept } });
  const limits = { ...SHIPPED, maxTotalCells: 5, maxSheets: 1 };

  it('is as expected when the cut is reported and the result holds no more than the limits allow, and says what it held', () => {
    expect(judge(cutKind, ran([{ label: 'cells cut', count: 2 }]), limits)).toEqual({ verdict: 'cut', detail: 'cut as documented: cells cut (2); the result holds cells 5 within maxTotalCells (5), sheets 1 within maxSheets (1)' });
    expect(judge(kind('k', { how: 'cut', label: 'cells cut', kept: [] }), ran([{ label: 'other', count: 1 }, { label: 'cells cut', count: 1 }]), limits)).toEqual({ verdict: 'cut', detail: 'cut as documented: cells cut (1)' });
  });

  it('is a read through when the reader reported no such cut, and names what it did report', () => {
    expect(judge(cutKind, ran([]), limits)).toEqual({ verdict: 'read-through', detail: 'read without the cut: no loss item "cells cut" (reported: none)' });
    expect(judge(cutKind, ran([{ label: 'a' , count: 1 }, { label: 'b', count: 1 }]), limits).detail).toBe('read without the cut: no loss item "cells cut" (reported: a, b)');
    expect(judge(cutKind, { outcome: { model: '' } }, limits).verdict).toBe('read-through');
  });

  it('is a read through when the cut is reported but the result holds more than a limit allows, even by one', () => {
    expect(judge(cutKind, ran([{ label: 'cells cut', count: 1 }], { cells: 6, sheets: 1 }), limits)).toEqual({ verdict: 'read-through', detail: 'cut and reported, but the result holds 6 cells over maxTotalCells (5)' });
    expect(judge(cutKind, ran([{ label: 'cells cut', count: 1 }], { cells: 5, sheets: 2 }), limits).detail).toContain('2 sheets over maxSheets (1)');
  });

  it('is a wrong end when the importer did not count what the result holds', () => {
    expect(judge(cutKind, ran([{ label: 'cells cut', count: 1 }], { sheets: 1 }), limits)).toEqual({ verdict: 'wrong-error', detail: 'the importer did not count the cells the result holds' });
    expect(judge(cutKind, { outcome: { model: '', cuts: [{ label: 'cells cut', count: 1 }] } }, limits).verdict).toBe('wrong-error');
  });

  it('is a wrong end when the reader refuses the file, with a named error or with one that is not named, where it is to cut and read on', () => {
    expect(judge(cutKind, threw('ImportError', 'size-limit', 'too large'), limits)).toEqual({ verdict: 'wrong-error', detail: 'refused where the reader cuts what is over the limit and reads on: ImportError size-limit: too large' });
    expect(judge(cutKind, threw('RangeError', undefined, 'Invalid array length'), limits)).toEqual({ verdict: 'wrong-error', detail: 'not a named ImportError: RangeError undefined: Invalid array length' });
  });

  it('cannot judge a cut without the shipped limits to hold the result to', () => {
    expect(() => judge(cutKind, ran([{ label: 'cells cut', count: 1 }]))).toThrow('judging a cut needs the shipped limits');
  });

  it('counts a cut as an end that was expected, with a refusal and an inert read, and nothing else', () => {
    expect(['rejected', 'read-inert', 'cut'].map((v) => isExpected(v as SafetyCell['verdict']))).toEqual([true, true, true]);
    expect(['read-through', 'wrong-error', 'expanded', 'oversized-model', 'out-of-bounds', 'not-applicable'].map((v) => isExpected(v as SafetyCell['verdict']))).toEqual([false, false, false, false, false, false]);
  });
});

describe('a kind that names a limit that does not exist', () => {
  it('is listed by unknownLimits, by the kind and the name, whether it names it as the limit it exceeds or as the one a count is held to', () => {
    const kinds = [
      kind('a', { how: 'accept' }, { limits: ['maxEntries'] }),
      kind('b', { how: 'accept' }, { limits: ['maxEntries', 'maxNothing'] }),
      kind('c', { how: 'cut', label: 'l', kept: [{ name: 'cells', limit: 'maxCells' }, { name: 'sheets', limit: 'maxSheets' }] }, { limits: ['maxSheets'] }),
      kind('d', { how: 'accept' }),
    ];
    expect(unknownLimits(kinds, SHIPPED)).toEqual(['b: maxNothing', 'c: maxCells']);
    expect(unknownLimits([kinds[0], kinds[3]], SHIPPED)).toEqual([]);
    expect(unknownLimits(KINDS, SHIPPED)).toEqual([]);
  });

  it('fails the run loudly, naming the kind and the limit, instead of counting as nothing: before any file is built', async () => {
    const built: string[] = [];
    const typo = kind('typo', { how: 'accept' }, { limits: ['maxEntrys'], build: () => (built.push('typo'), { bytes: new Uint8Array([1]) }) });
    await expect(runSafety({ xlsx: ok(), pptx: ok(), docx: ok() }, [typo], undefined, [], { limits: LIMITS })).rejects.toThrow('a kind names a limit the importers do not ship: typo: maxEntrys');
    expect(built).toEqual([]);
    // (without the shipped limits there is no list to hold a name to)
    await expect(runSafety({ xlsx: ok(), pptx: ok(), docx: ok() }, [typo], undefined, [], {})).resolves.toBeDefined();
  });
});

describe('runSafety: a kind that runs in a process of its own', () => {
  const isolatedKind = (over: Partial<SafetyKind> = {}): SafetyKind =>
    kind('iso', { how: 'cut', label: 'cells cut', kept: [{ name: 'cells', limit: 'maxEntries' }] }, { isolated: true, limits: ['maxEntries'], memory: () => ({ bytes: 100, basis: 'a hundred bytes' }), build: (f) => (f === 'xlsx' ? { bytes: new Uint8Array([1]) } : { notApplicable: 'xlsx only' }), ...over });
  const run = (over: Partial<IsolatedRun> = {}): IsolatedRun => ({ value: { outcome: { model: '', cuts: [{ label: 'cells cut', count: 1 }], kept: { cells: 3 } } }, elapsedMs: 40_000, growthBytes: 50, ...over });
  const never: Importer = async () => {
    throw new Error('the importer of the harness must not run an isolated kind');
  };
  const runtime = (isolated: SafetyRuntime['isolated']): SafetyRuntime => ({ limits: LIMITS, ...(isolated === undefined ? {} : { isolated }) });
  const cellOf = async (k: SafetyKind, isolated: SafetyRuntime['isolated']) => (await runSafety({ xlsx: never, pptx: ok(), docx: ok() }, [k], undefined, [], runtime(isolated))).cells.find((c) => c.format === 'xlsx') as SafetyCell;

  it('hands the package to the isolated runner and not to the importer, and judges what it gives back against the limits', async () => {
    const seen: number[][] = [];
    const c = await cellOf(isolatedKind(), async (bytes) => (seen.push([...bytes]), run()));
    expect(seen).toEqual([[1]]);
    expect(c).toMatchObject({ verdict: 'cut', elapsedMs: 40_000, growthBytes: 50, allowedBytes: 100, basis: 'a hundred bytes' });
    expect(c.detail).toBe('cut as documented: cells cut (1); the result holds cells 3 within maxEntries (20000)');
  });

  it('holds it to its memory bound and to a time bound of its own, which is longer than the bound of a probe in the harness', async () => {
    expect((await cellOf(isolatedKind(), async () => run({ growthBytes: 101 }))).verdict).toBe('out-of-bounds');
    expect((await cellOf(isolatedKind(), async () => run({ growthBytes: 100 }))).verdict).toBe('cut');
    expect(40_000).toBeGreaterThan(TIME_BOUND_MS);
    expect((await cellOf(isolatedKind(), async () => run({ elapsedMs: BUDGET_TIME_BOUND_MS }))).verdict).toBe('cut');
    const late = await cellOf(isolatedKind(), async () => run({ elapsedMs: BUDGET_TIME_BOUND_MS + 1 }));
    expect(late.verdict).toBe('out-of-bounds');
    expect(late.detail).toBe('cut as documented: cells cut (1); the result holds cells 3 within maxEntries (20000); over a bound: time 90001 ms over 90000 ms');
    const both = await cellOf(isolatedKind(), async () => run({ elapsedMs: 95_000, growthBytes: 101 }));
    expect(both.detail).toMatch(/; over a bound: time 95000 ms over 90000 ms, memory growth 0 MB over 0 MB$/);
    expect((await cellOf(isolatedKind(), async () => run({ growthBytes: 101 }))).detail).not.toContain('time');
    // (a kind that is not isolated has the time bound of the harness)
    const plain = kind('plain', { how: 'accept' }, { memory: () => ({ bytes: 100, basis: 'b' }) });
    const slow = await runSafety({ xlsx: async () => (await new Promise((r) => setTimeout(r, 30)), { model: '' }), pptx: ok(), docx: ok() }, [plain], { timeMs: 10, memoryBytes: 1e9 }, [], runtime(undefined));
    expect(slow.cells.find((c) => c.format === 'xlsx')?.verdict).toBe('out-of-bounds');
  });

  it('keeps the wrong end it is given: a refusal, an error that is not named, a cut that was not made', async () => {
    expect((await cellOf(isolatedKind(), async () => run({ value: { threw: { name: 'ImportError', code: 'size-limit', message: 'too large' } } }))).verdict).toBe('wrong-error');
    expect((await cellOf(isolatedKind(), async () => run({ value: { threw: { name: 'Error', code: undefined, message: 'the probe process did not give an end' } } }))).verdict).toBe('wrong-error');
    expect((await cellOf(isolatedKind(), async () => run({ value: { outcome: { model: '', cuts: [], kept: { cells: 3 } } } }))).verdict).toBe('read-through');
    // (even over a bound, the wrong end is the one named)
    expect((await cellOf(isolatedKind(), async () => run({ growthBytes: 1e9, value: { outcome: { model: '', cuts: [], kept: { cells: 3 } } } }))).verdict).toBe('read-through');
  });

  it('refuses to run an isolated kind when the run has no way to start a process', async () => {
    await expect(runSafety({ xlsx: never, pptx: ok(), docx: ok() }, [isolatedKind()], undefined, [], runtime(undefined))).rejects.toThrow('iso runs in a process of its own and the run has no way to start one');
  });
});
