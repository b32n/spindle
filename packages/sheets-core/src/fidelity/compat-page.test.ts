import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import type { FidelityReport, ReportFile } from '../../../../scripts/fidelity-core/report';
import {
  main,
  parseCompatArgs,
  realIo,
  runHarness,
  type CompatIo,
  type FormatKey,
} from '../../../../scripts/compat-page/cli';
import {
  COMPAT_PAGE_PATH,
  featureRows,
  renderCompatPage,
  shortEffect,
  stateOf,
  type CompatInput,
} from '../../../../scripts/compat-page/render';
import { codeSources, csvEncodings, editorFormats } from '../../../../scripts/compat-page/sources';
import { getRegisteredFunctionNames } from '../formula-parser/functions';

const root = path.resolve(__dirname, '../../../..');

const file = (id: string, over: Partial<ReportFile> = {}): ReportFile => ({
  id,
  title: id,
  producer: 'test',
  snapshots: {},
  problems: [],
  importError: null,
  importExpectation: 'as-expected',
  warnings: [],
  loss: [],
  roundtrip: { status: 'ok', diff: { total: 0 } } as ReportFile['roundtrip'],
  ...over,
});

const report = (
  format: string,
  files: ReportFile[],
  scoreboard: FidelityReport['scoreboard'] = []
): FidelityReport => ({
  format,
  updateCommand: 'x',
  ok: true,
  kinds: [],
  orphanGoldens: [],
  files,
  scoreboard,
});

const richFiles = (): ReportFile[] => [
  file('b', {
    loss: [
      { id: 'xlsx.b', label: 'b', count: 3, effect: 'kept: stored as written. More.' },
      {
        id: 'xlsx.a',
        label: 'a',
        count: 1,
        effect: 'approximated: a | pipe (inside. brackets) and more',
      },
    ],
    ledger: {
      total: 10,
      mapped: 6,
      opaque: 2,
      dropped: 1,
      unaccounted: 1,
      refused: 0, unaccountedParts: ['p'],
    },
    values: {
      status: 'ok',
      compared: 5,
      matched: 4,
      mismatched: 1,
      firstMismatches: [],
      cachedOnly: 2,
    },
  }),
  file('a', {
    loss: [
      { id: 'xlsx.b', label: 'b', count: 2, effect: 'lost: dropped' },
      { id: 'xlsx.c', label: 'c', count: 1, effect: 'no state word at all' },
    ],
    ledger: { total: 4, mapped: 2, opaque: 0, dropped: 0, unaccounted: 0, refused: 2, unaccountedParts: [] },
    values: { status: 'ok', compared: 1, matched: 1, mismatched: 0, firstMismatches: [] },
  }),
  file('refused', {
    importError: 'The file is damaged.',
    importExpectation: 'as-expected',
    roundtrip: { status: 'skipped-import-error', diff: null } as ReportFile['roundtrip'],
  }),
  file('nodiff', { roundtrip: { status: 'ok', diff: null } as ReportFile['roundtrip'] }),
  file('drift', {
    problems: ['x'],
    roundtrip: { status: 'ok', diff: { total: 2 } } as ReportFile['roundtrip'],
  }),
];

const input = (over: Partial<CompatInput> = {}): CompatInput => ({
  reports: {
    xlsx: report('XLSX', richFiles(), [
      {
        area: 'Sheets',
        criterion: 'b | c',
        id: 'L9',
        measured: '1 of 2',
        status: 'met',
        target: '0',
      },
      {
        area: 'Sheets',
        criterion: 'first',
        id: 'L4',
        measured: '0',
        status: 'not-met',
        target: '0',
      },
    ]),
    pptx: report('PPTX', [file('p')]),
    docx: report('DOCX', [file('d')]),
  },
  formats: [
    { app: 'Slides', open: '.pptx', download: ['PowerPoint'] },
    { app: 'Docs', open: '.docx,.x', download: ['Word', 'Other'] },
  ],
  csv: { delimiters: ['comma', 'tab'], encodings: ['UTF-8'], notRead: ['UTF-32'] },
  limits: { maxZ: 1000, maxA: 2 },
  functions: [
    { name: 'SUM', category: 'math' },
    { name: 'ABS', category: 'math' },
    { name: 'IF', category: 'logical' },
  ],
  ...over,
});

describe('stateOf and shortEffect', () => {
  it('reads the state from the start of the effect and defaults to lost', () => {
    expect(stateOf('kept: x')).toBe('kept');
    expect(stateOf('approximated: x')).toBe('approximated');
    expect(stateOf('lost: x')).toBe('lost');
    expect(stateOf('not imported')).toBe('lost');
    expect(stateOf('keptsake: x')).toBe('lost');
  });

  it('keeps the first sentence outside brackets, without the state word', () => {
    expect(shortEffect('kept: stored as written. And more.')).toBe('stored as written');
    expect(shortEffect('lost: a (b. c) d; e. f')).toBe('a (b. c) d; e');
    expect(shortEffect('approximated: ends with a stop.')).toBe('ends with a stop');
    expect(shortEffect('no state, 1.5 times')).toBe('no state, 1.5 times');
    expect(shortEffect('kept: a) b. c')).toBe('a) b');
  });

  it('caps a long sentence at 240 characters with an ellipsis', () => {
    const out = shortEffect(`kept: ${'word '.repeat(100)}`);
    expect(out).toHaveLength(240);
    expect(out.endsWith('…')).toBe(true);
    expect(shortEffect(`kept: ${'x'.repeat(240)}`)).toHaveLength(240);
    expect(shortEffect(`kept: ${'x'.repeat(240)}`).endsWith('…')).toBe(false);
  });
});

describe('featureRows', () => {
  it('merges the files by id, sorted, with the states, the file and object counts and the first effect per state', () => {
    const rows = featureRows(richFiles());
    expect(rows.map((r) => r.id)).toEqual(['xlsx.a', 'xlsx.b', 'xlsx.c']);
    const b = rows[1];
    expect([...b.states].sort()).toEqual(['kept', 'lost']);
    expect([b.files, b.objects]).toEqual([2, 5]);
    expect(b.effects.get('kept')).toBe('stored as written');
    expect(b.effects.get('lost')).toBe('dropped');
  });
});

describe('renderCompatPage', () => {
  const page = renderCompatPage(input());

  it('is deterministic and carries no date or run id', () => {
    expect(renderCompatPage(input())).toBe(page);
    expect(page).not.toMatch(/20\d\d-\d\d-\d\d|run id|\/tmp\//i);
    expect(page.endsWith('\n')).toBe(true);
    expect(page.endsWith('\n\n')).toBe(false);
  });

  it('puts the corpus figures of each format on the page', () => {
    expect(page).toContain('| Files in the corpus | 5 |');
    expect(page).toContain(
      '| Files refused with a named message | 1 (1 as the manifest expects) |'
    );
    expect(page).toContain('| Files imported | 4 |');
    expect(page).toContain('| Files saved and read again | 4 |');
    expect(page).toContain('| …of them with no difference after the round trip | 3 |');
    expect(page).toContain('| Differences after the round trip, in all files | 2 |');
    expect(page).toContain('| Files with a problem the harness flags | 1 |');
    expect(page).toContain('| Loss items recorded, in all files | 4 |');
    expect(page).toContain('| Package parts in the corpus | 14 |');
    expect(page).toContain('| …refused with the package, by design | 2 |');
    expect(page).toContain('| …accounted for by nothing | 1 |');
    expect(page).toContain('| Formula results compared with the values saved in the files | 6 |');
    expect(page).toContain('| …different | 1 |');
    expect(page).toContain(
      '| Formulas the engine cannot evaluate (they keep the saved value) | 2 |'
    );
  });

  it('leaves out the ledger, values and launch-bar blocks a format does not have', () => {
    const pptx = page.slice(page.indexOf('### PowerPoint'), page.indexOf('### Word'));
    expect(pptx).not.toContain('Package parts');
    expect(pptx).not.toContain('Formula results');
    expect(pptx).not.toContain('Launch-bar');
  });

  it('lists the launch-bar rows sorted, with pipes escaped', () => {
    expect(page.indexOf('| L4 |')).toBeLessThan(page.indexOf('| L9 |'));
    expect(page).toContain('| L9 | b \\| c | 0 | 1 of 2 | met |');
  });

  it('lists the features with their states, and escapes a pipe in an effect', () => {
    expect(page).toContain(
      '| `xlsx.b` | kept, lost | 2 | 5 | kept: stored as written; lost: dropped |'
    );
    expect(page).toContain(
      '| `xlsx.a` | approximated | 1 | 1 | a \\| pipe (inside. brackets) and more |'
    );
    expect(page).toContain(
      '3 features appear in the corpus (1 kept, 1 approximated, 2 lost; a feature in two states counts in both).'
    );
    expect(page).toContain('0 features appear in the corpus (0 kept, 0 approximated, 0 lost');
  });

  it('lists the editors sorted, the text formats, the limits sorted and the functions by category', () => {
    expect(page.indexOf('| Docs |')).toBeLessThan(page.indexOf('| Slides |'));
    expect(page).toContain('| Docs | .docx, .x | Word; Other |');
    expect(page).toContain(
      'the delimiter is one of comma, tab. Encodings read: UTF-8. Not read: UTF-32.'
    );
    expect(page.indexOf('`maxA` | 2')).toBeLessThan(page.indexOf('`maxZ` | 1,000'));
    expect(page).toContain('registers **3 functions**');
    expect(page).toContain('**logical (1):** IF');
    expect(page).toContain('**math (2):** ABS, SUM');
  });

  it('sorts equal names without failing', () => {
    const dup = input({
      functions: [
        { name: 'SUM', category: 'math' },
        { name: 'SUM', category: 'math' },
      ],
    });
    expect(renderCompatPage(dup)).toContain('**math (2):** SUM, SUM');
  });

  it('changes when a harness number changes (the staleness the check catches)', () => {
    const changed = input();
    changed.reports.pptx.files.push(file('extra'));
    expect(renderCompatPage(changed)).not.toBe(page);
    expect(renderCompatPage(changed)).toContain('| Files in the corpus | 2 |');
  });
});

describe('sources read from the code', () => {
  it('lists every registered function once', () => {
    const { functions } = codeSources();
    expect(functions.length).toBe(getRegisteredFunctionNames().size);
    expect(new Set(functions.map((f) => f.name))).toEqual(getRegisteredFunctionNames());
  });

  it('names the delimiters, the formats the editors open and the limits', () => {
    const s = codeSources();
    expect(s.csv.delimiters).toEqual(['comma', 'semicolon', 'tab']);
    expect(s.formats.map((f) => [f.app, f.open])).toEqual([
      ['Sheets', '.xlsx,.csv,.tsv'],
      ['Slides', '.pptx'],
      ['Docs', '.docx'],
    ]);
    expect(s.limits.maxPackageBytes).toBe(100 * 1024 * 1024);
  });

  it('reads the formats of an editor from its file-io.ts, and fails loudly when they are not there', () => {
    expect(editorFormats('Sheets', 'sheets-react', 'SHEETS').download).toHaveLength(5);
    expect(() => editorFormats('Sheets', 'sheets-react', 'NOPE')).toThrow(
      'no NOPE_IMPORT_ACCEPT or NOPE_EXPORT_FORMATS found'
    );
  });

  it('finds the encodings by decoding them, and names what is not read', () => {
    const { read, notRead } = csvEncodings();
    expect(read).toHaveLength(5);
    expect(read.every((r) => r.startsWith('UTF-'))).toBe(true);
    expect(notRead).toEqual(['Windows-1252 and other legacy code pages', 'UTF-32']);
  });
});

describe('the command', () => {
  const reports = (): Record<FormatKey, FidelityReport> => ({
    xlsx: input().reports.xlsx,
    pptx: input().reports.pptx,
    docx: input().reports.docx,
  });
  const fakeIo = (
    files: Record<string, string> = {}
  ): CompatIo & {
    out: string[];
    err: string[];
    written: Record<string, string>;
    ran: string[];
  } => {
    const io = {
      out: [] as string[],
      err: [] as string[],
      written: {} as Record<string, string>,
      ran: [] as string[],
      log: (l: string) => void io.out.push(l),
      error: (l: string) => void io.err.push(l),
      readFile: (f: string) => {
        if (f in io.written) return io.written[f];
        if (f in files) return files[f];
        throw new Error(`ENOENT ${f}`);
      },
      writeFile: (f: string, t: string) => void (io.written[f] = t),
      runHarness: (k: FormatKey) => {
        io.ran.push(k);
        return reports()[k];
      },
    };
    return io;
  };
  const target = path.join('/r', COMPAT_PAGE_PATH);

  it('parses the flags and refuses the rest', () => {
    expect(parseCompatArgs([])).toEqual({ check: false, reports: {} });
    expect(parseCompatArgs(['--check', '--xlsx', 'a.json', '--docx', 'c.json'])).toEqual({
      check: true,
      reports: { xlsx: 'a.json', docx: 'c.json' },
    });
    expect(() => parseCompatArgs(['--xlsx'])).toThrow('--xlsx needs the path of a JSON report');
    expect(() => parseCompatArgs(['--pptx', '--check'])).toThrow('--pptx needs');
    expect(() => parseCompatArgs(['--nope'])).toThrow('Unknown argument: --nope');
    expect(() => parseCompatArgs(['xlsx'])).toThrow('Unknown argument: xlsx');
  });

  it('writes the page after running the harnesses it was not given a report for', () => {
    const io = fakeIo({ 'p.json': JSON.stringify(reports().pptx) });
    expect(main(['--pptx', 'p.json'], '/r', io)).toBe(0);
    expect(io.ran).toEqual(['xlsx', 'docx']);
    expect(io.written[target]).toContain('# Compatibility');
    expect(io.out).toEqual([`Wrote ${COMPAT_PAGE_PATH}.`]);
  });

  it('passes the check on a fresh page and fails on a stale or a missing one', () => {
    const write = fakeIo();
    main([], '/r', write);
    const fresh = write.written[target];

    const ok = fakeIo({ [target]: fresh });
    expect(main(['--check'], '/r', ok)).toBe(0);
    expect(ok.out[0]).toContain('is up to date');
    expect(ok.written).toEqual({});

    const stale = fakeIo({
      [target]: fresh.replace('| Files in the corpus | 1 |', '| Files in the corpus | 9 |'),
    });
    expect(main(['--check'], '/r', stale)).toBe(1);
    expect(stale.err[0]).toContain('is stale');

    const missing = fakeIo();
    expect(main(['--check'], '/r', missing)).toBe(1);
    expect(missing.err[0]).toContain('is stale');
  });

  it('fails the check when a harness number changes (mutation)', () => {
    const write = fakeIo();
    main([], '/r', write);
    const io = fakeIo({ [target]: write.written[target] });
    const mutated = reports();
    mutated.xlsx.files[0].loss[0].count += 1;
    io.runHarness = (k) => (k === 'xlsx' ? mutated.xlsx : reports()[k]);
    expect(main(['--check'], '/r', io)).toBe(1);
  });

  it('exits 2 on a bad flag, a missing report file or a failing harness', () => {
    const bad = fakeIo();
    expect(main(['--what'], '/r', bad)).toBe(2);
    expect(bad.err[0]).toContain('Unknown argument');
    const missing = fakeIo();
    expect(main(['--xlsx', 'none.json'], '/r', missing)).toBe(2);
    const failing = fakeIo();
    failing.runHarness = () => {
      throw new Error('harness failed');
    };
    expect(main([], '/r', failing)).toBe(2);
    expect(failing.err).toEqual(['harness failed']);
  });

  describe('against the disk', () => {
    it('reads and writes real files through realIo', () => {
      const dir = mkdtempSync(path.join(tmpdir(), 'compat-test-'));
      try {
        const io = realIo(dir);
        const log = jest.spyOn(console, 'log').mockImplementation(() => undefined);
        const err = jest.spyOn(console, 'error').mockImplementation(() => undefined);
        io.log('a');
        io.error('b');
        expect(log).toHaveBeenCalledWith('a');
        expect(err).toHaveBeenCalledWith('b');
        log.mockRestore();
        err.mockRestore();
        io.writeFile(path.join(dir, 'x.md'), 'text');
        expect(io.readFile(path.join(dir, 'x.md'))).toBe('text');
        expect(readFileSync(path.join(dir, 'x.md'), 'utf8')).toBe('text');
      } finally {
        rmSync(dir, { recursive: true, force: true });
      }
    });

    it('reports a harness that cannot run, with the output to read', () => {
      const dir = mkdtempSync(path.join(tmpdir(), 'compat-test-'));
      try {
        expect(() => runHarness('xlsx', dir)).toThrow(/The xlsx fidelity run failed/);
      } finally {
        rmSync(dir, { recursive: true, force: true });
      }
    }, 120_000);

    const built = existsSync(path.join(root, 'packages/sheets-core/dist/index.js'));
    (built ? it : it.skip)(
      'runs a real harness and reads its JSON report',
      () => {
        const r = realIo(root).runHarness('xlsx');
        expect(r.format).toBe('XLSX');
        expect(r.files.length).toBeGreaterThan(50);
      },
      600_000
    );

    it('has a committed page for the check to compare with', () => {
      expect(existsSync(path.join(root, COMPAT_PAGE_PATH))).toBe(true);
    });
  });
});

describe('public claims (plan X9)', () => {
  const walk = (dir: string): string[] =>
    readdirSync(path.join(root, dir), { withFileTypes: true }).flatMap((e) => {
      const rel = path.join(dir, e.name);
      return e.isDirectory() ? walk(rel) : rel.endsWith('.md') && e.name !== 'TODO.md' ? [rel] : [];
    });
  const walkSource = (dir: string): string[] =>
    readdirSync(path.join(root, dir), { withFileTypes: true }).flatMap((e) => {
      const rel = path.join(dir, e.name);
      return e.isDirectory() ? walkSource(rel) : /\.(tsx?|html)$/.test(e.name) ? [rel] : [];
    });
  const packageReadmes = readdirSync(path.join(root, 'packages'))
    .map((d) => `packages/${d}/README.md`)
    .filter((f) => existsSync(path.join(root, f)));
  const surfaces = [
    'README.md',
    'package.json',
    'website/index.html',
    ...walkSource('website/src'),
    ...walk('documentation'),
    ...packageReadmes,
  ];
  const text = (f: string): string => readFileSync(path.join(root, f), 'utf8');

  it('never promise what the compatibility page does not measure', () => {
    const banned = [
      /full editing experience/i,
      /commercial (office )?suites?/i,
      /(Office|Workspace) parity/i,
      /full (Microsoft )?Office/i,
      /100 ?% fidelity/i,
      /pixel[- ]perfect/i,
      /drop-in replacement/i,
      /supports all (Excel )?functions/i,
      /opens any file/i,
      // parity by comparison: say what files open and save, not which product the editor resembles
      /\b(Google (Docs|Sheets|Slides)|Excel|Office|Word|PowerPoint)[- ]like\b/i,
      // privacy, offline and speed claims the repository has no test for
      /\b60 ?fps\b/i,
      /forever[- ]free/i,
      /no third-party font requests/i,
      /no image url is fetched/i,
      /encryption-ready/i,
      /offline merge/i,
      /AI-native/i,
      /high-performance/i,
      /blazing/i,
      /nothing leaves your device/i,
      /fully offline/i,
      /offline-first/i,
      /real-time collaboration (on|for)\b/i,
      // what the editors do with charts and pivot tables is told on the compatibility page
      /\bedit(s|ing)? (charts|pivot)/i,
      /\bpivot tables? editing/i,
      // adjectives with no benchmark or comparison behind them, in public copy
      /\bsmooth(ly)?\b/i,
      /\blightweight\b/i,
      /\bExcel[- ]compatible\b/i,
      /\bExcel fidelity\b/i,
      // extension points: none is a registration API
      /\bplugin architecture\b/i,
      /\bcustom block types\b/i,
      // layout, extension and cost wording with no test or benchmark behind it
      /\btrue page(-based)? layout\b/i,
      /\breal-time pagination\b/i,
      /\bclear extension points\b/i,
      /\bmemory efficiency\b/i,
      /\bfast (lookups|comparison)\b/i,
      /\bO\(1\) access\b/i,
      /\befficient style management\b/i,
      /\bcomplete guide to\b/i,
      /\boptional heavy dependencies\b/i,
      // privacy and recipe claims for an example that is neither shipped nor tested
      /\bzero[- ]knowledge\b/i,
      /\bcopy-pasteable\b/i,
      // wording the deep docs used for what no test or real Excel run checks (collaboration, renderer, number formats, fonts, formulas)
      // (a regex guard cannot be exhaustive: these are the phrases and the nearest evasions found in review, not every way to say them)
      /\b(never exposes|hides) Yjs\b/i,
      /\b(Yjs|Y\.Doc) is never exposed\b|\bnever exposes (the )?(Y\.Doc|Yjs)\b/i,
      /\bconflict[- ]?free\b/i,
      /\bExcel (itself )?always\b/i,
      /\bExcel (\w+ )?(quotes|shows|writes|stores) .{0,30}\balways\b|\balways (quotes|shows|writes)\b/i,
      /\bas Excel (does|shows|has it)\b|\bas (in|with) Excel\b|\bas Excel did\b/i,
      /\ball measurements are (automatically )?scaled\b/i,
      /\bevery measurement is (automatically )?scaled\b|\b(automatically|all) .{0,20}scaled\b/i,
      /\b(comprehensive|thorough)( and \w+)? error handling\b/i,
      /\bExcel['\u2019]s General in an 11\b/i,
      /\bprivacy-friendlier\b|\bGDPR[- ](friendly|oriented|compliant)\b/i,
      /^#+ (Performance Considerations|Memory Management)\s*$/im,
    ];
    for (const f of surfaces)
      for (const re of banned) expect({ f, hit: re.test(text(f)) }).toEqual({ f, hit: false });
    // the docs (the TODO pages included) name no person, owner or supervisor as the source of a decision (no allow-list: the tree has no legitimate use)
    const docsWithTodo = (dir: string): string[] =>
      readdirSync(path.join(root, dir), { withFileTypes: true }).flatMap((e) => {
        const rel = path.join(dir, e.name);
        return e.isDirectory() ? docsWithTodo(rel) : rel.endsWith('.md') ? [rel] : [];
      });
    for (const f of docsWithTodo('documentation'))
      expect({
        f,
        hit: /\b(owner|supervisor|ruling)s?\b|\bBharat['\u2019]s\b|\bby Bharat\b|\bBharat (decided|ruled|asked|said)\b/i.test(text(f)),
      }).toEqual({ f, hit: false });
    // end-to-end encryption is not a feature of the packages, and no surface (the collaboration guide included) claims it
    for (const f of surfaces)
      expect({ f, hit: /end-to-end encrypt/i.test(text(f)) }).toEqual({ f, hit: false });
  });

  it('claim no PDF export, except in a line that says the packages have none', () => {
    const claim = /\bPDF export|\bexports? (to )?PDF\b/i;
    // a line that denies the feature, and the website's own print helper (host demo code, not a package)
    const denies = /\bno PDF export\b|\bdoes not provide .{0,40}PDF export|\bPDF export, which the packages do not provide/i;
    const planning = /(^|\/)(PLAN|TODO)\.md$/;
    for (const f of surfaces.filter((x) => x !== 'website/src/demo/export-pdf.tsx' && !planning.test(x)))
      for (const line of text(f).split('\n'))
        expect({ f, line, hit: claim.test(line) && !denies.test(line) }).toEqual({ f, line, hit: false });
  });

  it('say the number of functions the engine registers, not an older one', () => {
    const n = getRegisteredFunctionNames().size;
    for (const f of ['README.md', 'documentation/README.md'])
      expect(text(f)).toContain(`${n} functions`);
    // a total ("146 built-in functions", "200+ functions") must be the registered one; a count of
    // one category of functions on the function list is not a total
    const count = /\b(\d[\d,]*)(?:\+\s+functions|\s+built-in\s+functions)\b/gi;
    for (const f of surfaces)
      for (const m of text(f).matchAll(count))
        expect({ f, n: Number(m[1].replace(/,/g, '')) }).toEqual({ f, n });
    for (const f of surfaces) expect({ f, hit: /\b146\b.{0,20}function/i.test(text(f)) }).toEqual({ f, hit: false });
  });

  it('claim no PDF export for the slides packages', () => {
    expect(text('documentation/slides/overview.md')).toContain(
      'there is no PDF export in the packages'
    );
  });
});
