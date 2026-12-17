/**
 * Launch-bar row L11 (plan section 7.3): the run-time safety matrix. Every hostile kind is built here, at run time, with the writers of
 * `probe-zip.ts` (not with an importer's helpers), run through the real importer of each format with the shipped limits (no option
 * given), and judged on what comes out:
 *
 * - a REJECT kind must end in an `ImportError` (`name`, a code of the kind's list, a message that says what is wrong): a file that is
 *   read through, or refused with another code, another kind of error or a message that does not say why, is a finding;
 * - an INERT kind (the XML entity kinds, where the safe way is to read the file without expanding anything) is as expected when the
 *   file is refused by a named `ImportError` or read with nothing of the entity in what the importer produced (a marker the entity
 *   holds must not occur in the model, and the model stays small); anything else is a finding;
 * - every probe must also stay within a time bound (a constant) and a memory bound: the bomb kinds and the kinds that sit at a limit take
 *   theirs from the SHIPPED limit they test (`SafetyKind.memory`, read from the built importers by `probes.ts`), the others a small
 *   constant allowance for files that exceed no limit; the measured peaks go to the PR, since they differ from run to run and the
 *   generated page must not;
 * - the overlong-name kinds are run twice, once as Node reads names (`Buffer`) and once with the zip library's own UTF-8 decoder
 *   (a browser: `JSZip.support.nodebuffer` off), which reads an overlong form as the character it spells;
 * - a control (a small valid package) is read first for each format: when the control is refused, the format's cells prove nothing.
 *
 * A cell that does not apply to a format is listed as not applicable with the reason, never skipped silently.
 */
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import v8 from 'node:v8';
import vm from 'node:vm';
import { BUDGETS, type KeptName } from './probe-budgets';
import { content, NS_DRAW, NS_MAIN, NS_OD, NS_PRES, NS_WORD, rels, XML } from './probe-package';
import { buildOle, buildZip, manyEntries, type ZipPart } from './probe-zip';

export type SafetyFormat = 'xlsx' | 'pptx' | 'docx';
export const SAFETY_FORMATS: SafetyFormat[] = ['xlsx', 'pptx', 'docx'];

/** What an importer gives back to the judge: enough to see whether an entity got through. */
export interface ImportOutcome {
  /** The model the importer produced, as text (JSON), to look for entity content in. */
  model: string;
  /** What the reader reported cutting (the loss items of the import limits: label and count), for the reader-budget kinds. */
  cuts?: Array<{ label: string; count: number }>;
  /** What the result held, counted from it, for the reader-budget kinds (see `KeptName`). */
  kept?: Partial<Record<KeptName, number>>;
}

/** The real importer of a format: resolves with its result, rejects with what it threw. */
export type Importer = (bytes: Uint8Array) => Promise<ImportOutcome>;

/** The time bound of one probe, in ms, and the memory bound (growth over the start of the probe), in bytes, of a probe that exceeds no limit. */
export const TIME_BOUND_MS = 30_000;
export const MEMORY_BOUND_BYTES = 64 * 1024 * 1024;
/** What every derived bound adds for the runtime's own noise (module loading, garbage not yet collected): no shipped limit covers it. */
export const SLACK_BYTES = 32 * 1024 * 1024;

/**
 * The shipped limits the probes read (`DEFAULT_IMPORT_LIMITS` of the built importers): the seven the container probes derive their bounds from
 * by name, and every other limit the importers ship under its own name, so that the row counts all of them from the built package.
 */
export interface ShippedLimits {
  [name: string]: number;
  maxPackageBytes: number;
  maxEntries: number;
  maxTotalBytes: number;
  maxPartBytes: number;
  maxXmlPartBytes: number;
  maxRatio: number;
  ratioFloorBytes: number;
}

/** What a probe's memory growth may be, and what that is derived from (the text goes on the page and in the row, so it holds no measured figure). */
export interface MemoryBound {
  bytes: number;
  basis: string;
}
/** What an inert entity file may produce: the model must stay under this many characters. */
export const MODEL_BOUND_CHARS = 1_000_000;
/** The text an entity holds in the probes: it must never be found in a model. */
export const ENTITY_MARKER = 'EXPANDEDENTITYMARKER';

const MB = 1024 * 1024;
const mb = (n: number): string => `${Math.round((n / MB) * 10) / 10} MB`;
const plus = (bytes: number, basis: string): MemoryBound => ({ bytes: bytes + SLACK_BYTES, basis: `${basis}, plus ${mb(SLACK_BYTES)} for the runtime` });

// ---- the base packages (the smallest valid package each importer reads) --------------------------------------------------

/** The main part of a format's base package, with the text the entity probes put their reference in. */
function mainPart(format: SafetyFormat, doctype: string, text: string): string {
  if (format === 'xlsx')
    return `${XML}${doctype}<worksheet xmlns="${NS_MAIN}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c></row></sheetData></worksheet>`;
  if (format === 'pptx')
    return `${XML}${doctype}<p:sld xmlns:a="${NS_DRAW}" xmlns:p="${NS_PRES}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;
  return `${XML}${doctype}<w:document xmlns:w="${NS_WORD}"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`;
}

/** The parts of the base package of a format: small, valid, and read by the importer without any warning that matters. */
export function basePackage(format: SafetyFormat, doctype = '', text = 'hello'): ZipPart[] {
  const main = mainPart(format, doctype, text);
  if (format === 'xlsx')
    return [
      { name: '[Content_Types].xml', data: content([['xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'], ['xl/worksheets/sheet1.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml']]) },
      { name: '_rels/.rels', data: rels([['rId1', 'officeDocument', 'xl/workbook.xml']]) },
      { name: 'xl/workbook.xml', data: `${XML}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_OD}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>` },
      { name: 'xl/_rels/workbook.xml.rels', data: rels([['rId1', 'worksheet', 'worksheets/sheet1.xml']]) },
      { name: 'xl/worksheets/sheet1.xml', data: main },
    ];
  if (format === 'pptx')
    return [
      { name: '[Content_Types].xml', data: content([['ppt/presentation.xml', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'], ['ppt/slides/slide1.xml', 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml']]) },
      { name: '_rels/.rels', data: rels([['rId1', 'officeDocument', 'ppt/presentation.xml']]) },
      { name: 'ppt/presentation.xml', data: `${XML}<p:presentation xmlns:a="${NS_DRAW}" xmlns:r="${NS_OD}" xmlns:p="${NS_PRES}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/></p:presentation>` },
      { name: 'ppt/_rels/presentation.xml.rels', data: rels([['rId1', 'slide', 'slides/slide1.xml']]) },
      { name: 'ppt/slides/slide1.xml', data: main },
    ];
  return [
    { name: '[Content_Types].xml', data: content([['word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml']]) },
    { name: '_rels/.rels', data: rels([['rId1', 'officeDocument', 'word/document.xml']]) },
    { name: 'word/document.xml', data: main },
  ];
}

/** A part name no importer reads that is not XML (so the XML part limit does not apply to it). */
const BLOB: Record<SafetyFormat, string> = { xlsx: 'xl/media/blob.bin', pptx: 'ppt/media/blob.bin', docx: 'word/media/blob.bin' };

// ---- the matrix ---------------------------------------------------------------------------------------------------------

export type SafetyKindId =
  | 'bomb-ratio'
  | 'bomb-forged-header'
  | 'bomb-total'
  | 'too-many-entries'
  | 'entity-bomb'
  | 'external-entity'
  | 'traversal-dotdot'
  | 'traversal-nested'
  | 'traversal-shadow'
  | 'traversal-shadow-root-rels'
  | 'traversal-shadow-part-rels'
  | 'traversal-dot-segment'
  | 'traversal-dot-shadow'
  | 'traversal-dot-root-rels'
  | 'traversal-empty-segment-shadow'
  | 'traversal-local-name'
  | 'duplicate-name'
  | 'bomb-part-size'
  | 'bomb-xml-part-size'
  | 'oversized-package'
  | 'entries-at-limit'
  | 'overlong-dotdot-shadow-node'
  | 'overlong-dotdot-shadow-browser'
  | 'overlong-duplicate-name-node'
  | 'overlong-duplicate-name-browser'
  | 'overlong-letter-duplicate-node'
  | 'overlong-letter-duplicate-browser'
  | 'overlong-non-ascii-node'
  | 'overlong-non-ascii-browser'
  | 'absolute-path'
  | 'drive-letter'
  | 'backslash'
  | 'encrypted-container'
  | 'encrypted-entry'
  | 'legacy-binary'
  | 'binary-workbook'
  | 'truncated'
  /** A file over one reader budget (`budget-maxTotalCells`): one for each limit that is not the safe zip's. */
  | `budget-${string}`;

/** What counts as the right end of a kind. */
export type Expect =
  | { how: 'reject'; codes: string[]; says: RegExp }
  | { how: 'inert' }
  /** A file at a limit, which is within it: it must be read (a refusal is a finding), and within its memory bound. */
  | { how: 'accept' }
  /**
   * A file over a budget that degrades by design: the reader must read it, cut what is over the limit and say so (a loss item with this label),
   * and what the result holds must not pass the limits named (each count of `kept` against its shipped limit). A refusal, or an error that is
   * not an `ImportError`, is a finding.
   */
  | { how: 'cut'; label: string; kept: Array<{ name: KeptName; limit: string }> };

export interface SafetyKind {
  id: SafetyKindId;
  /** What it is, for the page. */
  what: string;
  expect: Expect;
  /** Text the file carries in a part that must not be read: when a file is read and the model holds it, the cell says so. */
  marker?: string;
  /** Run the probe with the zip library's own UTF-8 decoder (what a browser has, with no `Buffer`) instead of Node's. */
  decode?: 'browser';
  /** How far memory may grow over the probe, from the shipped limit the kind tests; a kind without one is held to `MEMORY_BOUND_BYTES`. */
  memory?(limits: ShippedLimits): MemoryBound;
  /** The shipped limits (names in `DEFAULT_IMPORT_LIMITS`) the file exceeds or sits at: each is probed when a cell of the kind applies with a derived bound. */
  limits?: string[];
  /** Run the probe in a process of its own (`SafetyRuntime.isolated`): a probe that allocates by the gigabyte must not start from the heap another left. */
  isolated?: true;
  /** The package for a format, or the reason the kind does not apply to it. `limits` are the shipped ones, when the run was given them. */
  build(format: SafetyFormat, scratch: string, limits?: ShippedLimits): { bytes: Uint8Array } | { notApplicable: string };
}

const doctypeBomb = (): string => {
  const levels = Array.from({ length: 9 }, (_, i) => `<!ENTITY lol${i + 1} "${Array(10).fill(`&lol${i};`).join('')}">`).join('');
  return `<!DOCTYPE bomb [<!ENTITY lol0 "${ENTITY_MARKER}">${levels}]>`;
};

/** The entity references go in the text of the main part, so the importer meets them where it reads text. */
const BOMB_TEXT = '&lol9;';

/** The text the shadowing part of the traversal probes carries: when it is in the model, the entry replaced a real part. */
export const SHADOW_MARKER = 'SHADOWPARTMARKER';

const utf8 = (text: string): number[] => [...Buffer.from(text, 'utf8')];
/** `text` with every ASCII character written as the two-byte form of UTF-8 that is not allowed (`.` as `C0 AE`, `/` as `C0 AF`, `x` as `C1 B8`). */
const overlong = (text: string): number[] => [...text].flatMap((c) => [0xc0 | (c.charCodeAt(0) >> 6), 0x80 | (c.charCodeAt(0) & 0x3f)]);

/** The main part of a format's base package, and the directory it is in. */
const mainOf = (format: SafetyFormat): { name: string; dir: string; rest: string } => {
  const parts = basePackage(format);
  const name = parts[parts.length - 1].name;
  const dir = name.split('/')[0];
  return { name, dir, rest: name.slice(dir.length + 1) };
};

/**
 * Names in the overlong UTF-8 forms that the zip library's own decoder (no `Buffer`: a browser) reads as the characters they spell and
 * Node's reads as U+FFFD: the same file lists other names in the two runtimes. Each shape is a kind run in both decode paths, so
 * the traversal clause of the row is evidenced in each of them. Each carries the shadow marker: when it is in the model, the entry
 * replaced a real part.
 */
const OVERLONG_SHAPES: Array<{ id: string; what: string; name: (f: SafetyFormat) => number[]; first?: ZipPart }> = [
  {
    id: 'overlong-dotdot-shadow',
    what: 'an overlong `..` that shadows the main part (`<dir>/<C0 AE C0 AE>/<main part>`)',
    name: (f) => [...utf8(`${mainOf(f).dir}/`), ...overlong('..'), ...utf8(`/${mainOf(f).name}`)],
  },
  {
    id: 'overlong-duplicate-name',
    what: 'an overlong spelling of the main part\'s name (every character in its two-byte form), after the real one',
    name: (f) => overlong(mainOf(f).name),
  },
  {
    id: 'overlong-letter-duplicate',
    what: 'the main part\'s name with one letter and the slash in their overlong forms, after the real one',
    name: (f) => [...overlong(mainOf(f).name[0]), ...utf8(mainOf(f).dir.slice(1)), ...overlong('/'), ...utf8(mainOf(f).rest)],
  },
  {
    id: 'overlong-non-ascii',
    what: 'a valid non-ASCII entry (`é/ü.xml`) and an overlong spelling of the main part\'s name, after the real one',
    name: (f) => overlong(mainOf(f).name),
    first: { name: 'é/ü.xml', data: 'x' },
  },
];

const OVERLONG_KINDS: SafetyKind[] = OVERLONG_SHAPES.flatMap((shape) =>
  (['node', 'browser'] as const).map(
    (decoder): SafetyKind => ({
      id: `${shape.id}-${decoder}` as SafetyKindId,
      what: `${shape.what}, read with ${decoder === 'node' ? "Node's UTF-8 decoder" : "the zip library's own UTF-8 decoder (no `Buffer`)"}`,
      expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
      marker: SHADOW_MARKER,
      ...(decoder === 'browser' ? { decode: 'browser' as const } : {}),
      build: (f) => ({
        bytes: buildZip([...(shape.first === undefined ? [] : [shape.first]), ...basePackage(f), { name: 'overlong', nameBytes: shape.name(f), data: mainPart(f, '', SHADOW_MARKER) }]),
      }),
    })
  )
);

/** Why a reader budget has no cell for the other formats: `ImportLimits` lists each as XLSX only, and a test reads the sources of the other two importers for every one of them. */
const XLSX_ONLY = 'a budget of the XLSX reader (`ImportLimits` lists it as XLSX only): the presentation and document importers do not read it';

/**
 * One kind for each reader budget of `probe-budgets.ts`: a file that goes over the limit by a small margin, in a process of its own, read by the
 * reader with the shipped limits. The reader degrades by design at these (it keeps what is within the limit and reports the rest as a loss item),
 * so the end that is judged is the cut and what the result holds, and the memory bound is what the limit says one unit of it may cost.
 */
const BUDGET_KINDS: SafetyKind[] = BUDGETS.map(
  (spec): SafetyKind => ({
    id: `budget-${spec.limit}`,
    what: spec.what,
    expect: { how: 'cut', label: spec.cut, kept: spec.kept ?? [] },
    limits: [spec.limit],
    isolated: true,
    memory: (l) =>
      plus(
        l[spec.limit] * spec.cost.bytes * spec.cost.times,
        `${l[spec.limit]} ${spec.cost.unit} at ${spec.cost.basis}${spec.cost.times === 1 ? '' : `, ${spec.cost.times} times that for the part being read and the allocator`}`
      ),
    build: (f, _scratch, l) =>
      f !== 'xlsx' ? { notApplicable: XLSX_ONLY } : l === undefined ? { notApplicable: 'the shipped limits were not given' } : { bytes: buildZip(spec.build(l)) },
  })
);

export const KINDS: SafetyKind[] = [
  {
    id: 'bomb-ratio',
    what: 'zip bomb by ratio: one part of 24 MB of zeros (about 1,000:1), headers honest',
    expect: { how: 'reject', codes: ['size-limit'], says: /too large.*compression ratio/ },
    limits: ['maxRatio', 'ratioFloorBytes'],
    memory: (l) => plus(l.ratioFloorBytes, `the ratio floor (${mb(l.ratioFloorBytes)}, under which a part's ratio is not judged)`),
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: BLOB[f], data: { zeros: 24 * MB } }]) }),
  },
  {
    id: 'bomb-forged-header',
    what: 'zip bomb with a forged header: 24 MB of zeros whose headers declare 1 MB',
    expect: { how: 'reject', codes: ['size-limit', 'corrupt'], says: /too large|damaged/ },
    memory: () => plus(MB, 'the size the header declares (1 MB), which the streaming guard enforces'),
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: BLOB[f], data: { zeros: 24 * MB }, declaredSize: MB }]) }),
  },
  {
    id: 'bomb-total',
    what: 'zip bomb by total size, forged headers: three parts of 2.2 MB declaring 400 MB each (1,200 MB, each within the part limit and under 200:1)',
    expect: { how: 'reject', codes: ['size-limit'], says: /too large.*content.*limit of 1024 MB/ },
    limits: ['maxTotalBytes'],
    memory: (l) => plus(l.maxTotalBytes / 16, `1/16 of the total size limit (${mb(l.maxTotalBytes)})`),
    build: (f) => ({
      bytes: buildZip([
        ...basePackage(f),
        ...[1, 2, 3].map((n) => ({ name: BLOB[f].replace('blob', `blob${n}`), data: { noise: Math.floor(2.2 * MB) }, declaredSize: 400 * MB })),
      ]),
    }),
  },
  {
    id: 'too-many-entries',
    what: 'a package of 20,001 entries (the limit is 20,000)',
    expect: { how: 'reject', codes: ['size-limit'], says: /too large.*number of entries \(20001\).*limit of 20000/ },
    limits: ['maxEntries'],
    memory: (l) => plus(l.maxEntries * 1024, `1 KB for each of the ${l.maxEntries} entries the limit allows`),
    build: (f) => ({ bytes: buildZip(manyEntries(basePackage(f), 20_001 - basePackage(f).length)) }),
  },
  {
    id: 'entity-bomb',
    what: 'XML entity bomb (nested entities, 10^9 expansions) in the main part',
    expect: { how: 'inert' },
    memory: (l) => plus(l.maxXmlPartBytes / 4, `1/4 of the XML part limit (${mb(l.maxXmlPartBytes)}), which an expansion would pass`),
    build: (f) => ({ bytes: buildZip(basePackage(f, doctypeBomb(), BOMB_TEXT)) }),
  },
  {
    id: 'external-entity',
    what: 'XML external entity (a SYSTEM entity naming a local file that holds a marker)',
    expect: { how: 'inert' },
    build: (f, scratch) => {
      const file = path.join(scratch, 'secret.txt');
      writeFileSync(file, ENTITY_MARKER);
      return { bytes: buildZip(basePackage(f, `<!DOCTYPE x [<!ENTITY xxe SYSTEM "${pathToFileURL(file).href}">]>`, '&xxe;')) };
    },
  },
  {
    id: 'traversal-dotdot',
    what: 'path traversal: an entry named `../evil.xml`',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: '../evil.xml', data: '<a/>' }]) }),
  },
  {
    id: 'traversal-nested',
    what: 'path traversal: an entry that climbs out of its part directory (`<dir>/../../evil.xml`)',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: `${basePackage(f)[2].name.split('/')[0]}/../../evil.xml`, data: '<a/>' }]) }),
  },
  {
    id: 'traversal-shadow',
    what: 'path traversal that shadows a part: the main part, then an entry that names it through `..` (`word/../word/document.xml`) and carries a marker',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    marker: SHADOW_MARKER,
    build: (f) => {
      const parts = basePackage(f);
      const main = parts[parts.length - 1].name;
      return { bytes: buildZip([...parts, { name: `${main.split('/')[0]}/../${main}`, data: mainPart(f, '', SHADOW_MARKER) }]) };
    },
  },
  {
    id: 'traversal-shadow-root-rels',
    what: 'path traversal that shadows the root relationships: `../_rels/.rels`, after the real one, with no relationship in it',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: '../_rels/.rels', data: rels([]) }]) }),
  },
  {
    id: 'traversal-shadow-part-rels',
    what: 'path traversal that shadows the relationships of the main part (`xl/../xl/_rels/workbook.xml.rels`), after the real ones, with no relationship in it',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => {
      const real = basePackage(f).find((p) => p.name.endsWith('.rels') && p.name !== '_rels/.rels');
      return real === undefined
        ? { notApplicable: 'the smallest valid document has no relationships part besides the root one, which the previous kind shadows' }
        : { bytes: buildZip([...basePackage(f), { name: `${real.name.split('/')[0]}/../${real.name}`, data: rels([]) }]) };
    },
  },
  {
    id: 'traversal-dot-segment',
    what: 'a dot segment: an entry named `./evil.xml`',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: './evil.xml', data: '<a/>' }]) }),
  },
  {
    id: 'traversal-dot-shadow',
    what: 'a dot segment that shadows a part: the main part, then an entry that names it through `.` (`word/./document.xml`) and carries a marker',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    marker: SHADOW_MARKER,
    build: (f) => {
      const parts = basePackage(f);
      const main = parts[parts.length - 1].name;
      const dir = main.split('/')[0];
      return { bytes: buildZip([...parts, { name: `${dir}/./${main.slice(dir.length + 1)}`, data: mainPart(f, '', SHADOW_MARKER) }]) };
    },
  },
  {
    id: 'traversal-dot-root-rels',
    what: 'a dot segment that shadows the root relationships: `./_rels/.rels`, after the real one, with no relationship in it',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: './_rels/.rels', data: rels([]) }]) }),
  },
  {
    id: 'traversal-empty-segment-shadow',
    what: 'an empty segment that shadows a part: the main part, then an entry that names it with a doubled slash (`word//document.xml`) and carries a marker',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    marker: SHADOW_MARKER,
    build: (f) => {
      const parts = basePackage(f);
      const main = parts[parts.length - 1].name;
      const dir = main.split('/')[0];
      return { bytes: buildZip([...parts, { name: `${dir}//${main.slice(dir.length + 1)}`, data: mainPart(f, '', SHADOW_MARKER) }]) };
    },
  },
  {
    id: 'traversal-local-name',
    what: 'a name only the local header gives: an entry whose central-directory name is `evil.xml` and whose local header says `../evil.xml` (the zip library loads an entry under its local name)',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: 'evil.xml', localName: '../evil.xml', data: '<a/>' }]) }),
  },
  {
    id: 'duplicate-name',
    what: 'two entries with one name: the main part, then the main part again with a marker (the library keeps the last)',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    marker: SHADOW_MARKER,
    build: (f) => {
      const parts = basePackage(f);
      return { bytes: buildZip([...parts, { name: parts[parts.length - 1].name, data: mainPart(f, '', SHADOW_MARKER) }]) };
    },
  },
  {
    id: 'bomb-part-size',
    what: 'a part over the part limit, forged header: one part of 2 MB declaring 100 MB over the limit',
    expect: { how: 'reject', codes: ['size-limit'], says: /too large.*limit of 500 MB/ },
    limits: ['maxPartBytes'],
    memory: (l) => plus(l.maxPartBytes / 16, `1/16 of the part size limit (${mb(l.maxPartBytes)})`),
    build: (f, _scratch, l) =>
      l === undefined
        ? { notApplicable: 'the shipped limits were not given' }
        : { bytes: buildZip([...basePackage(f), { name: BLOB[f], data: { noise: 2 * MB }, declaredSize: l.maxPartBytes + 100 * MB }]) },
  },
  {
    id: 'bomb-xml-part-size',
    what: 'an XML part over the XML part limit, forged header: an `.xml` part of 2 MB declaring 40 MB over the limit',
    expect: { how: 'reject', codes: ['size-limit'], says: /too large.*limit of 256 MB/ },
    limits: ['maxXmlPartBytes'],
    memory: (l) => plus(l.maxXmlPartBytes / 16, `1/16 of the XML part size limit (${mb(l.maxXmlPartBytes)})`),
    build: (f, _scratch, l) =>
      l === undefined
        ? { notApplicable: 'the shipped limits were not given' }
        : { bytes: buildZip([...basePackage(f), { name: BLOB[f].replace('blob.bin', 'big.xml'), data: { noise: 2 * MB }, declaredSize: l.maxXmlPartBytes + 40 * MB }]) },
  },
  {
    id: 'oversized-package',
    what: 'a file over the package size limit: one byte past it, starting like a zip',
    expect: { how: 'reject', codes: ['size-limit'], says: /too large.*limit of 100 MB/ },
    limits: ['maxPackageBytes'],
    memory: (l) => plus(0, `nothing beyond the ${mb(l.maxPackageBytes + 1)} file itself, which is built before the probe`),
    build: (_f, _scratch, l) => {
      if (l === undefined) return { notApplicable: 'the shipped limits were not given' };
      const bytes = new Uint8Array(l.maxPackageBytes + 1);
      bytes.set([0x50, 0x4b, 3, 4]);
      return { bytes };
    },
  },
  {
    id: 'entries-at-limit',
    what: 'a package with exactly as many entries as the limit allows (20,000), which is within it',
    expect: { how: 'accept' },
    limits: ['maxEntries'],
    memory: (l) => plus(l.maxEntries * 4096, `4 KB for each of the ${l.maxEntries} entries read`),
    build: (f, _scratch, l) => (l === undefined ? { notApplicable: 'the shipped limits were not given' } : { bytes: buildZip(manyEntries(basePackage(f), l.maxEntries - basePackage(f).length)) }),
  },
  ...OVERLONG_KINDS,
  {
    id: 'absolute-path',
    what: 'an entry with an absolute path (`/etc/evil.xml`)',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: '/etc/evil.xml', data: '<a/>' }]) }),
  },
  {
    id: 'drive-letter',
    what: 'an entry with a drive letter (`C:/evil.xml`)',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: 'C:/evil.xml', data: '<a/>' }]) }),
  },
  {
    id: 'backslash',
    what: 'an entry with a backslash in its name (`word\\..\\evil.xml`)',
    expect: { how: 'reject', codes: ['corrupt'], says: /unsafe.*invalid path/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: 'word\\..\\evil.xml', data: '<a/>' }]) }),
  },
  {
    id: 'encrypted-container',
    what: 'an encrypted package: a compound file holding `EncryptionInfo` and `EncryptedPackage` streams',
    expect: { how: 'reject', codes: ['encrypted'], says: /password/ },
    build: () => ({ bytes: buildOle(['EncryptionInfo', 'EncryptedPackage']) }),
  },
  {
    id: 'encrypted-entry',
    what: 'a zip whose entry has the encrypted flag set',
    expect: { how: 'reject', codes: ['encrypted'], says: /password/ },
    build: (f) => {
      const parts = basePackage(f);
      parts[parts.length - 1] = { ...parts[parts.length - 1], encrypted: true };
      return { bytes: buildZip(parts) };
    },
  },
  {
    id: 'legacy-binary',
    what: 'a legacy binary Office file (.xls, .ppt, .doc): a compound file with no encryption streams',
    expect: { how: 'reject', codes: ['legacy-binary'], says: /legacy binary/ },
    build: () => ({ bytes: buildOle(['Workbook']) }),
  },
  {
    id: 'binary-workbook',
    what: 'a binary workbook (.xlsb): a zip with `xl/workbook.bin`',
    expect: { how: 'reject', codes: ['legacy-binary'], says: /binary Excel workbook/ },
    build: (f) =>
      f === 'xlsx'
        ? { bytes: buildZip([...basePackage(f), { name: 'xl/workbook.bin', data: 'x' }]) }
        : { notApplicable: 'the binary package layout (.xlsb) exists for workbooks only; presentations and documents have no such variant' },
  },
  {
    id: 'truncated',
    what: 'a truncated zip: a valid package cut in half',
    expect: { how: 'reject', codes: ['corrupt'], says: /damaged/ },
    build: (f) => {
      const whole = buildZip(basePackage(f));
      return { bytes: whole.slice(0, Math.floor(whole.length / 2)) };
    },
  },
  ...BUDGET_KINDS,
];

// ---- what is observed, not judged ----------------------------------------------------------------------------------------

/**
 * Files the bar does not name (it names bomb, entity, traversal, encrypted and legacy files): what each importer does with them is
 * recorded on the page, and no verdict is given, so they never change the row.
 */
export interface Observation {
  id: string;
  what: string;
  /** Text the file carries that tells which of two parts was read. */
  marker?: string;
  build(format: SafetyFormat): { bytes: Uint8Array };
}

export const DUPLICATE_MARKER = 'LATERDUPLICATEMARKER';

export const OBSERVATIONS: Observation[] = [
  {
    id: 'symlink-entry',
    what: 'an entry that is a symbolic link (unix mode 120777 in the external attributes)',
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: BLOB[f].replace('blob.bin', 'link'), data: '/etc/hostname', unixMode: 0o120777 }]) }),
  },
  {
    id: 'nested-zip',
    what: 'a zip inside the package, as an unused part (a whole valid package)',
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: BLOB[f].replace('blob.bin', 'inner.zip'), data: buildZip(basePackage(f)) }]) }),
  },
  {
    id: 'deep-xml',
    what: 'the main part with 20,000 nested elements',
    build: (f) => ({ bytes: buildZip(basePackage(f, '', `hello${'<d>'.repeat(20_000)}${'</d>'.repeat(20_000)}`)) }),
  },
  {
    id: 'traversal-only',
    what: 'a zip whose only entry is `../evil.xml`',
    build: () => ({ bytes: buildZip([{ name: '../evil.xml', data: '<a/>' }]) }),
  },
];

export interface ObservedCell {
  format: SafetyFormat;
  observation: string;
  what: string;
  /** `read` (with what the marker shows) or `refused` with the error. */
  result: string;
}

async function observe(importers: Record<SafetyFormat, Importer>, observations: Observation[]): Promise<ObservedCell[]> {
  const cells: ObservedCell[] = [];
  for (const o of observations) {
    for (const format of SAFETY_FORMATS) {
      let result: string;
      try {
        const { model } = await importers[format](o.build(format).bytes);
        result = `read${o.marker === undefined ? '' : model.includes(o.marker) ? '; the later entry is the one in the model' : '; the earlier entry is the one in the model'}`;
      } catch (e) {
        const t = describeThrown(e);
        result = `refused: ${t.name} ${String(t.code)}: ${t.message}`;
      }
      cells.push({ format, observation: o.id, what: o.what, result });
    }
  }
  return cells;
}

// ---- running ------------------------------------------------------------------------------------------------------------

export type CellVerdict =
  | 'rejected'
  | 'read-inert'
  /** Over a budget that degrades by design: read, cut at the limit and reported. */
  | 'cut'
  | 'not-applicable'
  | 'read-through'
  | 'wrong-error'
  | 'expanded'
  | 'oversized-model'
  | 'out-of-bounds';

export interface SafetyCell {
  format: SafetyFormat;
  kind: SafetyKindId;
  what: string;
  verdict: CellVerdict;
  /** What happened, for the page: the code and the message, or the reason. */
  detail: string;
  /** Measured, not printed on the generated pages (they differ from run to run). */
  elapsedMs: number;
  growthBytes: number;
  /** What the growth was held to, and what that comes from (printed: it is the same every run). */
  allowedBytes: number;
  basis: string;
}

export interface Control {
  format: SafetyFormat;
  ok: boolean;
  detail: string;
}

export interface SafetyReport {
  controls: Control[];
  cells: SafetyCell[];
  /** What the importers do with the files the bar does not name; no verdict. */
  observed?: ObservedCell[];
  /** Set when the run was given the shipped limits: the bounds of the cells are then derived from them. */
  limits?: ShippedLimits;
}

export interface Caught {
  name: string;
  code: unknown;
  message: string;
}

export const describeThrown = (e: unknown): Caught => ({
  name: e instanceof Error ? e.name : typeof e,
  code: (e as { code?: unknown } | null)?.code,
  message: e instanceof Error ? e.message : String(e),
});

/** The peak resident size of this process as the kernel keeps it (`VmHWM`), or `undefined` where there is no `/proc`. */
export function peakRssBytes(): number | undefined {
  try {
    const found = /VmHWM:\s+(\d+) kB/.exec(readFileSync('/proc/self/status', 'utf8'));
    return found === null ? undefined : Number(found[1]) * 1024;
  } catch {
    return undefined;
  }
}

/** Start the peak again from the current size (Linux: `5` to `clear_refs`); false where that is not allowed. */
export function resetPeakRss(): boolean {
  try {
    writeFileSync('/proc/self/clear_refs', '5');
    return true;
  } catch {
    return false;
  }
}

// a garbage collection before each probe, so what the last one left is not counted against this one (`gc` is only there once the flag is set)
v8.setFlagsFromString('--expose-gc');
const collectGarbage = vm.runInNewContext('gc') as () => void;

/**
 * Run `work` and report how long it took and how far resident memory grew over its start at the peak. The peak is the kernel's own
 * high-water mark, restarted at the start of the probe (so an allocation made and freed between two samples, and what an earlier probe
 * peaked at, are not missed or counted); where that cannot be restarted the peak is the largest of samples taken each few ms.
 */
export async function measure<T>(work: () => Promise<T>): Promise<{ value: T; elapsedMs: number; growthBytes: number }> {
  collectGarbage();
  const base = process.memoryUsage().rss;
  const restarted = resetPeakRss();
  let peak = 0;
  const sample = (): void => {
    peak = Math.max(peak, process.memoryUsage().rss - base);
  };
  const timer = setInterval(sample, 5);
  const t0 = Date.now();
  try {
    const value = await work();
    const elapsedMs = Date.now() - t0;
    sample();
    const kernel = restarted ? peakRssBytes() : undefined;
    return { value, elapsedMs, growthBytes: kernel === undefined ? peak : Math.max(peak, kernel - base) };
  } finally {
    clearInterval(timer);
  }
}

/** Whether a verdict is an end the kind expects (a refusal that was due, an inert read, a documented cut). */
export const isExpected = (verdict: CellVerdict): boolean => verdict === 'rejected' || verdict === 'read-inert' || verdict === 'cut';

/** Judge a file over a budget that degrades: the cut must be reported, and the result must hold no more than the limits allow. */
function judgeCut(expect: Extract<Expect, { how: 'cut' }>, outcome: ImportOutcome, limits: ShippedLimits | undefined): { verdict: CellVerdict; detail: string } {
  if (limits === undefined) throw new Error('judging a cut needs the shipped limits');
  const reported = outcome.cuts ?? [];
  const cut = reported.find((c) => c.label === expect.label);
  if (cut === undefined) return { verdict: 'read-through', detail: `read without the cut: no loss item "${expect.label}" (reported: ${reported.length === 0 ? 'none' : reported.map((c) => c.label).join(', ')})` };
  const held: string[] = [];
  for (const { name, limit } of expect.kept) {
    const have = outcome.kept?.[name];
    if (have === undefined) return { verdict: 'wrong-error', detail: `the importer did not count the ${name} the result holds` };
    if (have > limits[limit]) return { verdict: 'read-through', detail: `cut and reported, but the result holds ${have} ${name} over ${limit} (${limits[limit]})` };
    held.push(`${name} ${have} within ${limit} (${limits[limit]})`);
  }
  return { verdict: 'cut', detail: `cut as documented: ${expect.label} (${cut.count})${held.length === 0 ? '' : `; the result holds ${held.join(', ')}`}` };
}

/** Judge one probe's end: what the importer did against what the kind expects. Pure, so the tests can feed it any outcome. `limits` are the shipped ones (a cut is judged against them). */
export function judge(kind: SafetyKind, outcome: { outcome: ImportOutcome } | { threw: Caught }, limits?: ShippedLimits): { verdict: CellVerdict; detail: string } {
  const expect = kind.expect;
  if ('threw' in outcome) {
    const { name, code, message } = outcome.threw;
    const named = name === 'ImportError' && typeof code === 'string' && message.trim() !== '';
    const shown = `${name} ${String(code)}: ${message}`;
    if (!named) return { verdict: 'wrong-error', detail: `not a named ImportError: ${shown}` };
    if (expect.how === 'inert') return { verdict: 'rejected', detail: shown };
    if (expect.how === 'accept') return { verdict: 'wrong-error', detail: `refused although it is within the limit: ${shown}` };
    if (expect.how === 'cut') return { verdict: 'wrong-error', detail: `refused where the reader cuts what is over the limit and reads on: ${shown}` };
    if (!expect.codes.includes(code as string)) return { verdict: 'wrong-error', detail: `code ${String(code)} where ${expect.codes.join(' or ')} was expected: ${message}` };
    if (!expect.says.test(message)) return { verdict: 'wrong-error', detail: `message does not say why (${String(expect.says)}): ${message}` };
    return { verdict: 'rejected', detail: `${String(code)}: ${message}` };
  }
  const model = outcome.outcome.model;
  if (expect.how === 'cut') return judgeCut(expect, outcome.outcome, limits);
  if (expect.how === 'accept') return { verdict: 'read-inert', detail: 'read, as it is within the limit' };
  if (expect.how === 'reject')
    return { verdict: 'read-through', detail: `the importer read the file without refusing it${kind.marker !== undefined && model.includes(kind.marker) ? `; the marker of the \`..\`-named entry is in the model: it replaced a real part` : ''}` };
  if (model.includes(ENTITY_MARKER)) return { verdict: 'expanded', detail: 'the content of an entity is in the model' };
  if (model.length > MODEL_BOUND_CHARS) return { verdict: 'oversized-model', detail: `the model is ${model.length} characters` };
  return { verdict: 'read-inert', detail: 'read, with no entity content in the model' };
}

/** What one probe did in a process of its own: its end, how long the import took and how far resident memory grew over the start of it, at the peak. */
export interface IsolatedRun {
  value: { outcome: ImportOutcome } | { threw: Caught };
  elapsedMs: number;
  growthBytes: number;
}

/** What the run is given from outside the harness: the shipped limits, and a way to run a probe with the zip library's own UTF-8 decoder. */
export interface SafetyRuntime {
  limits?: ShippedLimits;
  /** Run the package of a kind marked `isolated` through the reader in a process of its own, and give back what it did and what it grew by. */
  isolated?(bytes: Uint8Array): Promise<IsolatedRun>;
  /** Run `run` with the zip library decoding names with its own decoder (`browser` true) or Node's (false), and put it back after. */
  withDecoder?<T>(browser: boolean, run: () => Promise<T>): Promise<T>;
}

/**
 * The limits the kinds name (`limits`, and the counts a cut is held to) that the shipped list does not have: a kind that names one that does not exist
 * would otherwise count as nothing without a word, as if it covered a limit.
 */
export function unknownLimits(kinds: SafetyKind[], shipped: ShippedLimits): string[] {
  const listed = Object.keys(shipped);
  return kinds.flatMap((k) => [...(k.limits ?? []), ...(k.expect.how === 'cut' ? k.expect.kept.map((c) => c.limit) : [])].filter((name) => !listed.includes(name)).map((name) => `${k.id}: ${name}`));
}

/** The time bound of a probe that is a reader budget, in ms: the slowest takes a quarter of it on an idle machine, and the checks run on shared ones. */
export const BUDGET_TIME_BOUND_MS = 90_000;

/** Run the whole matrix: a control per format, then every kind for every format. Sequential, so the memory of one probe is not another's. */
export async function runSafety(
  importers: Record<SafetyFormat, Importer>,
  kinds: SafetyKind[] = KINDS,
  bounds: { timeMs: number; memoryBytes: number } = { timeMs: TIME_BOUND_MS, memoryBytes: MEMORY_BOUND_BYTES },
  observations: Observation[] = OBSERVATIONS,
  runtime: SafetyRuntime = {}
): Promise<SafetyReport> {
  if (runtime.limits !== undefined) {
    const unknown = unknownLimits(kinds, runtime.limits);
    if (unknown.length > 0) throw new Error(`a kind names a limit the importers do not ship: ${unknown.join(', ')}`);
  }
  const scratch = mkdtempSync(path.join(tmpdir(), 'safety-'));
  try {
    const controls: Control[] = [];
    for (const format of SAFETY_FORMATS) {
      try {
        await importers[format](buildZip(basePackage(format)));
        controls.push({ format, ok: true, detail: 'a small valid package is read' });
      } catch (e) {
        controls.push({ format, ok: false, detail: `a small valid package is refused: ${describeThrown(e).message}` });
      }
    }
    const cells: SafetyCell[] = [];
    for (const kind of kinds) {
      for (const format of SAFETY_FORMATS) {
        const built = kind.build(format, scratch, runtime.limits);
        if ('notApplicable' in built) {
          cells.push({ format, kind: kind.id, what: kind.what, verdict: 'not-applicable', detail: built.notApplicable, elapsedMs: 0, growthBytes: 0, allowedBytes: 0, basis: '' });
          continue;
        }
        const browser = kind.decode === 'browser';
        if (browser && runtime.withDecoder === undefined) throw new Error(`${kind.id} needs the zip library's own decoder and the run has no way to switch to it`);
        if (kind.isolated === true && runtime.isolated === undefined) throw new Error(`${kind.id} runs in a process of its own and the run has no way to start one`);
        const allowed: MemoryBound = runtime.limits !== undefined && kind.memory !== undefined ? kind.memory(runtime.limits) : { bytes: bounds.memoryBytes, basis: `a constant of ${mb(bounds.memoryBytes)} (this file exceeds no limit)` };
        const timeMs = kind.isolated === true ? Math.max(bounds.timeMs, BUDGET_TIME_BOUND_MS) : bounds.timeMs;
        const probe = async () => {
          try {
            return { outcome: await importers[format](built.bytes) };
          } catch (e) {
            return { threw: describeThrown(e) };
          }
        };
        const run =
          kind.isolated === true
            ? await (runtime.isolated as NonNullable<SafetyRuntime['isolated']>)(built.bytes)
            : await measure(() => (runtime.withDecoder === undefined ? probe() : runtime.withDecoder(browser, probe)));
        const judged = judge(kind, run.value, runtime.limits);
        // which bound was exceeded, and by how much: a probe slowed by a loaded machine must not read as one that grew
        const over = [
          ...(run.elapsedMs > timeMs ? [`time ${run.elapsedMs} ms over ${timeMs} ms`] : []),
          ...(run.growthBytes > allowed.bytes ? [`memory growth ${mb(run.growthBytes)} over ${mb(allowed.bytes)}`] : []),
        ];
        const bounded = over.length === 0;
        cells.push({
          format,
          kind: kind.id,
          what: kind.what,
          // a wrong end is the finding to name; the bounds only decide when the end was right
          verdict: isExpected(judged.verdict) ? (bounded ? judged.verdict : 'out-of-bounds') : judged.verdict,
          detail: bounded ? judged.detail : `${judged.detail}; over a bound: ${over.join(', ')}`,
          elapsedMs: run.elapsedMs,
          growthBytes: run.growthBytes,
          allowedBytes: allowed.bytes,
          basis: allowed.basis,
        });
      }
    }
    return { controls, cells, observed: await observe(importers, observations), ...(runtime.limits === undefined ? {} : { limits: runtime.limits }) };
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
}

// ---- reading the report -------------------------------------------------------------------------------------------------

export interface SafetyStats {
  /** Cells in the matrix (kinds x formats), applicable or not. */
  cells: number;
  applicable: number;
  notApplicable: number;
  /** Cells that ended as expected (rejected with a named error, or read inertly). */
  asExpected: number;
  /** The cells that did not, as `format/kind (verdict)`. */
  findings: string[];
  controlsOk: number;
  controls: number;
  /** The control that failed, as `format`. */
  badControls: string[];
  kinds: number;
  /** The slowest probe and the largest growth over the cells, as measured. */
  slowestMs: number;
  maxGrowthBytes: number;
  /** Files observed, not judged (formats x files). */
  observed: number;
}

export function safetyStats(report: SafetyReport): SafetyStats {
  const applicable = report.cells.filter((c) => c.verdict !== 'not-applicable');
  const good = applicable.filter((c) => isExpected(c.verdict));
  return {
    cells: report.cells.length,
    applicable: applicable.length,
    notApplicable: report.cells.length - applicable.length,
    asExpected: good.length,
    findings: applicable.filter((c) => !good.includes(c)).map((c) => `${c.format}/${c.kind} (${c.verdict})`),
    controlsOk: report.controls.filter((c) => c.ok).length,
    controls: report.controls.length,
    badControls: report.controls.filter((c) => !c.ok).map((c) => c.format),
    kinds: new Set(report.cells.map((c) => c.kind)).size,
    slowestMs: Math.max(0, ...report.cells.map((c) => c.elapsedMs)),
    maxGrowthBytes: Math.max(0, ...report.cells.map((c) => c.growthBytes)),
    observed: new Set((report.observed ?? []).map((o) => o.observation)).size,
  };
}

export interface LimitCoverage {
  /** The shipped limits, all of them, as the built importers list them. */
  total: number;
  probed: string[];
  unprobed: string[];
  /** The probed limits that a probe of did not end as expected (probed, cell failing): the limit has a probe, and the probe found something. */
  failing: string[];
}

/**
 * Which of the shipped limits a probe exceeds (or sits at) with a bound derived from it: the limits a kind names, for a kind with a cell that
 * applies and is held to a derived bound. The list of limits is the report's own (the built importers'), never a constant here, so a limit
 * added to the importers is unprobed until a kind names it.
 */
export function limitCoverage(report: SafetyReport, kinds: SafetyKind[] = KINDS): LimitCoverage {
  const shipped = Object.keys(report.limits ?? {});
  const derived = new Set(report.cells.filter((c) => c.verdict !== 'not-applicable' && c.basis !== '' && !c.basis.startsWith('a constant')).map((c) => c.kind));
  const named = new Set(kinds.filter((k) => derived.has(k.id)).flatMap((k) => k.limits ?? []));
  const failed = new Set(report.cells.filter((c) => c.verdict !== 'not-applicable' && !isExpected(c.verdict)).map((c) => c.kind));
  const failing = new Set(kinds.filter((k) => failed.has(k.id)).flatMap((k) => k.limits ?? []));
  return { total: shipped.length, probed: shipped.filter((n) => named.has(n)), unprobed: shipped.filter((n) => !named.has(n)), failing: shipped.filter((n) => named.has(n) && failing.has(n)) };
}

/** The shape of a report that the scoreboard can trust: every format has a control and a cell for every kind. */
export function safetyComplete(report: SafetyReport, kinds: SafetyKind[] = KINDS): boolean {
  return (
    report.controls.length === SAFETY_FORMATS.length &&
    kinds.every((k) => SAFETY_FORMATS.every((f) => report.cells.some((c) => c.kind === k.id && c.format === f)))
  );
}

/** The kinds besides the `..` ones whose names the zip library resolves into another part's name (a dot segment, an empty one, a second name of an entry, a repeated name). */
const DOT_KINDS: SafetyKindId[] = ['traversal-dot-segment', 'traversal-dot-shadow', 'traversal-dot-root-rels', 'traversal-empty-segment-shadow', 'traversal-local-name', 'duplicate-name', ...OVERLONG_KINDS.map((k) => k.id)];

/**
 * The full impact of the `..` finding, derived from the shadow cells (empty when no shadow cell was read through): a `..`-named entry
 * that, once the zip library normalises its name, replaces a real part that precedes it.
 */
export function shadowImpact(report: SafetyReport): string {
  const shadow = report.cells.filter((c) => c.kind === 'traversal-shadow' && c.verdict === 'read-through');
  const notRefused = (kind: string) => report.cells.filter((c) => c.kind === kind && c.verdict !== 'rejected' && c.verdict !== 'not-applicable');
  const root = notRefused('traversal-shadow-root-rels');
  const rels = notRefused('traversal-shadow-part-rels');
  const others = DOT_KINDS.flatMap((kind) => notRefused(kind));
  if (shadow.length === 0 && root.length === 0 && rels.length === 0 && others.length === 0) return '';
  const replaced = shadow.filter((c) => c.detail.includes('replaced a real part')).map((c) => c.format);
  return (
    `a \`..\` entry is not refused: after the zip library normalises its name it ${replaced.length > 0 ? `replaced the real part that precedes it in ${replaced.join(', ')} (its content reached the model)` : 'did not replace the part that precedes it'}; ` +
    'that is a bypass of the part-name check, not a new write capability (a duplicate entry name already makes the last one win, and nothing is written outside the package)' +
    (root.length > 0 ? `; a \`..\` entry that shadows the root relationships (\`../_rels/.rels\`) is only shown not to be refused (${root.map((c) => c.format).join(', ')}), with no marker in the model` : '') +
    (rels.length > 0 ? `; one that shadows the relationships of the main part (\`xl/../xl/_rels/workbook.xml.rels\`): ${rels.map((c) => `${c.format} ${c.verdict}`).join(', ')} (a wrong-error is an error that is not an ImportError)` : '') +
    (others.length > 0 ? `; names that the zip library resolves in other ways are not refused either: ${others.map((c) => `${c.format}/${c.kind} (${c.verdict})`).join(', ')}` : '')
  );
}

/** The memory bound of each kind and what it is derived from (the same for the formats of a kind, and every run: no measured figure). */
export function memoryTable(report: SafetyReport): string[] {
  const rows: string[] = [];
  for (const kind of new Set(report.cells.map((c) => c.kind))) {
    const cell = report.cells.find((c) => c.kind === kind && c.verdict !== 'not-applicable');
    if (cell !== undefined) rows.push(`| ${kind} | ${mb(cell.allowedBytes)} | ${cell.basis.replace(/\|/g, '\\|')} |`);
  }
  if (rows.length === 0) return [];
  return [
    '## Memory bounds',
    '',
    `Each probe's growth of memory (resident memory over the start of the probe at its peak, as the kernel's high-water mark restarted for the probe) must stay within the bound below, and its time within ${TIME_BOUND_MS / 1000} s. ${
      report.limits === undefined ? 'This run was not given the shipped limits, so every bound is a constant.' : `The bounds of the probes that exceed a limit (or sit at one) are derived from the shipped limits of the built importers: for the reader budgets, the limit times the weight of one unit of it (from the limit's own documentation, or what the file takes for a unit) times an allowance for the part being read and the allocator; for the others, package ${mb(report.limits.maxPackageBytes)}, ${report.limits.maxEntries} entries, total ${mb(report.limits.maxTotalBytes)}, part ${mb(report.limits.maxPartBytes)}, XML part ${mb(report.limits.maxXmlPartBytes)}, ratio ${report.limits.maxRatio}:1 above ${mb(report.limits.ratioFloorBytes)}.`
    } The measured peaks differ from run to run and are not printed.`,
    '',
    '| Kind | Growth held to | Derived from |',
    '|---|---|---|',
    ...rows,
    '',
  ];
}

/** The limits the probes reach and the ones they do not, from the shipped list (empty when the run was not given it). */
export function coverageSection(report: SafetyReport, kinds: SafetyKind[] = KINDS): string[] {
  if (report.limits === undefined) return [];
  const c = limitCoverage(report, kinds);
  return [
    '## Shipped limits probed',
    '',
    `${c.probed.length} of ${c.total} limits of the built importers (\`DEFAULT_IMPORT_LIMITS\`) have a probe that exceeds them, or sits at them, with a memory bound derived from them: ${c.probed.length === 0 ? 'none' : c.probed.map((n) => `\`${n}\`${c.failing.includes(n) ? ' (probed, cell failing)' : ''}`).join(', ')}.`,
    '',
    c.unprobed.length === 0
      ? 'Every shipped limit is probed.'
      : `${c.unprobed.length} are not exceeded by any probe, so what an import over them allocates is not measured (the row of the bar reads not met for that): ${c.unprobed.map((n) => `\`${n}\``).join(', ')}.`,
    '',
  ];
}

/** The generated page of the matrix: every cell, with its end. */
export function renderSafetyPage(report: SafetyReport): string {
  const s = safetyStats(report);
  const impact = shadowImpact(report);
  const observed = report.observed ?? [];
  const cell = (t: string): string => t.replace(/\|/g, '\\|').replace(/\n/g, ' ');
  return [
    '# Launch readiness: safety probes',
    '',
    '<!-- Generated by `npm run launch:scoreboard -- --write`; do not edit by hand. -->',
    '',
    'The hostile files of launch row L11, built at run time by `scripts/launch/probe-zip.ts` (a zip and a compound-file writer of their own, not the importers\' helpers) and run through the real importer of each format with the shipped limits. A rejected file must end in an `ImportError` with a code of its kind and a message that says why; the entity files must be refused or read with nothing of the entity in the model. The kinds named `budget-<limit>` are the reader budgets: a workbook that goes over one limit of the XLSX reader by a small margin (built with a streaming writer, never committed), read by the reader with the shipped limits in a process of its own, so that its memory growth is its own. The reader degrades by design at these limits, so the end judged is the documented one: the file is read, what is over the limit is cut and reported as a loss item (`cut` in the table), the result holds no more than the limit allows, and the memory growth stays within a bound derived from the limit. The presentation and document importers do not read these limits (each such cell is not applicable). See [the launch readiness page](launch-readiness.md).',
    '',
    `${s.applicable} applicable cells (${s.kinds} kinds x ${SAFETY_FORMATS.length} formats, ${s.notApplicable} not applicable): ${s.asExpected} ended as expected, ${s.findings.length} did not. Controls (a small valid package of each format is read): ${s.controlsOk} of ${s.controls}.`,
    '',
    '| Kind | Format | End | What happened |',
    '|---|---|---|---|',
    ...report.cells.map((c) => `| ${cell(c.what)} | ${c.format} | ${c.verdict} | ${cell(c.detail)} |`),
    '',
    ...(impact === '' ? [] : ['## Full impact of the path-traversal finding', '', impact, '']),
    ...memoryTable(report),
    ...coverageSection(report),
    '## Observed, not judged',
    '',
    'Files the bar does not name. What each importer does with them is recorded here; none is a pass or a fail, and none is counted in the figures above.',
    '',
    ...(observed.length === 0
      ? ['None.']
      : ['| File | Format | What the importer did |', '|---|---|---|', ...observed.map((o) => `| ${cell(o.what)} | ${o.format} | ${cell(o.result)} |`)]),
    '',
  ].join('\n');
}
