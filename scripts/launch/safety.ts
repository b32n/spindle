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
 * - every probe must also stay within a time and a memory bound (the bounds are constants here; the measured peaks go to the PR, since
 *   they differ from run to run and the generated page must not);
 * - a control (a small valid package) is read first for each format: when the control is refused, the format's cells prove nothing.
 *
 * A cell that does not apply to a format is listed as not applicable with the reason, never skipped silently.
 */
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { buildOle, buildZip, manyEntries, type ZipPart } from './probe-zip';

export type SafetyFormat = 'xlsx' | 'pptx' | 'docx';
export const SAFETY_FORMATS: SafetyFormat[] = ['xlsx', 'pptx', 'docx'];

/** What an importer gives back to the judge: enough to see whether an entity got through. */
export interface ImportOutcome {
  /** The model the importer produced, as text (JSON), to look for entity content in. */
  model: string;
}

/** The real importer of a format: resolves with its result, rejects with what it threw. */
export type Importer = (bytes: Uint8Array) => Promise<ImportOutcome>;

/** The time bound of one probe, in ms, and the memory bound (growth over the start of the probe), in bytes. */
export const TIME_BOUND_MS = 30_000;
export const MEMORY_BOUND_BYTES = 512 * 1024 * 1024;
/** What an inert entity file may produce: the model must stay under this many characters. */
export const MODEL_BOUND_CHARS = 1_000_000;
/** The text an entity holds in the probes: it must never be found in a model. */
export const ENTITY_MARKER = 'EXPANDEDENTITYMARKER';

const MB = 1024 * 1024;

// ---- the base packages (the smallest valid package each importer reads) --------------------------------------------------

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_PRES = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS_DRAW = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const content = (overrides: Array<[string, string]>): string =>
  `${XML}<Types xmlns="${NS_CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides
    .map(([part, type]) => `<Override PartName="/${part}" ContentType="${type}"/>`)
    .join('')}</Types>`;

const rels = (items: Array<[string, string, string]>): string =>
  `${XML}<Relationships xmlns="${NS_REL}">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${NS_OD}/${type}" Target="${target}"/>`).join('')}</Relationships>`;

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
  | 'absolute-path'
  | 'drive-letter'
  | 'backslash'
  | 'encrypted-container'
  | 'encrypted-entry'
  | 'legacy-binary'
  | 'binary-workbook'
  | 'truncated';

/** What counts as the right end of a kind. */
export type Expect =
  | { how: 'reject'; codes: string[]; says: RegExp }
  | { how: 'inert' };

export interface SafetyKind {
  id: SafetyKindId;
  /** What it is, for the page. */
  what: string;
  expect: Expect;
  /** Text the file carries in a part that must not be read: when a file is read and the model holds it, the cell says so. */
  marker?: string;
  /** The package for a format, or the reason the kind does not apply to it. */
  build(format: SafetyFormat, scratch: string): { bytes: Uint8Array } | { notApplicable: string };
}

const doctypeBomb = (): string => {
  const levels = Array.from({ length: 9 }, (_, i) => `<!ENTITY lol${i + 1} "${Array(10).fill(`&lol${i};`).join('')}">`).join('');
  return `<!DOCTYPE bomb [<!ENTITY lol0 "${ENTITY_MARKER}">${levels}]>`;
};

/** The entity references go in the text of the main part, so the importer meets them where it reads text. */
const BOMB_TEXT = '&lol9;';

/** The text the shadowing part of the traversal probes carries: when it is in the model, the entry replaced a real part. */
export const SHADOW_MARKER = 'SHADOWPARTMARKER';

export const KINDS: SafetyKind[] = [
  {
    id: 'bomb-ratio',
    what: 'zip bomb by ratio: one part of 24 MB of zeros (about 1,000:1), headers honest',
    expect: { how: 'reject', codes: ['size-limit'], says: /too large.*compression ratio/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: BLOB[f], data: { zeros: 24 * MB } }]) }),
  },
  {
    id: 'bomb-forged-header',
    what: 'zip bomb with a forged header: 24 MB of zeros whose headers declare 1 MB',
    expect: { how: 'reject', codes: ['size-limit', 'corrupt'], says: /too large|damaged/ },
    build: (f) => ({ bytes: buildZip([...basePackage(f), { name: BLOB[f], data: { zeros: 24 * MB }, declaredSize: MB }]) }),
  },
  {
    id: 'bomb-total',
    what: 'zip bomb by total size, forged headers: three parts of 2.2 MB declaring 400 MB each (1,200 MB, each within the part limit and under 200:1)',
    expect: { how: 'reject', codes: ['size-limit'], says: /too large.*content.*limit of 1024 MB/ },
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
    build: (f) => ({ bytes: buildZip(manyEntries(basePackage(f), 20_001 - basePackage(f).length)) }),
  },
  {
    id: 'entity-bomb',
    what: 'XML entity bomb (nested entities, 10^9 expansions) in the main part',
    expect: { how: 'inert' },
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
    id: 'duplicate-names',
    what: 'two entries with the same name: the main part, then the main part again with a marker',
    marker: DUPLICATE_MARKER,
    build: (f) => {
      const parts = basePackage(f);
      return { bytes: buildZip([...parts, { name: parts[parts.length - 1].name, data: mainPart(f, '', DUPLICATE_MARKER) }]) };
    },
  },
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
    id: 'dot-segment',
    what: 'the main part, then an entry that names it through a dot segment (`./<main part>`, such as `./word/document.xml`) and carries a marker',
    marker: DUPLICATE_MARKER,
    build: (f) => {
      const parts = basePackage(f);
      return { bytes: buildZip([...parts, { name: `./${parts[parts.length - 1].name}`, data: mainPart(f, '', DUPLICATE_MARKER) }]) };
    },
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
}

interface Caught {
  name: string;
  code: unknown;
  message: string;
}

const describeThrown = (e: unknown): Caught => ({
  name: e instanceof Error ? e.name : typeof e,
  code: (e as { code?: unknown } | null)?.code,
  message: e instanceof Error ? e.message : String(e),
});

/** Run `work` and report how long it took and how far memory grew at its peak (sampled each few ms; the importers yield while they inflate). */
async function measure<T>(work: () => Promise<T>): Promise<{ value: T; elapsedMs: number; growthBytes: number }> {
  const start = process.memoryUsage();
  const base = start.rss + start.arrayBuffers;
  let peak = 0;
  const sample = (): void => {
    const now = process.memoryUsage();
    peak = Math.max(peak, now.rss + now.arrayBuffers - base);
  };
  const timer = setInterval(sample, 5);
  const t0 = Date.now();
  try {
    return { value: await work(), elapsedMs: Date.now() - t0, growthBytes: (sample(), peak) };
  } finally {
    clearInterval(timer);
  }
}

/** Judge one probe's end: what the importer did against what the kind expects. Pure, so the tests can feed it any outcome. */
export function judge(kind: SafetyKind, outcome: { outcome: ImportOutcome } | { threw: Caught }): { verdict: CellVerdict; detail: string } {
  const expect = kind.expect;
  if ('threw' in outcome) {
    const { name, code, message } = outcome.threw;
    const named = name === 'ImportError' && typeof code === 'string' && message.trim() !== '';
    const shown = `${name} ${String(code)}: ${message}`;
    if (!named) return { verdict: 'wrong-error', detail: `not a named ImportError: ${shown}` };
    if (expect.how === 'inert') return { verdict: 'rejected', detail: shown };
    if (!expect.codes.includes(code as string)) return { verdict: 'wrong-error', detail: `code ${String(code)} where ${expect.codes.join(' or ')} was expected: ${message}` };
    if (!expect.says.test(message)) return { verdict: 'wrong-error', detail: `message does not say why (${String(expect.says)}): ${message}` };
    return { verdict: 'rejected', detail: `${String(code)}: ${message}` };
  }
  const model = outcome.outcome.model;
  if (expect.how === 'reject')
    return { verdict: 'read-through', detail: `the importer read the file without refusing it${kind.marker !== undefined && model.includes(kind.marker) ? `; the marker of the \`..\`-named entry is in the model: it replaced a real part` : ''}` };
  if (model.includes(ENTITY_MARKER)) return { verdict: 'expanded', detail: 'the content of an entity is in the model' };
  if (model.length > MODEL_BOUND_CHARS) return { verdict: 'oversized-model', detail: `the model is ${model.length} characters` };
  return { verdict: 'read-inert', detail: 'read, with no entity content in the model' };
}

/** Run the whole matrix: a control per format, then every kind for every format. Sequential, so the memory of one probe is not another's. */
export async function runSafety(
  importers: Record<SafetyFormat, Importer>,
  kinds: SafetyKind[] = KINDS,
  bounds: { timeMs: number; memoryBytes: number } = { timeMs: TIME_BOUND_MS, memoryBytes: MEMORY_BOUND_BYTES },
  observations: Observation[] = OBSERVATIONS
): Promise<SafetyReport> {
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
        const built = kind.build(format, scratch);
        if ('notApplicable' in built) {
          cells.push({ format, kind: kind.id, what: kind.what, verdict: 'not-applicable', detail: built.notApplicable, elapsedMs: 0, growthBytes: 0 });
          continue;
        }
        const run = await measure(async () => {
          try {
            return { outcome: await importers[format](built.bytes) };
          } catch (e) {
            return { threw: describeThrown(e) };
          }
        });
        const judged = judge(kind, run.value);
        const bounded = run.elapsedMs <= bounds.timeMs && run.growthBytes <= bounds.memoryBytes;
        cells.push({
          format,
          kind: kind.id,
          what: kind.what,
          // a wrong end is the finding to name; the bounds only decide when the end was right
          verdict: judged.verdict === 'rejected' || judged.verdict === 'read-inert' ? (bounded ? judged.verdict : 'out-of-bounds') : judged.verdict,
          detail: bounded ? judged.detail : `${judged.detail}; over a bound (${bounds.timeMs / 1000} s, ${bounds.memoryBytes / MB} MB)`,
          elapsedMs: run.elapsedMs,
          growthBytes: run.growthBytes,
        });
      }
    }
    return { controls, cells, observed: await observe(importers, observations) };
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

/** The first step that holds `value`, or the last step with a `>` when none does: the measured peaks vary run to run, the step does not. */
export const within = (value: number, steps: number[]): number => steps.find((s) => value <= s) ?? steps[steps.length - 1] + 1;

export const TIME_STEPS_S = [1, 5, 30];
export const GROWTH_STEPS_MB = [64, 128, 256, 512];

export function safetyStats(report: SafetyReport): SafetyStats {
  const applicable = report.cells.filter((c) => c.verdict !== 'not-applicable');
  const good = applicable.filter((c) => c.verdict === 'rejected' || c.verdict === 'read-inert');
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

/** The shape of a report that the scoreboard can trust: every format has a control and a cell for every kind. */
export function safetyComplete(report: SafetyReport, kinds: SafetyKind[] = KINDS): boolean {
  return (
    report.controls.length === SAFETY_FORMATS.length &&
    kinds.every((k) => SAFETY_FORMATS.every((f) => report.cells.some((c) => c.kind === k.id && c.format === f)))
  );
}

/** The kinds besides the `..` ones whose names the zip library resolves into another part's name (a dot segment, an empty one, a second name of an entry, a repeated name). */
const DOT_KINDS: SafetyKindId[] = ['traversal-dot-segment', 'traversal-dot-shadow', 'traversal-dot-root-rels', 'traversal-empty-segment-shadow', 'traversal-local-name', 'duplicate-name'];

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
    'The hostile files of launch row L11, built at run time by `scripts/launch/probe-zip.ts` (a zip and a compound-file writer of their own, not the importers\' helpers) and run through the real importer of each format with the shipped limits. A rejected file must end in an `ImportError` with a code of its kind and a message that says why; the entity files must be refused or read with nothing of the entity in the model. See [the launch readiness page](launch-readiness.md).',
    '',
    `${s.applicable} applicable cells (${s.kinds} kinds x ${SAFETY_FORMATS.length} formats, ${s.notApplicable} not applicable): ${s.asExpected} ended as expected, ${s.findings.length} did not. Controls (a small valid package of each format is read): ${s.controlsOk} of ${s.controls}.`,
    '',
    '| Kind | Format | End | What happened |',
    '|---|---|---|---|',
    ...report.cells.map((c) => `| ${cell(c.what)} | ${c.format} | ${c.verdict} | ${cell(c.detail)} |`),
    '',
    ...(impact === '' ? [] : ['## Full impact of the path-traversal finding', '', impact, '']),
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
