import JSZip from 'jszip';
import {
  DEFINED_NAME_MAX_REFERS_TO,
  createLossReport,
  definedNameProblem,
  foldDefinedName,
  hasBuiltinPrefix,
  isKeptBuiltinName,
  usableDefinedNames,
  MAX_DEFINED_NAMES,
  type DefinedNameSupport,
  type ImportLossItem,
  type ImportLossReport,
  type ImportLossState,
} from '@b32nio/spindle-shared';
import type { DetectXlsxLossOptions, SpreadsheetFilterOperator } from '@b32nio/spindle-shared/export/xlsx';
import { scanFormula, VOLATILE_FUNCTIONS, type FormulaFacts } from './formula-scan';
import { admitChartParts, chartBoxOf, chartOver, isChartPartType, MAX_CHART_PART_BYTES, MAX_CHART_READ_BYTES, MAX_CHART_READ_PARTS } from '../chart/draw';
import { CHART_LIMITS, MAX_CATEGORY_LABELS, MAX_CHART_PAINT_COST, MAX_LEGEND_ENTRIES, MAX_PIE_SLICES } from '@b32nio/spindle-shared/chart';
import { hashBytes } from '@b32nio/spindle-shared/opaque';
import { cleanLocation, isDrawnFormat, isEvaluableCriteria, MAX_SVG_PAINT_COST, MAX_SVG_RASTER_PX, sniffImage, svgOverBudgetAt, withinPixels } from '@b32nio/spindle-shared';
import { readDrawingBytes } from './opaque/drawings';
import { decodePart } from './read/package';
import { contentTypeOf, parseContentTypes } from './read/content-types';
import { checkLinkAddress } from './links';
import { MAX_CF_BLOCK_RANGES } from './cf-values';
import { isTypedList, parseDataValidation } from './dv-values';
import { cfRuleFate, cfRuleTexts, parseSqref } from './read/conditional-format';
import { xsdBoolAttr } from './read/values';
import { DEFAULT_IMPORT_LIMITS } from '../common/safe-zip';
import { isCommentsPart, isEncryptedOle, isKnownPart, isOleFile } from './package-kind';
import { parseStyles } from './styles-scan';
import { descendants, isMain, isOn, isTrue, kid, kids, parseXml, walk, type XmlElement } from './xml';

export type { DetectXlsxLossOptions };

const MAX_WHERE = 5;

/** The options of the scan of the sheets: what the host gave, and the defined names a formula may use and still be evaluated. */
type ScanOptions = DetectXlsxLossOptions & { usableNames: ReadonlySet<string> };

/**
 * Safety limits (uncompressed bytes). A part over `partBytes`, or one that would take the total over `totalBytes`, is
 * not read; a worksheet's cell data is scanned up to `cellBytes` (parsing costs roughly a second per 10 MB) in
 * `chunkBytes` slices, so a huge sheet is never one tree. A slice is small on purpose: the trees of a 1 MB slice outlive the young generation and leave a worker thread's heap (and so the
 * process) hundreds of megabytes larger after the scan than the trees of 128 KiB slices do (measured on a styled sheet of a million cells: the open's peak process size is 160 MB lower).
 */
export const LIMITS = { partBytes: 64 * 1024 * 1024, totalBytes: 256 * 1024 * 1024, chunkBytes: 128 * 1024, cellBytes: 48 * 1024 * 1024 };

interface Rel {
  id: string;
  /** Last segment of the relationship type URI: `drawing`, `comments`, `threadedComment`, `hyperlink`... */
  type: string;
  /** Resolved part name, or the raw URL for an external target. */
  target: string;
  external: boolean;
  /** The `Target` exactly as written. */
  raw: string;
}

interface SheetEntry {
  name: string;
  state: string;
  /** `worksheet`, `chartsheet`, ... from the relationship type; empty when it does not resolve. */
  kind: string;
  path?: string;
}

/** Counts for one sheet, summed into the report (`where` lists the sheets with a non-zero count). */
class Tally {
  private readonly perSheet = new Map<string, number>();
  total = 0;
  add(sheet: string, n = 1): void {
    if (n <= 0) return;
    this.total += n;
    this.perSheet.set(sheet, (this.perSheet.get(sheet) ?? 0) + n);
  }
  get where(): string[] {
    return [...this.perSheet.keys()];
  }
}

const TALLY_KEYS = [
  'cf', 'filter', 'protect', 'outline', 'spark', 'charts', 'images', 'imagesDrawn', 'svgOverBudget', 'chartOverBudget', 'hiddenCharts', 'hiddenImages', 'hiddenShapes', 'hiddenTextBoxes',
  'structured', 'unsupported', 'cachedOnly', 'array', 'dynamic', 'external', 'volatile',
  'rtl', 'customViews',
  'printSetup', 'breaks', 'headerFooter',
  'dataBarExt', 'iconSetExt', 'cfUnsupported', 'cfTooLong',
  'dvKept', 'dvUnsupported', 'dvTooLong', 'dvMessageCut', 'dvExt', 'commentsThreaded', 'commentsRich',
  'linksInternal', 'linksUnsafe', 'linksEncoded', 'shapes', 'textBoxes', 'formControls', 'embedded', 'activeX',
] as const;
type Tallies = Record<(typeof TALLY_KEYS)[number], Tally>;
/**
 * What the file's `hidden` on an object's properties does here (ECMA-376 Part 1, 20.1.2.2.8 `cNvPr`, attribute `hidden`: "Specifies whether this DrawingML object shall be displayed", and "An application may
 * have settings which allow this object to be viewed"): the editor keeps the object, does not draw it and shows no placeholder for it. What Excel shows for it is not verified (D8).
 */
const hiddenEffect = (noun: string, n: number): string =>
  ` ${noun} the file hides (\`hidden\` on its properties) is kept, hidden: it is not drawn and has no placeholder, and it is saved back as the file had it (ECMA-376 Part 1, 20.1.2.2.8 cNvPr: "Specifies whether this DrawingML object shall be displayed"; "An application may have settings which allow this object to be viewed"; Excel's behaviour is not verified (D8)).${n > 0 ? ` Hidden in this file: ${n} (kept, hidden).` : ''}`;

const newTallies = (): Tallies => Object.fromEntries(TALLY_KEYS.map((k) => [k, new Tally()])) as Tallies;

function resolveTarget(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg !== '.' && seg !== '') parts.push(seg);
  }
  return parts.join('/');
}

const relsPart = (part: string): string => {
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
};

/** The part of JSZip's (untyped) streaming helper used here. */
interface Stream {
  on(event: 'data', fn: (chunk: Uint8Array) => void): Stream;
  on(event: 'error' | 'end', fn: () => void): Stream;
  pause(): Stream;
  resume(): Stream;
}

/**
 * Inflate a zip entry, giving up (`'limit'`) as soon as more than `limit` bytes have come out. `value` is `undefined` when it
 * cannot be read; `used` is how many bytes were inflated either way, so the caller can charge them to the total budget.
 */
function inflate(file: JSZip.JSZipObject, limit: number): Promise<{ value: Uint8Array | 'limit' | undefined; used: number }> {
  return new Promise((resolve) => {
    const chunks: Uint8Array[] = [];
    let total = 0;
    let done = false;
    const finish = (value: Uint8Array | 'limit' | undefined) => {
      if (done) return;
      done = true;
      resolve({ value, used: total });
    };
    const stream = (file as unknown as { internalStream(type: 'uint8array'): Stream }).internalStream('uint8array');
    stream
      .on('data', (chunk: Uint8Array) => {
        total += chunk.length;
        if (total > limit) {
          stream.pause();
          finish('limit');
        } else chunks.push(chunk);
      })
      .on('error', () => finish(undefined))
      .on('end', () => {
        const out = new Uint8Array(total);
        let at = 0;
        for (const c of chunks) {
          out.set(c, at);
          at += c.length;
        }
        finish(out);
      })
      .resume();
  });
}

/** A chart part of the package: its size and content hash, and its bytes unless over what a chart is read at. */
interface ChartPart {
  size: number;
  hash: string;
  bytes?: Uint8Array;
}

class Package {
  read = 0;
  readonly skipped: string[] = [];
  constructor(private readonly zip: JSZip) {}

  has(name: string): boolean {
    return this.zip.file(name) !== null;
  }

  /**
   * The text of a part, or `undefined` when it is absent, over the limits or unreadable. Never throws. The declared size
   * is a cheap first check; the inflated bytes are counted as they come out and the stream is stopped at the limit, so a
   * forged header cannot make a bomb inflate.
   */
  async text(name: string): Promise<string | undefined> {
    const bytes = await this.bytes(name);
    return bytes === undefined ? undefined : new TextDecoder().decode(bytes);
  }

  /** The bytes of a part under the same limits as `text`: `undefined` when it is absent, over the limits or unreadable. */
  async bytes(name: string): Promise<Uint8Array | undefined> {
    const file = this.zip.file(name);
    if (!file) return undefined;
    const size = (file as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize;
    const limit = Math.min(LIMITS.partBytes, LIMITS.totalBytes - this.read);
    if (typeof size === 'number' && size > limit) {
      this.skipped.push(name);
      return undefined;
    }
    const { value: bytes, used } = await inflate(file, limit);
    // charge every inflated byte, also those of a part that hit the limit: forged sizes on many parts must exhaust the budget
    this.read += used;
    if (bytes === 'limit') this.skipped.push(name);
    if (typeof bytes === 'string' || bytes === undefined) return undefined;
    return bytes;
  }

  /** The chart parts of the package by content type (as `[Content_Types].xml` gives it, what the editor's store keeps them under), each read once and counted once: name -> bytes and content hash. */
  async chartParts(): Promise<Map<string, ChartPart>> {
    if (this.charts !== undefined) return this.charts;
    const types = parseContentTypes(await this.text('[Content_Types].xml'));
    const found = new Map<string, ChartPart>();
    for (const name of Object.keys(this.zip.files)) {
      if (this.zip.files[name].dir || !isChartPartType(contentTypeOf(types, name))) continue;
      const bytes = await this.bytes(name);
      // (a part over what a chart is read at is not held: only its size, which the budget does not count)
      if (bytes !== undefined) found.set(name, { size: bytes.byteLength, hash: await hashBytes(bytes), ...(bytes.byteLength <= MAX_CHART_PART_BYTES ? { bytes } : {}) });
    }
    this.charts = found;
    return found;
  }

  private charts: Map<string, ChartPart> | undefined;
  private readonly parsed = new Map<string, XmlElement | undefined>();
  private readonly drawings = new Map<string, { bytes: Uint8Array | undefined; root: XmlElement | undefined }>();

  /** A drawing part: its bytes (read once, counted once) and its tree; nothing when it is absent or over the limits. */
  async drawing(name: string): Promise<{ bytes: Uint8Array | undefined; root: XmlElement | undefined }> {
    let held = this.drawings.get(name);
    if (held === undefined) {
      const bytes = await this.bytes(name);
      held = { bytes, root: bytes === undefined ? undefined : (parseXml(decodePart(bytes)) ?? undefined) };
      this.drawings.set(name, held);
    }
    return held;
  }

  /** A parsed part; each part is read, counted against the budget and parsed once however many sheets refer to it. */
  async xml(name: string): Promise<XmlElement | undefined> {
    if (this.parsed.has(name)) return this.parsed.get(name);
    const text = await this.text(name);
    const root = text === undefined ? undefined : (parseXml(text) ?? undefined);
    this.parsed.set(name, root);
    return root;
  }

  async rels(part: string): Promise<Rel[]> {
    const root = await this.xml(relsPart(part));
    return kids(root, 'Relationship').map((r) => {
      const external = r.attrs.TargetMode === 'External';
      const target = r.attrs.Target ?? '';
      return {
        id: r.attrs.Id ?? '',
        type: (r.attrs.Type ?? '').slice((r.attrs.Type ?? '').lastIndexOf('/') + 1),
        target: external ? target : resolveTarget(part, target),
        external,
        raw: target,
      };
    });
  }
}

/** What a worksheet's cell data holds that matters here. Rows are parsed in chunks so a large sheet is never one tree. */
interface CellFacts {
  structuredRefs: number;
  arrays: number;
  dynamicArrays: number;
  externalRefs: number;
  volatile: number;
  unsupported: number;
  unsupportedNames: string[];
  /** Formulas the editor keeps as the value the file saved (a function it lacks, or text its engine cannot evaluate). */
  cachedOnly: number;
  outlineRows: number;
  styleIds: Set<number>;
  richInline: number;
  /** Facts of each shared formula's master by `si`, applied to its followers (cells with no formula text). */
  shared: Map<string, FormulaFacts & { cachedOnly: boolean }>;
}

async function scanSheetData(xml: string, options: ScanOptions): Promise<{ outer: string; cells: CellFacts; limited: boolean }> {
  const cells: CellFacts = {
    structuredRefs: 0,
    arrays: 0,
    dynamicArrays: 0,
    externalRefs: 0,
    volatile: 0,
    unsupported: 0,
    unsupportedNames: [],
    cachedOnly: 0,
    outlineRows: 0,
    styleIds: new Set(),
    richInline: 0,
    shared: new Map(),
  };
  const open = /<((?:[A-Za-z_][\w.-]*:)?)sheetData\b[^>]*?(\/?)>/.exec(xml);
  if (!open) return { outer: xml, cells, limited: false };
  const prefix = open[1];
  const bodyStart = open.index + open[0].length;
  const closeTag = `</${prefix}sheetData>`;
  let bodyEnd = open[2] ? bodyStart : xml.indexOf(closeTag, bodyStart);
  let after = bodyEnd + closeTag.length;
  if (bodyEnd < 0) {
    // truncated: no closing tag, so everything after the opening tag is cell data
    bodyEnd = xml.length;
    after = xml.length;
  }
  if (open[2]) after = bodyStart;
  const outer = xml.slice(0, open.index) + xml.slice(after);

  const root = /<(?:[A-Za-z_][\w.-]*:)?worksheet\b[^>]*>/.exec(xml);
  const head = root ? root[0] : '<worksheet>';
  const tail = root ? `</${root[0].slice(1).split(/[\s>]/)[0]}>` : '</worksheet>';
  const rowTag = `<${prefix}row`;
  let limited = false;
  for (let pos = bodyStart; pos < bodyEnd; ) {
    if (pos - bodyStart >= LIMITS.cellBytes) {
      limited = true;
      break;
    }
    let end = Math.min(pos + LIMITS.chunkBytes, bodyEnd);
    if (end < bodyEnd) {
      const next = xml.indexOf(rowTag, end);
      end = next >= 0 && next < bodyEnd ? next : bodyEnd;
    }
    const slice = xml.slice(pos, end);
    pos = end;
    // cells with no formula, format, outline or rich text have nothing to report
    if (!/<(?:[A-Za-z_][\w.-]*:)?f[\s>/]| s=["']|outlineLevel|<(?:[A-Za-z_][\w.-]*:)?rPr/.test(slice)) continue;
    const chunk = parseXml(head + slice + tail) ?? undefined;
    for (const row of kids(chunk, 'row')) {
      const level = Number(row.attrs.outlineLevel);
      if (level >= 1) cells.outlineRows++;
      const rowStyle = Number(row.attrs.s);
      if (rowStyle >= 1 && isTrue(row.attrs.customFormat)) cells.styleIds.add(rowStyle);
      for (const c of kids(row, 'c')) readCell(c, cells, options);
    }
  }
  return { outer, cells, limited };
}

function readCell(c: XmlElement, cells: CellFacts, options: ScanOptions): void {
  const known = options.knownFunctions;
  const style = Number(c.attrs.s);
  if (style >= 0) cells.styleIds.add(style);
  if (kid(kid(c, 'is'), 'r')?.children.some((e) => e.name === 'rPr')) cells.richInline++;
  const f = kid(c, 'f');
  if (!f) return;
  if (f.attrs.t === 'array') {
    if (c.attrs.cm !== undefined) cells.dynamicArrays++;
    else cells.arrays++;
  }
  // a shared formula's followers have no text of their own: they count with the facts of their master
  let facts: (FormulaFacts & { cachedOnly: boolean }) | undefined;
  if (f.text !== '') {
    const scanned = scanFormula(f.text);
    // kept as the saved value: a function the editor lacks, or text its engine cannot evaluate (parse failure, a defined name...)
    const cachedOnly =
      (known !== undefined && scanned.functions.some((fn) => !known.has(fn))) || (options.isFormulaEvaluable !== undefined && !options.isFormulaEvaluable(f.text, options.usableNames));
    facts = { ...scanned, cachedOnly };
    if (f.attrs.t === 'shared' && f.attrs.si !== undefined) cells.shared.set(f.attrs.si, facts);
  } else if (f.attrs.t === 'shared') facts = cells.shared.get(f.attrs.si ?? '');
  if (!facts) return;
  if (facts.cachedOnly) cells.cachedOnly++;
  if (facts.structuredRef) cells.structuredRefs++;
  if (facts.externalRef) cells.externalRefs++;
  if (facts.functions.some((fn) => VOLATILE_FUNCTIONS.has(fn))) cells.volatile++;
  if (known) {
    const missing = facts.functions.filter((fn) => !known.has(fn));
    if (missing.length > 0) {
      cells.unsupported++;
      // only the first few names are reported (`MAX_WHERE`), so only those are kept: a file of thousands of invented names stays cheap
      for (const fn of missing) if (cells.unsupportedNames.length < MAX_WHERE && !cells.unsupportedNames.includes(fn)) cells.unsupportedNames.push(fn);
    }
  }
}

/** True when a page-setup, print-options or margins element asks for something other than Excel's defaults. */
function customPrintSetup(root: XmlElement): boolean {
  const setup = kid(root, 'pageSetup');
  const a = setup?.attrs ?? {};
  const fit = isTrue(kid(kid(root, 'sheetPr'), 'pageSetUpPr')?.attrs.fitToPage);
  const options = kid(root, 'printOptions')?.attrs ?? {};
  const margins = kid(root, 'pageMargins')?.attrs ?? {};
  const defaults: Record<string, number> = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
  return (
    fit ||
    a.orientation === 'landscape' ||
    (a.scale !== undefined && Number(a.scale) !== 100) ||
    (a.paperSize !== undefined && a.paperSize !== '1' && a.paperSize !== '9') ||
    isTrue(a.useFirstPageNumber) ||
    Object.values(options).some(isTrue) ||
    Object.entries(defaults).some(([k, v]) => margins[k] !== undefined && Math.abs(Number(margins[k]) - v) > 1e-9)
  );
}

const hasText = (e: XmlElement | undefined): boolean => !!e && e.text.trim() !== '';

export async function detectXlsxLoss(bytes: Uint8Array, options: DetectXlsxLossOptions = {}): Promise<ImportLossReport> {
  const items: ImportLossItem[] = [];
  try {
    await detect(bytes, options, items);
  } catch {
    // never throw: report whatever was detected before the failure
  }
  return createLossReport('xlsx', items);
}

async function detect(bytes: Uint8Array, options: DetectXlsxLossOptions, items: ImportLossItem[]): Promise<void> {
  const full = options.detail === 'full';
  const add = (id: string, label: string, count: number, effect: string, where?: string[], onlyFull = false, state?: ImportLossState) => {
    if (count > 0 && (full || !onlyFull))
      items.push({ id, label, count, effect, ...(where && where.length ? { where: where.slice(0, MAX_WHERE) } : {}), ...(state ? { state } : {}) });
  };
  /** An id that only the `full` level reports. */
  const addFull = (id: string, label: string, count: number, effect: string, where?: string[], state?: ImportLossState) =>
    add(id, label, count, effect, where, true, state);

  if (isOleFile(bytes)) {
    if (isEncryptedOle(bytes))
      addFull('xlsx.package.encrypted', 'password-protected workbook (encrypted package)', 1, 'lost: cannot be opened; remove the password and save the file again');
    else addFull('xlsx.package.legacyBinary', 'legacy binary workbook (.xls)', 1, 'lost: not supported; save it as .xlsx first');
    return;
  }
  if (bytes.length > DEFAULT_IMPORT_LIMITS.maxPackageBytes) {
    addFull('xlsx.package.sizeLimit', 'package over the size limit', 1, 'lost: not scanned, and the importer refuses it', ['the file itself']);
    return;
  }
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    return;
  }
  const pkg = new Package(zip);
  const names = Object.keys(zip.files).filter((n) => !n.endsWith('/'));
  if (pkg.has('xl/workbook.bin')) addFull('xlsx.package.legacyBinary', 'binary workbook (.xlsb)', 1, 'lost: not supported; save it as .xlsx first');

  const workbook = await pkg.xml('xl/workbook.xml');
  const sheets = await readSheets(pkg, workbook);
  // ---- per-sheet scan (also tells which cell formats are in use) ----------
  // ---- workbook level ----------------------------------------------------
  const wb = scanWorkbook(workbook, sheets, options);
  const t = newTallies();
  const scan = await scanSheets(pkg, sheets, { ...options, usableNames: wb.usableNames }, t);
  const styles = parseStyles(await pkg.xml('xl/styles.xml'));

  // ---- summary ids that exist today (semantics kept, counts fixed) --------
  // (the rules the editor models are not reported: only those it keeps as written and does not apply, S17)
  add('xlsx.conditionalFormatting', 'conditional formatting rule(s) kept as written, not applied', t.cf.total, 'kept: a rule the editor does not apply (a form it does not know, such as one with a formula it cannot calculate, or a kind of its own that it does not model) is stored as written and saved back, but it does not format any cell', t.cf.where, false, 'kept');
  add('xlsx.cf.unsupported', 'conditional formatting rule(s) or block element(s) that cannot be kept', t.cfUnsupported.total, 'lost: a rule whose type the file format does not define cannot be kept (nor can a rule whose element is not valid for its type: a value out of its list, an element the schema does not allow there); a rule the editor applies loses only the part of it that is not valid; a block with no range of the sheet loses its rules, and an extension list or a foreign element inside a block is not kept', t.cfUnsupported.where, false, 'lost');
  add('xlsx.package.sizeLimit', 'conditional format rule(s) past the limits of the editor', t.cfTooLong.total, 'lost: the editor keeps a formula of a rule of at most the length its host gives, so the rule(s) with a longer one are not in the workbook and are not written back', t.cfTooLong.where, false, 'lost');
  // (the rules the editor models are not reported: only those it keeps as written and does not enforce, S18)
  add('xlsx.dataValidation', 'data validation rule(s) kept as written, not enforced', t.dvKept.total, 'kept: a rule whose formula the editor cannot calculate (a function it does not have, a form it does not read) is stored as written and saved back, but it does not check any entry or offer a list', t.dvKept.where, false, 'kept');
  add('xlsx.package.sizeLimit', 'data validation rule(s) past the limits of the editor', t.dvTooLong.total, 'lost: the editor keeps a formula of a rule of at most the length its host gives, so the rule(s) with a longer one are not in the workbook and are not written back', t.dvTooLong.where, false, 'lost');
  add('xlsx.dv.unsupported', 'data validation rule(s) or list element(s) that cannot be kept', t.dvUnsupported.total, 'lost: a rule the schema does not allow (a value outside its list, a type without its bound, its source or its formula, no range of the sheet) cannot be kept, and neither can an extension list or a foreign element inside the list of validations', t.dvUnsupported.where, false, 'lost');
  // (the Excel 2010 form, which Excel writes for a list that refers to another sheet, is in the sheet's extensions: it is kept and written back, and the editor does not enforce it)
  add('xlsx.dv.crossSheet', 'validation rule(s) in the Excel 2010 form (x14)', t.dvExt.total, 'kept: the Excel 2010 rule (the form a list that refers to another sheet is understood to be written in; UNVERIFIED) is stored unchanged with the sheet\'s extensions and saved back; the editor does not enforce it or offer its list', t.dvExt.where, false, 'kept');
  add('xlsx.dv.messageCut', 'validation title(s) or message(s) over Excel\'s limits', t.dvMessageCut.total, 'approximated: a title is cut to 32 characters and a message to 255 (the limits the editor holds, taken from Excel\'s dialog boxes; not checked against Excel)', t.dvMessageCut.where, false, 'approximated');
  add(
    'xlsx.autoFilter',
    'filter column(s) or sort setting(s) the editor cannot apply',
    t.filter.total,
    'approximated: a filter by top 10, colour, icon, date rule or a wildcard the editor lacks, and a sort by colour, icon or custom list, are kept as the file had them and written back, but not applied by the editor, so the rows the file hid stay hidden by hand; a sort across columns is not kept',
    t.filter.where,
    false,
    'approximated'
  );
  add('xlsx.sheetProtection', 'protected sheet(s)', t.protect.total, 'kept: the protection is stored unchanged and saved back as the file had it; it is NOT enforced: the editor does not lock the sheet, so cells the file protects can be edited', t.protect.where, false, 'kept');
  add('xlsx.outline', 'grouped (outlined) row/column(s)', t.outline.total, 'approximated: groups are flattened', t.outline.where);
  add('xlsx.sparklines', 'sparkline group(s)', t.spark.total, 'kept: stored unchanged and saved back; the sparklines are not drawn; their cells and data ranges follow rows or columns that are inserted or deleted (a save tells any that cannot, with xlsx.package.keptAnchor)', t.spark.where, false, 'kept');
  if (options.isDefinedNameSupported === undefined) {
    add('xlsx.definedNames', 'named range(s)/name(s)', wb.names.length, 'lost: not imported; formulas using them keep their saved value and do not update', wb.names);
  } else {
    // names are kept and written back; the ones the engine cannot calculate are kept as text, the ones the editor's rules refuse are left out
    const parts: string[] = [];
    if (wb.textOnly.count > 0) parts.push(`${wb.textOnly.count} kept as text and written back, but not calculated (a formula that uses one shows its saved value)`);
    if (wb.relative.count > 0) parts.push(`${wb.relative.count} of those with a relative reference (Excel reads it relative to the active cell, which the editor has not)`);
    if (wb.leftOut.count > 0) parts.push(`${wb.leftOut.count} left out (not a valid name, a repeated name, or a print setting of no sheet)`);
    add(
      'xlsx.definedNames',
      'named range(s)/name(s)',
      wb.textOnly.count + wb.leftOut.count,
      `${wb.leftOut.count > 0 ? 'lost' : 'approximated'}: ${parts.join('; ')}`,
      [...wb.leftOut.where, ...wb.textOnly.where],
      false,
      wb.leftOut.count > 0 ? 'lost' : 'approximated'
    );
  }
  add('xlsx.workbookProtection', 'workbook protection', wb.protected ? 1 : 0, 'kept: stored unchanged and saved back as the file had it; it is NOT enforced: the editor does not lock the structure or windows of the workbook', undefined, false, 'kept');

  // ---- parts that exist only when the feature is used ---------------------
  const count = (re: RegExp) => names.filter((n) => re.test(n)).length;
  const cellImages = await scanRichData(pkg, names);
  const mediaParts = count(/^xl\/media\//);
  const pictures = t.images.total + scan.backgroundPictures + cellImages.images;
  // (what is counted by its part alone, with no drawing that holds it, is not kept: nothing names the part)
  if (t.charts.total > 0) add('xlsx.charts', 'chart(s)', t.charts.total, `kept: the chart and its drawing are stored unchanged and saved back; the chart cannot be edited. A bar, column, line or single-series pie chart whose chart part holds cached values (c:numCache, c:strCache or a literal) is drawn read only from them, as saved (never recomputed from the cells, so a chart whose cells changed since the file was saved shows the values it was saved with; Excel's drawing is not verified, D8); any other chart (scatter, area, stacked, combined, 3-D, a log or reversed value axis, a pie of several series, a chart with no cached values, one over the caps of 64 series, 2,000 points, ${MAX_PIE_SLICES} slices of a pie or 2 MiB of part, one that is not plain markup) is a labelled placeholder, "Chart (kept, not editable)", at its place, and one whose drawing is over the paint budget says so (xlsx.charts.overBudget); the chart moves with its cells and the ranges of its series follow rows or columns that are inserted or deleted.${hiddenEffect('A chart', t.hiddenCharts.total)}`, t.charts.where, false, 'kept');
  else add('xlsx.charts', 'chart(s)', count(/^xl\/charts\/chart\d*\.xml$/), 'lost: no drawing holds the chart, so nothing names its part and it is not kept');
  // (S16: the pictures the editor draws, read only and moving with their cells, are not reported; what is reported is the ones it keeps and cannot draw)
  if (pictures > 0) add('xlsx.images', 'image(s)', pictures, `kept: stored unchanged and saved back. A picture is shown read only and cannot be edited. A picture that is not drawn shows as a labelled placeholder where it is anchored on the sheet. Not drawn: a format a browser cannot draw (EMF, WMF, TIFF), a header with no pixels or zero of them, a sheet background, a picture in a cell, a picture in a group. Not drawn: an SVG that is over 256 KiB, or that does not pass the allow-list parse (only plain shapes, paths, text and gradients: no script, style, link, use, mask, nested image or filter, no entity, character reference, CDATA or document type, no address or data URL, no chain of clip paths, no dash array in a style, no reference to what the document does not hold, at most 32 references and 16 clip paths and gradients, and limits on elements, depth, path data, text and transforms; filters are refused because a blur over a large box costs the renderer more than its file). An SVG that passes is drawn; any other is a placeholder, because a browser decodes what an SVG holds at any size. A picture whose anchor the editor does not read (a value it cannot use, over the object limit, a drawing that is not UTF-8) shows nothing and stays where the file put it.${hiddenEffect('A picture', t.hiddenImages.total)}`, t.images.where, false, 'kept');
  else if (t.imagesDrawn.total === 0) add('xlsx.images', 'image(s)', mediaParts, 'lost: no drawing or sheet holds the image, so nothing names its part and it is not kept');
  add('xlsx.images.svgOverBudget', 'SVG image(s) over the paint budget', t.svgOverBudget.total, `kept: the image part is stored unchanged and saved back, and the picture shows as a labelled placeholder ("Picture (kept, not drawn: too costly to draw, an SVG over the paint budget of one picture, xlsx.images.svgOverBudget)") where it is anchored. The editor paints an SVG once into a bitmap and draws the bitmap, so its cost is the weight of its geometry (the segments of its paths and the points of its polylines, each shape, text run, gradient, clip and opacity use, counted while the file is read; one stroke or one evenodd rule anywhere weighs every segment) times the megapixels of that bitmap (at most ${MAX_SVG_RASTER_PX} pixels, by the extent the file gives the object): a part over ${MAX_SVG_PAINT_COST} is not drawn, whatever its size in bytes, so that each shape of the measured families that is drawn (paths, polylines, rects, gradients, strokes, opacity, clips and text, distinct glyphs of emoji and symbols and their font size included) paints in at most 250 ms at the size it is drawn at (calibrated on system Chrome 156, at 1500 x 1000 down to 150 x 100 px; the weights and the measured shapes are in SVG_WEIGHTS and the pull request). Text whose font size is not a plain number, is more than four times the picture, or has more than 256 distinct glyphs is over the budget at any size. A path of 30,000 random segments with a thick stroke and an evenodd fill (7.1 s in a 1200 x 800 canvas) is over the budget at any size the editor draws. A stroke dash array is refused as an attribute, and a pattern, mask, marker, filter and use are not on the list of elements, so their cost never arises. Told once for each part; the editor decides again at the size of the box it is drawn at, and a view that holds more SVG than it can paint shows the rest as a placeholder too. Excel's drawing of the picture is not affected (D8: not verified).`, t.svgOverBudget.where, false, 'kept');
  add('xlsx.charts.overBudget', 'chart(s) over a drawing budget', t.chartOverBudget.total, `kept: the chart part is stored unchanged and saved back, and the chart shows as a labelled placeholder ("Chart (kept, not drawn: too costly to draw, over the chart paint budget, xlsx.charts.overBudget)") where it is anchored. A drawable chart (bar, column, line, single-series pie, from its cached values) is drawn as geometry only (rectangles, lines, polylines, circles and slices, no text: its labels are text of the page laid over it), painted once into a bitmap like an SVG picture, so it is charged the paint weight of that geometry times the megapixels of its bitmap (at most ${MAX_SVG_RASTER_PX} pixels, by the extent the file gives the object) against ${MAX_CHART_PAINT_COST} (the chart paint budget, tighter than one picture's: the editor, the import and the export all ask one predicate, chartPaintOver): a chart of many hundreds of points is over, at any size the editor draws or at the size of a large box. A chart is a placeholder for a cost in two more cases, told under the same id: more than ${CHART_LIMITS.maxSeries} series or ${CHART_LIMITS.maxPoints} points in its cache, or a pie of more than ${MAX_PIE_SLICES} slices (reason: cap), and a part beyond the chart parts one workbook has read (${MAX_CHART_READ_PARTS} distinct parts and ${MAX_CHART_READ_BYTES / (1024 * 1024)} MiB of them, the first by content hash: reason: budget; parsing is synchronous, so many large distinct parts would freeze the import, the export and the editor). The text of a chart is bounded too (every n-th category is named, at most ${MAX_CATEGORY_LABELS} of them, and ${MAX_LEGEND_ENTRIES} legend entries), and the editor's view holds a bounded amount of it (past it a chart is a placeholder with this id). Told once for each content hash (two parts with the same bytes are one), on import and on export. The paint is decided at the box the file gives the object (a one-cell or absolute anchor's extent); a chart in a two-cell anchor, the usual one, has no box of its own in the file (its two cells give it, and the editor works it out from the heights and widths of the rows and columns), so it is decided at the largest bitmap the editor paints (${MAX_SVG_RASTER_PX} pixels): every chart the editor could show as a placeholder for its paint is told, and the report may tell a chart that the editor draws in a smaller box, never the reverse (a box the file does not give). Excel's drawing of the chart is not affected (D8: not verified).`, t.chartOverBudget.where, false, 'kept');
  add('xlsx.tables', 'table(s)', count(/^xl\/tables\/table\d*\.xml$/), 'kept: the table definition is stored and saved back (its range follows inserted and deleted rows and columns; one that would change size stays as the file had it and is told, xlsx.package.keptAnchor), but the cells are plain cells (no table styling, filter buttons or structured references), and a table whose range no longer has its header cells in the saved file is left out of it (the save says so)', undefined, false, 'kept');
  add('xlsx.pivotTables', 'pivot table(s)', count(/^xl\/pivotTables\/pivotTable\d*\.xml$/), 'kept: the pivot table and its cache are stored and saved back (the location of the pivot table and the source range of its cache follow inserted and deleted rows and columns); the cells show the last values the file computed, and the pivot table does not refresh when its source data changes (it goes stale)', undefined, false, 'kept');
  add('xlsx.macros', 'macro project', count(/^xl\/vbaProject\.bin$/), 'lost: macros are dropped');
  add('xlsx.externalLinks', 'external workbook link(s)', count(/^xl\/externalLinks\/externalLink\d*\.xml$/), 'kept: the link parts are stored unchanged and saved back (the files they name are never opened); formulas that use them show the value the file saved', undefined, false, 'kept');
  add('xlsx.slicers', 'slicer(s)', await countSlicers(pkg, names), 'kept: stored unchanged and saved back; the slicer is not shown and does not filter anything in the editor', undefined, false, 'kept');

  // ---- rich text inside cells --------------------------------------------
  const sst = await pkg.xml('xl/sharedStrings.xml');
  const richShared = kids(sst, 'si').filter((si) => kids(si, 'r').some((r) => kid(r, 'rPr'))).length;
  add('xlsx.richText', 'cell(s) with mixed formatting inside the text', richShared + scan.richInline, 'approximated: imported as plain text');

  // ---- new summary ids ----------------------------------------------------
  add('xlsx.formulas.structuredRefs', 'formula(s) using table (structured) references', t.structured.total, 'kept: shown from the value saved in the file; table references are not calculated', t.structured.where, false, 'kept');
  if (options.knownFunctions)
    add('xlsx.formulas.unsupported', 'formula(s) using functions the editor does not have', t.unsupported.total, 'kept: shown from the value saved in the file, not calculated', scan.unsupportedNames, false, 'kept');
  if ((options.knownFunctions || options.isFormulaEvaluable) && t.cachedOnly.total > 0)
    items.push({
      id: 'xlsx.formulas.cachedOnly',
      label: 'formula(s) the editor cannot calculate (kept as saved)',
      count: t.cachedOnly.total,
      effect:
        "kept: shown from the value saved in the file; the saved value and the formula are kept and written back, and the formula's cell references follow row and column insert and delete (they do not follow anything else, and the value does not update when the cells it refers to change, so it may be out of date; Excel recalculates the formula when the file is reopened, possibly to a different result)",
      where: t.cachedOnly.where.slice(0, MAX_WHERE),
      state: 'kept',
    });
  if (options.isNumberFormatExact) {
    const inexact = styles.numberFormats(scan.usedStyles).filter((f) => !f.code || !options.isNumberFormatExact?.(f.code));
    add('xlsx.numberFormats.approximated', 'number format(s) the editor cannot show like Excel', inexact.length, 'approximated: kept as written and saved unchanged, but shown in General or with English month and day names because the editor cannot render the code like Excel', inexact.map((f) => f.label));
  }

  if (!full) return;

  // ---- full detail: formulas ---------------------------------------------
  addFull('xlsx.formulas.array', 'array formula(s)', t.array.total, 'kept: imported as an array formula over its range and saved back as one; a formula the editor cannot calculate keeps the saved values of the range', t.array.where, 'kept');
  addFull('xlsx.formulas.dynamicArray', 'dynamic-array formula(s)', t.dynamic.total, "approximated: spills like Excel's and is saved back as a dynamic array (with the range it spilled and Excel's dynamic-array metadata), so Excel shows it as a dynamic array", t.dynamic.where);
  addFull('xlsx.formulas.externalRef', 'formula(s) referencing another workbook', t.external.total, 'kept: shown from the value saved in the file; external references are not evaluated', t.external.where, 'kept');
  addFull('xlsx.formulas.volatile', 'formula(s) using volatile functions (NOW, RAND, OFFSET...)', t.volatile.total, "approximated: recalculated on import; the file's saved value is not kept", t.volatile.where);

  // ---- styles -------------------------------------------------------------
  const used = styles.usedFacts(scan.usedStyles);
  addFull('xlsx.styles.patternFill', 'cell format(s) with a pattern fill', used.patternFill, 'approximated: drawn as one flat colour, the pattern colour mixed into the colour behind it by the pattern\'s average ink coverage (every pattern but solid, the 6.25% and 12.5% grays included); the pattern and its colours are kept and saved back', undefined, 'approximated');
  addFull('xlsx.styles.gradientFill', 'cell format(s) with a gradient fill', used.gradientFill, 'approximated: drawn as its first colour stop, and saved back as a solid fill of that colour', undefined, 'approximated');
  addFull('xlsx.styles.diagonalBorder', 'cell format(s) with a diagonal border', used.diagonalBorder, 'lost: diagonal borders are dropped');
  addFull('xlsx.styles.borderStyles', 'cell format(s) with a border line style drawn approximately', used.approximateBorders.count, 'approximated: the line style is kept and saved back; on screen hair is a fine dotted line and slantDashDot a dash-dot line', used.approximateBorders.styles, 'approximated');
  addFull('xlsx.styles.shrinkToFit', 'cell format(s) that shrink the text to fit', used.shrinkToFit, 'approximated: kept and saved back; on screen the text is scaled down to the cell width, the scale is not Excel\'s', undefined, 'approximated');
  addFull('xlsx.styles.namedStyles', 'named cell style(s) in use', used.namedStyles.length, 'approximated: formatting is kept per cell; the style names are not', used.namedStyles, 'approximated');

  // ---- sheet --------------------------------------------------------------
  // (tab colour, zoom, grid lines, hidden and very hidden sheets and the 1904 date system are kept and written back: no item; the right-to-left view is
  // kept and written back but the grid is not mirrored)
  addFull('xlsx.sheet.rtl', 'right-to-left sheet(s)', t.rtl.total, 'approximated: the view is kept and written back, but the grid is not mirrored (it is shown left to right)', t.rtl.where, 'approximated');
  addFull('xlsx.sheet.customViews', 'custom view(s)', t.customViews.total + wb.customViews, 'kept: the sheets\' custom views are stored unchanged and saved back, but they cannot be switched to in the editor', t.customViews.where, 'kept');

  // ---- print --------------------------------------------------------------
  addFull('xlsx.print.setup', 'sheet(s) with page setup (orientation, paper size, scale, margins, fit to page)', t.printSetup.total, 'kept: stored unchanged and saved back (and the printer settings with it); the editor has no page setup of its own and does not print with it', t.printSetup.where, 'kept');
  // (print areas and titles are names the editor keeps and writes back when the host says it keeps names: no item then)
  if (options.isDefinedNameSupported === undefined) {
    addFull('xlsx.print.areas', 'print area(s)', wb.printAreas.length, 'lost: not imported', wb.printAreas);
    addFull('xlsx.print.titles', 'print title row/column(s)', wb.printTitles.length, 'lost: not imported', wb.printTitles);
  }
  addFull('xlsx.print.breaks', 'manual page break(s)', t.breaks.total, 'kept: saved back at the rows and columns they are at (they move when rows or columns are inserted or deleted); the editor does not show or print them', t.breaks.where, 'kept');
  addFull('xlsx.print.headersFooters', 'sheet(s) with header or footer text', t.headerFooter.total, 'kept: stored unchanged and saved back; the editor does not show or print it', t.headerFooter.where, 'kept');

  // ---- conditional formatting, validation, comments, links ----------------
  addFull('xlsx.cf.dataBarExt', 'data bar(s) with Excel 2010 extensions', t.dataBarExt.total, 'approximated: the data bar is drawn from its main (Excel 2007) rule; the Excel 2010 extension (negative bars, gradient or solid fill, axis, border, custom colours) is stored unchanged and saved back, but it is not drawn', t.dataBarExt.where, 'approximated');
  addFull('xlsx.cf.iconSetExt', 'icon set(s) with Excel 2010 extensions', t.iconSetExt.total, 'approximated: the icon set is drawn from its main (Excel 2007) rule; the Excel 2010 extension (custom icons, an icon set the base format lacks) is stored unchanged and saved back, but it is not drawn', t.iconSetExt.where, 'approximated');
  addFull('xlsx.comments.threaded', 'threaded comment(s)', t.commentsThreaded.total, 'kept: imported as comment threads with their authors, dates, replies and resolved state, and written back as threaded comments (with the note Excel keeps beside each for old versions); the persons are kept by name and id only', t.commentsThreaded.where, 'kept');
  addFull('xlsx.comments.richFormatting', 'comment(s) with formatted text', t.commentsRich.total, 'approximated: the text is imported without its formatting (bold, italics, colours, sizes)', t.commentsRich.where);
  addFull('xlsx.links.internal', 'internal hyperlink(s) (to a cell, a range or a name)', t.linksInternal.total, 'kept: the link jumps to its place in the workbook (a place that is not there is told when the link is followed)', t.linksInternal.where, 'kept');
  addFull(
    'xlsx.links.unsafeScheme',
    'hyperlink(s) that are not http, https, mailto, tel or inside the workbook (script, file, data, relative or unreadable addresses, or a blank inside an http or https address)',
    t.linksUnsafe.total,
    'approximated: the cell keeps its text, the link is not kept and is never opened or run',
    t.linksUnsafe.where,
    'approximated'
  );

  addFull(
    'xlsx.links.addressEncoded',
    'mailto or tel hyperlink(s) with a blank in the address',
    t.linksEncoded.total,
    'approximated: each plain space of the address is kept as %20 (what the editor opens and writes back); Excel was not run on such an address',
    t.linksEncoded.where,
    'approximated'
  );

  // ---- drawing objects ----------------------------------------------------
  addFull('xlsx.objects.shapes', 'shape(s) and connector(s)', t.shapes.total, `kept: stored unchanged with the drawing and saved back; shown as a labelled placeholder ("Shape (kept, not editable)") that moves with its cells, not drawn and not editable.${hiddenEffect('A shape', t.hiddenShapes.total)}`, t.shapes.where, 'kept');
  addFull('xlsx.objects.textBoxes', 'text box(es)', t.textBoxes.total, `kept: stored unchanged with the drawing and saved back; shown as a labelled placeholder ("Text box (kept, not editable)") that moves with its cells, its text not drawn and not editable.${hiddenEffect('A text box', t.hiddenTextBoxes.total)}`, t.textBoxes.where, 'kept');
  addFull('xlsx.objects.formControls', 'form control(s) (buttons, check boxes, list boxes...)', t.formControls.total, 'kept: stored unchanged and saved back, with the legacy drawing that holds their shapes; they are not drawn or usable, and a sheet that also has notes cannot keep them (the notes are written in the same drawing: the import says so)', t.formControls.where, 'kept');
  if (t.formControls.total === 0) addFull('xlsx.objects.formControls', 'form control(s) (buttons, check boxes, list boxes...)', count(/^xl\/ctrlProps\//), 'lost: no sheet names the control properties, so they are not kept');
  addFull('xlsx.objects.activeX', 'ActiveX control(s)', t.activeX.total, 'lost: ActiveX controls are components that run code, like macros, and are never kept', t.activeX.where);
  if (t.embedded.total > 0) addFull('xlsx.objects.embeddedObjects', 'embedded object(s) (OLE)', t.embedded.total, 'kept: stored unchanged and saved back, never opened or run; not drawn and not editable', t.embedded.where, 'kept');
  else addFull('xlsx.objects.embeddedObjects', 'embedded object(s) (OLE)', count(/^xl\/embeddings\//), 'lost: no sheet names the embedded object, so it is not kept');
  addFull('xlsx.objects.cellImages', 'picture(s) placed in cells', cellImages.images, 'lost: not imported');

  // ---- workbook -----------------------------------------------------------
  addFull('xlsx.workbook.calcSettings', 'non-default calculation setting(s) (manual mode, iteration, precision as displayed, R1C1)', wb.calcSettings, 'approximated: the settings are kept and written back, but the editor does not apply them: it always recalculates automatically and at full precision, does not iterate a circular reference (its cells take the circular value) and shows references in A1 style', undefined, 'approximated');
  const connections = descendants(await pkg.xml('xl/connections.xml'), 'connection').length;
  const queryTables = count(/^xl\/queryTables\/queryTable\d*\.xml$/);
  const dataModel = count(/^xl\/model\//) > 0 ? 1 : 0;
  addFull('xlsx.workbook.externalData', 'data connection(s) and data model', Math.max(connections, queryTables) + dataModel, 'lost: not imported');
  addFull('xlsx.workbook.richData', 'rich data value(s) (linked data types)', cellImages.other, 'lost: not imported');

  // ---- package ------------------------------------------------------------
  if (workbook) {
    // (a notes or threaded comments part that no sheet names is never read: it is reported like any part the importer does not know)
    const unaccounted = names.filter((n) => !isKnownPart(n) || (isCommentsPart(n) && !scan.commentParts.has(n)));
    addFull('xlsx.package.unaccountedParts', 'package part(s) the importer neither reads nor reports', unaccounted.length, 'lost: dropped without a more specific report', unaccounted);
  }
  addFull('xlsx.package.sizeLimit', 'package part(s) over the size limit', pkg.skipped.length, 'lost: not scanned, so their content is not reported', pkg.skipped);
}

async function readSheets(pkg: Package, workbook: XmlElement | undefined): Promise<SheetEntry[]> {
  const rels = new Map((await pkg.rels('xl/workbook.xml')).map((r) => [r.id, r]));
  return kids(kid(workbook, 'sheets'), 'sheet').map((s) => {
    const rel = rels.get(s.attrs.id ?? '');
    return {
      name: s.attrs.name ?? '?',
      state: s.attrs.state ?? 'visible',
      kind: rel && !rel.external ? rel.type : '',
      path: rel && !rel.external ? rel.target : undefined,
    };
  });
}

interface WorkbookFacts {
  /** The names that have no kept form (`isDefinedNameSupported` absent): as before. */
  names: string[];
  printAreas: string[];
  printTitles: string[];
  /** With `isDefinedNameSupported`: how many names are kept as text only and how many are left out, and the first few of each (as the file has them). */
  textOnly: { count: number; where: string[] };
  /** Of the names kept as text, the ones with a relative reference (also counted in `textOnly`). */
  relative: { count: number; where: string[] };
  leftOut: { count: number; where: string[] };
  /** The upper-cased names a formula may use and still be evaluated: every definition of the name is supported. */
  usableNames: ReadonlySet<string>;
  protected: boolean;
  calcSettings: number;
  customViews: number;
}

function scanWorkbook(workbook: XmlElement | undefined, sheets: SheetEntry[], options: DetectXlsxLossOptions): WorkbookFacts {
  const names: string[] = [];
  const printAreas: string[] = [];
  const printTitles: string[] = [];
  const textOnly = { count: 0, where: [] as string[] };
  const relative = { count: 0, where: [] as string[] };
  const leftOut = { count: 0, where: [] as string[] };
  const keep = options.isDefinedNameSupported;
  const seen = new Set<string>();
  const defs: Array<{ name: string; support: DefinedNameSupport }> = [];
  for (const n of kids(kid(workbook, 'definedNames'), 'definedName')) {
    const name = n.attrs.name ?? '';
    const local = n.attrs.localSheetId === undefined ? undefined : Number(n.attrs.localSheetId);
    const scope = local === undefined ? undefined : sheets[local]?.name;
    // (a name local to a chart sheet has no worksheet to belong to)
    const placed = local === undefined || sheets[local]?.kind === 'worksheet';
    if (keep === undefined) {
      if (name === '_xlnm.Print_Area') printAreas.push(scope ?? name);
      else if (name === '_xlnm.Print_Titles') printTitles.push(scope ?? name);
      else if (name && !name.startsWith('_xlnm.')) names.push(name);
      continue;
    }
    if (name === '') continue;
    const builtin = hasBuiltinPrefix(name);
    // the built-ins the editor does not keep are not names to report (the autofilter's `_FilterDatabase` and the like belong to their own features)
    if (builtin && !isKeptBuiltinName(name)) continue;
    const ref = n.text.trim().replace(/^=/, '');
    const key = `${local ?? 'w'}:${foldDefinedName(name)}`;
    const valid = (builtin ? scope !== undefined : definedNameProblem(name) === undefined) && ref.length > 0 && ref.length <= DEFINED_NAME_MAX_REFERS_TO;
    if (!valid || seen.has(key) || (local !== undefined && (scope === undefined || !placed)) || seen.size >= MAX_DEFINED_NAMES) {
      leftOut.count++;
      if (leftOut.where.length < MAX_WHERE) leftOut.where.push(name.slice(0, 64));
      continue;
    }
    seen.add(key);
    const support = keep({ name, ref, ...(scope === undefined ? {} : { scope }) });
    if (builtin) {
      if (support === false || support === 'relative') {
        textOnly.count++;
        if (textOnly.where.length < MAX_WHERE) textOnly.where.push(name.slice(0, 64));
        if (support === 'relative') relative.count++;
      }
    } else {
      defs.push({ name, support });
      if (support === 'relative') relative.count++;
    }
  }
  const protection = kid(workbook, 'workbookProtection');
  const calc = kid(workbook, 'calcPr')?.attrs ?? {};
  const calcSettings = [
    calc.calcMode === 'manual' || calc.calcMode === 'autoNoTable',
    isTrue(calc.iterate),
    calc.fullPrecision !== undefined && !isOn(calc.fullPrecision),
    calc.refMode === 'R1C1',
  ].filter(Boolean).length;
  // a name is calculated only when its definition is and so are the names it uses: the others are kept as text
  const usableNames = usableDefinedNames(defs);
  for (const { name } of defs) {
    if (usableNames.has(foldDefinedName(name))) continue;
    textOnly.count++;
    if (textOnly.where.length < MAX_WHERE) textOnly.where.push(name.slice(0, 64));
  }
  return {
    names,
    printAreas,
    printTitles,
    textOnly,
    relative,
    leftOut,
    usableNames,
    protected: isTrue(protection?.attrs.lockStructure) || isTrue(protection?.attrs.lockWindows),
    calcSettings,
    customViews: kids(kid(workbook, 'customWorkbookViews'), 'customWorkbookView').length,
  };
}


interface SheetsScan {
  unsupportedNames: string[];
  /** Cell format ids used by any cell, row or column (the default format 0 included). */
  usedStyles: Set<number>;
  richInline: number;
  backgroundPictures: number;
  /** The notes and threaded comment parts a sheet's relationships name (the only ones the importer reads). */
  commentParts: Set<string>;
  /** Whether the image a picture names is one the editor draws, by part (each image is read once, however many drawings name it). */
  drawable: Map<string, boolean>;
  /** The paint weight of each SVG image that is drawn, by part, and the parts already told as over the paint budget (each is told once, whatever number of objects name it). */
  svgWeights: Map<string, number>;
  svgOver: Set<string>;
  /** Chart parts (by content hash: two parts with the same bytes are one) already told as over a budget, once each; the weight of each chart part at the extent a chart gives it (`undefined`: not drawn); the hashes the workbook may read (`admitChartParts`). */
  chartOver: Set<string>;
  chartWeights: Map<string, number | undefined>;
  chartAdmitted: ReadonlySet<string>;
}

async function scanSheets(pkg: Package, sheets: SheetEntry[], options: ScanOptions, t: Tallies): Promise<SheetsScan> {
  const scan: SheetsScan = { unsupportedNames: [], usedStyles: new Set([0]), richInline: 0, backgroundPictures: 0, commentParts: new Set(), drawable: new Map(), svgWeights: new Map(), svgOver: new Set(), chartOver: new Set(), chartWeights: new Map(), chartAdmitted: new Set() };
  const charts = await pkg.chartParts();
  scan.chartAdmitted = admitChartParts([...charts.values()].map((c) => ({ hash: c.hash, size: c.size })));
  const scanned = sheets.filter((s): s is SheetEntry & { path: string } => !!s.path && (s.kind === 'worksheet' || s.kind === 'chartsheet'));
  let done = 0;
  for (const sheet of scanned) {
    const name = sheet.name;
    const rels = await pkg.rels(sheet.path);
    /** Shape ids that belong to a control or an embedded object, so the drawing does not count them a second time. */
    const owned = new Set<string>();

    const text = sheet.kind === 'worksheet' ? await pkg.text(sheet.path) : undefined;
    if (text !== undefined) {
      const { outer, cells, limited } = await scanSheetData(text, options);
      if (limited) pkg.skipped.push(sheet.path);
      t.structured.add(name, cells.structuredRefs);
      t.array.add(name, cells.arrays);
      t.dynamic.add(name, cells.dynamicArrays);
      t.external.add(name, cells.externalRefs);
      t.volatile.add(name, cells.volatile);
      t.unsupported.add(name, cells.unsupported);
      t.cachedOnly.add(name, cells.cachedOnly);
      t.outline.add(name, cells.outlineRows);
      for (const fn of cells.unsupportedNames) if (scan.unsupportedNames.length < MAX_WHERE && !scan.unsupportedNames.includes(fn)) scan.unsupportedNames.push(fn);
      for (const id of cells.styleIds) scan.usedStyles.add(id);
      scan.richInline += cells.richInline;
      const root = parseXml(outer);
      if (root) {
        scanWorksheet(root, outer, name, t, owned, scan.usedStyles, rels, options.isCfFormulaUsable, options.maxCfFormulaChars, options.maxDvFormulaChars);
        scan.backgroundPictures += kids(root, 'picture').length;
        scanLinks(root, rels, name, t);
      }
    }

    for (const rel of rels) {
      if (rel.type === 'drawing') await scanDrawing(pkg, rel.target, name, owned, t, scan);
      else if (rel.type === 'comments') {
        scan.commentParts.add(rel.target);
        await scanComments(pkg, rel.target, name, t);
      } else if (rel.type === 'threadedComment') {
        scan.commentParts.add(rel.target);
        t.commentsThreaded.add(name, descendants(await pkg.xml(rel.target), 'threadedComment').length);
      }
    }
    options.onSheet?.(++done, scanned.length);
  }
  return scan;
}

/**
 * The findings for the rules of the sheet's `dataValidations` (S18), by the same reading as the reader (`parseDataValidation`, `parseSqref`): a rule that is not valid for the file format, or has no range of the sheet, is not
 * kept (`dvUnsupported`); one with a formula over the host's bound is not kept either (`dvTooLong`); a title or message over Excel's limits is cut (`dvMessageCut`); a rule with a formula the host cannot calculate
 * (`usable`, the text of one as the file has it; a list typed in has none) is kept as written and not enforced (`dvKept`). The Excel 2010 form is counted by the caller (`dvExt`).
 */
function scanValidations(list: XmlElement, name: string, t: Tallies, usable: ((formula: string) => boolean) | undefined, maxFormulaChars: number | undefined): void {
  for (const child of list.children) if (child.name !== 'dataValidation' || !isMain(child)) t.dvUnsupported.add(name);
  for (const dv of kids(list, 'dataValidation')) {
    if (!isMain(dv)) continue;
    if (parseSqref(dv.attrs.sqref ?? '', MAX_CF_BLOCK_RANGES).ranges.length === 0) {
      t.dvUnsupported.add(name);
      continue;
    }
    const parsed = parseDataValidation(dv);
    if (parsed.kind === 'unsupported') t.dvUnsupported.add(name);
    else if (parsed.kind === 'tooLong') t.dvTooLong.add(name);
    else {
      const { formula1, formula2, type } = parsed.rule;
      const texts = [formula1, formula2].filter((f): f is string => f !== undefined);
      if (maxFormulaChars !== undefined && texts.some((f) => f.length > maxFormulaChars)) t.dvTooLong.add(name);
      else {
        if (parsed.cut) t.dvMessageCut.add(name);
        const typed = type === 'list' && formula1 !== undefined && isTypedList(formula1);
        if (usable !== undefined && texts.some((f) => !(typed && f === formula1) && !usable(f))) t.dvKept.add(name);
      }
    }
  }
}

/**
 * The rules of the Excel 2010 form (`x14:cfRule`, in the sheet's extension list): the data bars and icon sets that have an extension beside their main rule; any other kind of rule there (Excel writes a rule whose formula
 * reads another sheet in this form) is kept with the extension list as written and not applied (S17: `xlsx.conditionalFormatting`, the id of a rule kept as written).
 */
function scanRule(rule: XmlElement, name: string, t: Tallies): void {
  const type = rule.attrs.type;
  if (type === 'dataBar') t.dataBarExt.add(name);
  else if (type === 'iconSet') t.iconSetExt.add(name);
  else t.cf.add(name);
}

/**
 * The rules of a `conditionalFormatting` block that the reader keeps as written only, and what of a block it cannot keep at all (S17): a block with no range of the sheet (its rules are left out), and an extension
 * list or a foreign element inside a block (not kept), are `xlsx.cf.unsupported` (one for each rule, one for each element), the reader's own counts of the same; a rule of another namespace is not one.
 */
function scanBlock(block: XmlElement, name: string, t: Tallies, usable: ((formula: string) => boolean) | undefined, texts: ReadonlyArray<string | undefined>, maxFormulaChars: number | undefined): void {
  const { ranges } = parseSqref(block.attrs.sqref ?? '', MAX_CF_BLOCK_RANGES);
  for (const child of block.children) if (child.name !== 'cfRule' || !isMain(child)) t.cfUnsupported.add(name);
  if (ranges.length === 0) {
    for (const rule of kids(block, 'cfRule')) if (isMain(rule)) t.cfUnsupported.add(name);
    return;
  }
  const pivot = xsdBoolAttr(block.attrs.pivot) === true;
  kids(block, 'cfRule').forEach((rule, i) => {
    if (!isMain(rule)) return;
    const fate = cfRuleFate(rule, pivot, usable, { text: texts[i] }, maxFormulaChars);
    if (fate === 'kept') t.cf.add(name);
    else if (fate === 'unsupported') t.cfUnsupported.add(name);
    else if (fate === 'tooLong') t.cfTooLong.add(name);
  });
}

function scanWorksheet(root: XmlElement, text: string, name: string, t: Tallies, owned: Set<string>, usedStyles: Set<number>, rels: readonly Rel[], usable?: (formula: string) => boolean, maxCfFormulaChars?: number, maxDvFormulaChars?: number): void {
  if (isTrue(kid(kid(root, 'sheetViews'), 'sheetView')?.attrs.rightToLeft)) t.rtl.add(name);
  t.customViews.add(name, kids(kid(root, 'customSheetViews'), 'customSheetView').length);

  for (const col of kids(kid(root, 'cols'), 'col')) {
    const style = Number(col.attrs.style);
    if (style >= 1) usedStyles.add(style);
    if (Number(col.attrs.outlineLevel) >= 1) t.outline.add(name);
  }

  // (the text of the rules is read from the sheet's XML as the reader does, for the checks of what is kept as written; only a sheet that has blocks is scanned again)
  const blocks = kids(root, 'conditionalFormatting').filter(isMain);
  const texts = blocks.length === 0 ? [] : cfRuleTexts(text);
  blocks.forEach((cf, i) => scanBlock(cf, name, t, usable, texts[i] as ReadonlyArray<string | undefined>, maxCfFormulaChars));
  for (const cf of descendants(root, 'conditionalFormatting', 'x14'))
    for (const rule of kids(cf, 'cfRule')) scanRule(rule, name, t);

  const validations = kid(root, 'dataValidations');
  if (validations && isMain(validations)) scanValidations(validations, name, t, usable, maxDvFormulaChars);
  for (const _dv of descendants(root, 'dataValidation', 'x14')) t.dvExt.add(name);

  scanFilters(root, name, t);
  if (isTrue(kid(root, 'sheetProtection')?.attrs.sheet)) t.protect.add(name);
  t.spark.add(name, descendants(root, 'sparklineGroup').length);

  if (customPrintSetup(root)) t.printSetup.add(name);
  t.breaks.add(name, descendants(kid(root, 'rowBreaks'), 'brk').length + descendants(kid(root, 'colBreaks'), 'brk').length);
  const hf = kid(root, 'headerFooter');
  if (hf && hf.children.some((c) => c.name !== 'extLst' && hasText(c))) t.headerFooter.add(name);

  for (const o of descendants(root, 'oleObject', 'main')) {
    t.embedded.add(name);
    if (o.attrs.shapeId) owned.add(o.attrs.shapeId);
  }
  // (a `control` that names an ActiveX relationship (type `control`) is an ActiveX control, which is never kept; the others are form controls (`ctrlProp`))
  const activeXIds = new Set(rels.filter((r) => r.type === 'control').map((r) => r.id));
  for (const c of descendants(root, 'control', 'main')) {
    if (c.rattrs?.id !== undefined && activeXIds.has(c.rattrs.id)) t.activeX.add(name);
    else t.formControls.add(name);
    if (c.attrs.shapeId) owned.add(c.attrs.shapeId);
  }
}

/** The unsupported part of a sheet's filters and sort: columns whose criteria the editor does not evaluate, and sorts it does not keep (see `isEvaluableCriteria`). */
function scanFilters(root: XmlElement, name: string, t: Tallies): void {
  const filter = kids(root, 'autoFilter').find(isMain);
  for (const col of kids(filter, 'filterColumn')) if (!columnSupported(col)) t.filter.add(name);
  const sort = kid(filter, 'sortState') ?? kids(root, 'sortState').find(isMain);
  if (sort && (isTrue(sort.attrs.columnSort) || kids(sort, 'sortCondition').some((c) => (c.attrs.sortBy ?? 'value') !== 'value' || (c.attrs.customList ?? '') !== ''))) t.filter.add(name);
}

function columnSupported(col: XmlElement): boolean {
  const filters = kid(col, 'filters');
  if (filters) return kids(filters, 'dateGroupItem').length === 0;
  const custom = kid(col, 'customFilters');
  if (custom) {
    const items = kids(custom, 'customFilter').map((f) => ({ operator: (f.attrs.operator ?? 'equal') as SpreadsheetFilterOperator, value: f.attrs.val ?? '' }));
    return items.length >= 1 && items.length <= 2 && isEvaluableCriteria({ kind: 'custom', ...(isTrue(custom.attrs.and) ? { and: true as const } : {}), items });
  }
  // a column whose one record is the x14 `NoIcons` icon filter does not filter either: [MS-XLSX] CT_IconFilter says the record "does not specify a filter and MUST be ignored";
  // the editor keeps it as inert data and writes it back, so nothing of it is lost
  if (isNoIconsColumn(col)) return true;
  // a column that has no criteria filters nothing; the other kinds (top 10, dynamic, colour, icon) are not evaluated, nor is an `mc:AlternateContent`
  // ([MS-XLSX] 2.2.4: the x14 icon filter, or the x14 forms of the others, with a Fallback), which the editor does not evaluate whatever its Choice holds
  return !col.children.some((e) => ['top10', 'dynamicFilter', 'colorFilter', 'iconFilter', 'AlternateContent'].includes(e.name));
}

/** A `filterColumn` whose only content is an `mc:AlternateContent` ([MS-XLSX] 2.2.4) with the x14 `iconFilter` of `NoIcons` in its first `Choice` the reader understands (`x14`, set by `requiresX14` as the reader uses it; a `Fallback` is not read). */
function isNoIconsColumn(col: XmlElement): boolean {
  const content = col.children.filter((e) => e.name !== 'extLst');
  if (content.length !== 1 || content[0].name !== 'AlternateContent' || content[0].ns !== 'mc') return false;
  const choice = content[0].children.find((c) => c.name === 'Choice' && c.ns === 'mc' && c.x14);
  const icons = choice?.children ?? [];
  return choice !== undefined && icons.length === 1 && icons[0].name === 'iconFilter' && icons[0].ns === 'x14' && icons[0].attrs.iconSet === 'NoIcons';
}

function scanLinks(root: XmlElement, rels: Rel[], name: string, t: Tallies): void {
  const links = kids(kid(root, 'hyperlinks'), 'hyperlink');
  // by id, the first of an id as `find` gave it: one lookup per hyperlink, not a pass over the relationships (60,000 of each was quadratic)
  const byId = new Map<string, Rel>();
  if (links.length > 0) for (const r of rels) if (!byId.has(r.id)) byId.set(r.id, r);
  for (const link of links) {
    const rel = link.attrs.id === undefined ? undefined : byId.get(link.attrs.id);
    if (rel) {
      const checked = checkLinkAddress(rel.raw);
      if (!checked.ok) t.linksUnsafe.add(name);
      else if (checked.encoded) t.linksEncoded.add(name);
    } else if (link.attrs.location !== undefined && cleanLocation(link.attrs.location) !== undefined) t.linksInternal.add(name);
  }
}

async function scanDrawing(pkg: Package, part: string, name: string, owned: ReadonlySet<string>, t: Tallies, scan: SheetsScan): Promise<void> {
  const drawable = scan.drawable;
  const { bytes, root: drawing } = await pkg.drawing(part);
  // (S16: a picture is drawn by the editor when the reader models it as an object (`readDrawingBytes`, the same function the import uses: an anchor it cannot use is not one) and the image it names is a format a browser
  // draws, by the signature of its bytes, with pixels to bound; so it is not a loss. Every other picture is kept as written and reported, drawn as a placeholder where the reader models its anchor and not at all where it does
  // not. The import's own limits (count, bytes, pixels) are told by the reader, not guessed here)
  const targets = new Map((await pkg.rels(part)).filter((r) => !r.external).map((r) => [r.id, r.target] as const));
  const read = bytes === undefined ? undefined : readDrawingBytes(bytes, part, targets, DEFAULT_IMPORT_LIMITS.maxObjects);
  let drawn = 0;
  for (const object of read?.objects ?? []) {
    if (object.hidden === true) {
      if (object.kind === 'image') t.hiddenImages.add(name);
      else if (object.kind === 'chart') t.hiddenCharts.add(name);
      else if (object.kind === 'shape') t.hiddenShapes.add(name);
      else if (object.kind === 'textbox') t.hiddenTextBoxes.add(name);
    }
    // (S16 X11c: a chart the editor draws read only from its cached values that is a placeholder for what it costs (over the paint budget at the extent the file gives it, more series or points than the reader draws, or beyond the chart parts one workbook reads) is told once for each content hash: the
    // export tells the same chart under the same key. What it does not draw at all, a type, a cache, a part, is the placeholder `xlsx.charts` tells)
    const chart = object.kind === 'chart' ? object.parts[0] : undefined;
    const held = chart === undefined ? undefined : (await pkg.chartParts()).get(chart);
    if (held?.bytes !== undefined && object.hidden !== true && !scan.chartOver.has(held.hash)) {
      if (chartOver(held.hash, held.bytes, chartBoxOf(object.anchor, object.size), scan.chartAdmitted, scan.chartWeights) !== undefined) {
        scan.chartOver.add(held.hash);
        t.chartOverBudget.add(name);
      }
    }
    const target = object.kind === 'image' ? object.parts[0] : undefined;
    if (target === undefined) continue;
    if (!drawable.has(target)) {
      const data = await pkg.bytes(target);
      const info = data === undefined ? undefined : sniffImage(data);
      drawable.set(target, info !== undefined && isDrawnFormat(info.format) && withinPixels(info, Number.MAX_SAFE_INTEGER));
      if (info?.weight !== undefined) scan.svgWeights.set(target, info.weight);
    }
    // (a picture the file hides is not drawn, whatever its image: it is kept and told below; an SVG over the paint budget at the extent the file gives it is a placeholder, told once for its part)
    const weight = scan.svgWeights.get(target);
    const over = weight !== undefined && svgOverBudgetAt(weight, object.size);
    if (over && object.hidden !== true && !scan.svgOver.has(target)) {
      scan.svgOver.add(target);
      t.svgOverBudget.add(name);
    }
    if (drawable.get(target) === true && object.hidden !== true && !over) drawn++;
  }
  let pictures = 0;
  walk(drawing, (e) => {
    if (e.ns !== 'xdr' || e.name !== 'pic') return;
    const id = descendants(e, 'cNvPr')[0]?.attrs.id;
    if (id === undefined || !owned.has(id)) pictures++;
  });
  t.imagesDrawn.add(name, drawn);
  t.images.add(name, Math.max(0, pictures - drawn));
  walk(drawing, (e) => {
    if (e.ns !== 'xdr') return;
    const id = descendants(e, 'cNvPr')[0]?.attrs.id;
    if (id !== undefined && owned.has(id)) return;
    if (e.name === 'pic') return;
    if (e.name === 'cxnSp') t.shapes.add(name);
    else if (e.name === 'graphicFrame') {
      if (descendants(e, 'chart').length > 0) t.charts.add(name);
    } else if (e.name === 'sp') {
      if (isTrue(descendants(e, 'cNvSpPr')[0]?.attrs.txBox)) t.textBoxes.add(name);
      else t.shapes.add(name);
    }
  });
}

const EMPHASIS = ['b', 'i', 'u', 'strike', 'vertAlign'];
const signature = (rPr: XmlElement | undefined): string =>
  JSON.stringify((rPr?.children ?? []).map((e) => [e.name, e.attrs]));

/**
 * True when a note's text is formatted beyond what every note has. Excel and LibreOffice write a bold run for the author
 * line (`Author:` + newline) and plain run properties (font, size, colour) on the rest; neither counts.
 */
function hasFormattedRuns(comment: XmlElement): boolean {
  let runs = descendants(kid(comment, 'text'), 'r');
  const first = runs[0];
  if (first && kid(kid(first, 'rPr'), 'b') && kid(first, 't')?.text.endsWith('\n')) runs = runs.slice(1);
  const props = runs.map((r) => kid(r, 'rPr'));
  if (props.some((p) => EMPHASIS.some((e) => kid(p, e)))) return true;
  return new Set(props.map(signature)).size > 1;
}

async function scanComments(pkg: Package, part: string, name: string, t: Tallies): Promise<void> {
  const comments = descendants(await pkg.xml(part), 'comment');
  t.commentsRich.add(name, comments.filter(hasFormattedRuns).length);
}

/** Pictures placed in cells (`IMAGE`, "Place in cell") and other rich values, from the richData parts. */
async function scanRichData(pkg: Package, names: string[]): Promise<{ images: number; other: number }> {
  let images = descendants(await pkg.xml('xl/cellimages.xml'), 'cellImage').length;
  let other = 0;
  if (names.some((n) => n.startsWith('xl/richData/'))) {
    const structures = descendants(await pkg.xml('xl/richData/rdrichvaluestructure.xml'), 's').map((s) => s.attrs.t);
    for (const rv of descendants(await pkg.xml('xl/richData/rdrichvalue.xml'), 'rv')) {
      if (structures[Number(rv.attrs.s)] === '_localImage') images++;
      else other++;
    }
    // parts that exist but hold no readable value still mean rich data
    if (images + other === 0) other = 1;
  }
  return { images, other };
}

async function countSlicers(pkg: Package, names: string[]): Promise<number> {
  let n = 0;
  for (const part of names.filter((p) => /^xl\/slicers\/slicer\d*\.xml$/.test(p)))
    n += Math.max(1, descendants(await pkg.xml(part), 'slicer').length);
  return n;
}
