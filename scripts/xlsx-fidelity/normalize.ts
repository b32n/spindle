/**
 * Turns a sheets-core `WorkbookData` into a stable JSON model for the goldens: random ids and pool keys are
 * replaced by positions (`A1`, `s1`, `f1`), the stable-id formula AST is dropped (the formula text stays),
 * binary payloads become digests, and nothing time- or machine-dependent is kept.
 */
import { createHash } from 'node:crypto';
import { isObj } from '../fidelity-core/diff';
import type { Json, JsonObject, ModelCounts } from '../fidelity-core/types';

/** `0` -> `A`, `26` -> `AA`. */
export function colName(index: number): string {
  let n = index;
  let name = '';
  do {
    name = String.fromCharCode(65 + (n % 26)) + name;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return name;
}

export const cellAddress = (row: number, col: number): string => `${colName(col)}${row + 1}`;

/**
 * Engine-computed numbers are kept to 13 significant digits (Excel stores 15). The last digits of iterative or
 * power-based results such as `PV` or `RATE` depend on the V8 build's `Math.pow` and `Math.exp` (Node 22 and 24
 * differ, down to the 15th digit for an iterative result, so 14 digits would sit on a rounding boundary), and a
 * golden must be identical on both. Applied only to the value of a formula cell, never to literals, cached values
 * or the round-trip comparison, so a 13-digit integer or a 15-digit literal is recorded exactly.
 */
export const stableNumber = (n: number): number => Number(n.toPrecision(13));

const sha256 = (data: Uint8Array | string): string =>
  createHash('sha256').update(data).digest('hex');

const DATA_URL = /^data:([^;,]*)(?:;[^,]*)?;base64,([\s\S]*)$/;

/**
 * Replace binary payloads (typed arrays, buffers and base64 data URLs) with their size and SHA-256, so a model
 * that carries images stays small and stable. Dates become ISO strings, maps and sets arrays. Everything else
 * is returned unchanged.
 */
export function digestBinaries(value: unknown): Json {
  if (value instanceof Uint8Array) return { bytes: value.length, sha256: sha256(value) };
  if (value instanceof ArrayBuffer) return digestBinaries(new Uint8Array(value));
  if (typeof value === 'string') {
    const m = DATA_URL.exec(value);
    if (!m) return value;
    const bytes = Buffer.from(m[2], 'base64');
    return { dataUrl: m[1], bytes: bytes.length, sha256: sha256(bytes) };
  }
  if (value instanceof Date)
    return Number.isNaN(value.getTime()) ? 'Invalid Date' : value.toISOString();
  if (value instanceof Map) return digestBinaries([...value.entries()]);
  if (value instanceof Set) return digestBinaries([...value]);
  if (Array.isArray(value)) return value.map(digestBinaries);
  if (value && typeof value === 'object') {
    const out: JsonObject = {};
    for (const [k, v] of Object.entries(value)) if (v !== undefined) out[k] = digestBinaries(v);
    return out;
  }
  if (typeof value === 'number' && !Number.isFinite(value)) return `#number:${String(value)}`;
  return (value ?? null) as Json;
}

/**
 * Keys (anywhere inside a comment thread) whose values change from run to run: the generated ids, the anchor's row and column ids, and the times
 * the editor sets. What a file gives is kept (the dates, `status`, `authorId`, the authors and texts): an import makes them the same every run.
 */
const VOLATILE_THREAD_KEYS = /^(id|rowId|colId|updatedAt|editedAt|resolvedAt|resolvedBy|timestamp)$/;

function scrubThread(value: unknown): Json {
  if (Array.isArray(value)) return value.map(scrubThread);
  if (value && typeof value === 'object') {
    const out: JsonObject = {};
    for (const [k, v] of Object.entries(value))
      if (v !== undefined && !VOLATILE_THREAD_KEYS.test(k)) out[k] = scrubThread(v);
    return out;
  }
  return digestBinaries(value);
}

type Loose = Record<string, unknown>;
const asArray = (v: unknown): unknown[] => (Array.isArray(v) ? v : []);
const asObj = (v: unknown): Loose => (v && typeof v === 'object' ? (v as Loose) : {});

const lastSegment = (type: unknown): string => String(type).slice(String(type).lastIndexOf('/') + 1);

/** An opaque relationship as the golden shows it: its id, the kind of relationship and what it points at. */
const relJson = (rel: unknown): Json => {
  const r = asObj(rel);
  return { id: String(r.id), kind: lastSegment(r.type), target: String(r.target), ...(r.external === true ? { external: true } : {}) };
};

/** A kept element as the golden shows it: its name, its size and SHA-256, the text itself when it is short, and its relationships. */
const fragmentJson = (fragment: unknown): Json => {
  const f = asObj(fragment);
  const xml = String(f.xml ?? '');
  const out: JsonObject = { element: String(f.element), chars: xml.length, sha256: sha256(xml) };
  if (xml.length <= 600) out.xml = xml;
  const rels = asArray(f.rels);
  if (rels.length > 0) out.rels = rels.map(relJson);
  return out;
};

/** What the workbook keeps as written: the graph of parts (name, content type, hash, size, relationships) and its own elements. */
function opaqueWorkbookJson(wb: Loose): Json | undefined {
  const opaque = asObj(wb.opaque);
  if (!wb.opaque) return undefined;
  const sizes = new Map(asArray(wb.opaqueParts).map(asObj).map((p) => [String(p.hash), (p.bytes as Uint8Array | undefined)?.length ?? 0] as const));
  return {
    parts: asArray(opaque.parts)
      .map(asObj)
      .map((p) => ({ name: String(p.name), contentType: String(p.contentType), sha256: String(p.hash), bytes: sizes.get(String(p.hash)) ?? 'missing', ...(asArray(p.rels).length > 0 ? { rels: asArray(p.rels).map(relJson) } : {}) }) as Json)
      .sort((a, b) => ((a as JsonObject).name as string).localeCompare((b as JsonObject).name as string)),
    fragments: asArray(opaque.fragments).map(fragmentJson),
    rels: asArray(opaque.rels).map(relJson),
  };
}

/** Names of the package parts the workbook keeps as written (the ledger's `opaque`). */
export function opaquePartNames(data: unknown): Set<string> {
  return new Set(asArray(asObj(asObj(data).opaque).parts).map((p) => String(asObj(p).name)));
}

/** Stable form of one workbook as returned by `getData()`. Never throws on a malformed shape. */
export function normalizeWorkbook(data: unknown): JsonObject {
  const wb = asObj(data);
  const styles = new Map<string, string>(); // pool id -> s1, s2 ... in first-use order
  const formats = new Map<string, string>();
  const stylePool = asObj(wb.stylePool);
  const formatPool = asObj(wb.formatPool);
  const outStyles: JsonObject = {};
  const outFormats: JsonObject = {};
  const refOf = (
    id: unknown,
    pool: Loose,
    ordinals: Map<string, string>,
    prefix: string,
    out: JsonObject
  ): string => {
    const key = String(id);
    let ref = ordinals.get(key);
    if (!ref) {
      ref = `${prefix}${ordinals.size + 1}`;
      ordinals.set(key, ref);
      out[ref] = key in pool ? digestBinaries(pool[key]) : { unresolved: true };
    }
    return ref;
  };

  const sheetsIn = asArray(wb.sheets).map(asObj);
  const sheets: Json[] = sheetsIn.map((sheet) => {
    const rowIndex = new Map<string, number>();
    const colIndex = new Map<string, number>();
    for (const [i, id] of asArray(sheet.rowOrder) as Array<[number, string]>) rowIndex.set(id, i);
    for (const [i, id] of asArray(sheet.colOrder) as Array<[number, string]>) colIndex.set(id, i);
    const rowOf = (id: unknown) => rowIndex.get(String(id));
    const colOf = (id: unknown) => colIndex.get(String(id));

    const placed: Array<{ row: number; col: number; cell: Loose }> = [];
    for (const entry of asArray(sheet.cells).map(asObj)) {
      const [rowId, colId] = String(entry.key).split(':');
      const row = rowOf(rowId);
      const col = colOf(colId);
      if (row === undefined || col === undefined) continue; // a cell without a position cannot be addressed
      placed.push({ row, col, cell: asObj(entry.cell) });
    }
    // Position order, so pool ordinals (s1, s2 ...) are assigned the same way on every run.
    placed.sort((a, b) => a.row - b.row || a.col - b.col);
    const cells = placed.map(({ row, col, cell }) => {
      const value = digestBinaries(cell.value);
      const json: JsonObject = {
        value:
          typeof cell.formula === 'string' && typeof value === 'number'
            ? stableNumber(value)
            : value,
      };
      if (typeof cell.formula === 'string') json.formula = cell.formula;
      if (cell.cachedOnly === true) json.cachedOnly = true;
      const span = asObj(cell.arraySpan);
      if (typeof span.rows === 'number' && typeof span.cols === 'number') json.arraySpan = { rows: span.rows, cols: span.cols };
      if (cell.styleId) json.style = refOf(cell.styleId, stylePool, styles, 's', outStyles);
      if (cell.formatId) json.format = refOf(cell.formatId, formatPool, formats, 'f', outFormats);
      if (cell.hyperlink !== undefined) json.hyperlink = digestBinaries(cell.hyperlink);
      return { row, col, json };
    });

    const config = asObj(sheet.config);
    const byRow = (pairs: unknown) =>
      Object.fromEntries(
        (asArray(pairs) as Array<[string, unknown]>)
          .map(([id, v]) => [rowOf(id), v] as const)
          .filter(([r]) => r !== undefined)
          .sort((a, b) => (a[0] as number) - (b[0] as number))
          .map(([r, v]) => [String((r as number) + 1), digestBinaries(v)])
      );
    const byCol = (pairs: unknown) =>
      Object.fromEntries(
        (asArray(pairs) as Array<[string, unknown]>)
          .map(([id, v]) => [colOf(id), v] as const)
          .filter(([c]) => c !== undefined)
          .sort((a, b) => (a[0] as number) - (b[0] as number))
          .map(([c, v]) => [colName(c as number), digestBinaries(v)])
      );
    const rowsList = (ids: unknown) =>
      asArray(ids)
        .map(rowOf)
        .filter((r): r is number => r !== undefined)
        .sort((a, b) => a - b)
        .map((r) => r + 1);
    const colsList = (ids: unknown) =>
      asArray(ids)
        .map(colOf)
        .filter((c): c is number => c !== undefined)
        .sort((a, b) => a - b)
        .map(colName);
    const merges = asArray(config.mergedRegions)
      .map(asObj)
      .map((r) => [rowOf(r.startRowId), colOf(r.startColId), rowOf(r.endRowId), colOf(r.endColId)])
      .filter((p): p is [number, number, number, number] => p.every((n) => n !== undefined))
      .sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2] || a[3] - b[3])
      .map(([r1, c1, r2, c2]) => `${cellAddress(r1, c1)}:${cellAddress(r2, c2)}`);

    const outConfig: JsonObject = {
      frozenRows: (config.frozenRows as number | undefined) ?? 0,
      frozenCols: (config.frozenCols as number | undefined) ?? 0,
      showGridLines: (config.showGridLines as boolean | undefined) ?? true,
      rowHeights: byRow(config.rowHeights),
      colWidths: byCol(config.colWidths),
      hiddenRows: rowsList(config.hiddenRows),
      hiddenCols: colsList(config.hiddenCols),
      merges,
      filters: byCol(config.filters),
      sortOrder: digestBinaries(config.sortOrder ?? []),
    };
    // default formats of columns and rows (S6): by column letter / row number, the style and format as pool ordinals
    const lineFormat = (v: unknown): Json => {
      const line = asObj(v);
      const out: JsonObject = {};
      if (line.styleId) out.style = refOf(line.styleId, stylePool, styles, 's', outStyles);
      if (line.formatId) out.format = refOf(line.formatId, formatPool, formats, 'f', outFormats);
      return out;
    };
    const colStyles = byCol(asArray(config.colStyles).map((e) => [(e as unknown[])[0], lineFormat((e as unknown[])[1])]));
    const rowStyles = byRow(asArray(config.rowStyles).map((e) => [(e as unknown[])[0], lineFormat((e as unknown[])[1])]));
    if (Object.keys(colStyles).length > 0) outConfig.colStyles = colStyles;
    if (Object.keys(rowStyles).length > 0) outConfig.rowStyles = rowStyles;
    // sheet properties (S7): only when the sheet has them, so a sheet without is dumped as before
    if (config.visibility !== undefined) outConfig.visibility = String(config.visibility);
    if (config.tabColor !== undefined) outConfig.tabColor = String(config.tabColor);
    if (config.zoom !== undefined) outConfig.zoom = Number(config.zoom);
    if (config.rtl === true) outConfig.rtl = true;
    if (config.defaultRowHeight !== undefined)
      outConfig.defaultRowHeight = config.defaultRowHeight as number;
    if (config.defaultColWidth !== undefined)
      outConfig.defaultColWidth = config.defaultColWidth as number;

    // what the sheet keeps as written (S15): its elements, and its page breaks and ignored errors at the places they are at (the ids are random)
    const keptSheet = asObj(config.opaque);
    if (config.opaque !== undefined) {
      const breaks = (list: unknown, at: (id: unknown) => number | undefined): Json =>
        asArray(list).map(asObj).flatMap((b) => {
          const index = at(b.id);
          return index === undefined ? [] : [{ at: index, ...(b.min !== undefined ? { min: b.min } : {}), ...(b.max !== undefined ? { max: b.max } : {}), ...(b.man === true ? { man: true } : {}), ...(b.pt === true ? { pt: true } : {}) } as Json];
        });
      const opaqueOut: JsonObject = { fragments: asArray(keptSheet.fragments).map(fragmentJson) };
      if (typeof keptSheet.sheetId === 'number') opaqueOut.sheetId = keptSheet.sheetId;
      if (asArray(keptSheet.rels).length > 0) opaqueOut.rels = asArray(keptSheet.rels).map(relJson);
      if (asArray(keptSheet.rowBreaks).length > 0) opaqueOut.rowBreaks = breaks(keptSheet.rowBreaks, rowOf);
      if (asArray(keptSheet.colBreaks).length > 0) opaqueOut.colBreaks = breaks(keptSheet.colBreaks, colOf);
      if (asArray(keptSheet.ignoredErrors).length > 0)
        opaqueOut.ignoredErrors = asArray(keptSheet.ignoredErrors).map(asObj).map((e) => ({
          ranges: asArray(e.regions).map(asObj).flatMap((r) => {
            const [r1, c1, r2, c2] = [rowOf(r.startRowId), colOf(r.startColId), rowOf(r.endRowId), colOf(r.endColId)];
            return [r1, c1, r2, c2].some((n) => n === undefined) ? [] : [`${cellAddress(r1 as number, c1 as number)}:${cellAddress(r2 as number, c2 as number)}`];
          }),
          flags: digestBinaries(e.flags),
        })) as Json;
      outConfig.opaque = opaqueOut;
    }

    // the objects of the sheet's drawing (S16) at the cells they are at (the ids are random): kind, anchor, name, alternative text, the parts, the verdict on a picture
    if (asArray(config.objects).length > 0 || config.objectsRest !== undefined) {
      const corner = (c: unknown): Json => {
        const o = asObj(c);
        return { at: cellAddress(rowOf(o.rowId) ?? -1, colOf(o.colId) ?? -1), ...(o.colOff !== 0 ? { colOff: o.colOff as number } : {}), ...(o.rowOff !== 0 ? { rowOff: o.rowOff as number } : {}) };
      };
      outConfig.objects = asArray(config.objects).map(asObj).map((o): Json => {
        const anchor = asObj(o.anchor);
        return {
          kind: String(o.kind),
          anchor: String(anchor.type),
          ...(anchor.from ? { from: corner(anchor.from) } : {}),
          ...(anchor.to ? { to: corner(anchor.to) } : {}),
          ...(anchor.editAs ? { editAs: String(anchor.editAs) } : {}),
          ...(anchor.pos ? { pos: anchor.pos as Json } : {}),
          ...(o.size ? { size: o.size as Json } : {}),
          ...(o.name !== undefined ? { name: String(o.name) } : {}),
          ...(o.alt !== undefined ? { alt: String(o.alt) } : {}),
          parts: asArray(o.partRefs).map((r) => String(asObj(r).name)),
          ...(o.image ? { image: o.image as Json } : {}),
          ...(o.crop ? { crop: o.crop as Json } : {}),
        };
      });
      if (config.objectsRest !== undefined) outConfig.objectsRest = Number(config.objectsRest);
    }

    // the conditional formats of the sheet (S17), in the order the file gave them, at the cells they are at (ids are random): the kind and what it holds, a formula as its text and whether the engine can calculate it,
    // and only when the sheet has rules, so a sheet without is dumped as before
    if (asArray(config.cfRules).length > 0) {
      const formulaJson = (f: unknown): Json => ({ text: String(asObj(f).text), calculable: asObj(f).ast !== undefined });
      const valueJson = (v: unknown): Json => {
        const o = asObj(v);
        return Object.fromEntries(Object.entries(o).map(([k, x]) => [k, k === 'formula' ? formulaJson(x) : (x as Json)])) as Json;
      };
      // (one line a rule, its ranges as one text: a file may have thousands, and a golden of a rule a screen tall is not a golden anyone reads)
      outConfig.conditionalFormats = asArray(config.cfRules).map(asObj).map((r): Json => {
        const out: JsonObject = {
          ranges: asArray(r.ranges).map(asObj).flatMap((g) => {
            const [r1, c1, r2, c2] = [rowOf(g.startRowId), colOf(g.startColId), rowOf(g.endRowId), colOf(g.endColId)];
            return [r1, c1, r2, c2].some((n) => n === undefined) ? [] : [`${cellAddress(r1 as number, c1 as number)}:${cellAddress(r2 as number, c2 as number)}`];
          }).join(' '),
        };
        for (const [key, value] of Object.entries(r)) {
          if (key === 'id' || key === 'ranges') continue;
          // (the anchor is the ids of a cell, which are random: the cell it is at)
          if (key === 'anchor') {
            const [row, col] = [rowOf(asObj(value).rowId), colOf(asObj(value).colId)];
            out.anchor = row === undefined || col === undefined ? 'orphaned' : cellAddress(row, col);
          } else if (key === 'formula') out.formula = formulaJson(value);
          else if (key === 'formulas') out.formulas = asArray(value).map(formulaJson);
          else if (key === 'min' || key === 'max') out[key] = valueJson(value);
          else if (key === 'thresholds') out.thresholds = asArray(value).map(valueJson);
          else if (key === 'stops') out.stops = asArray(value).map(asObj).map((s) => ({ value: valueJson(s.value), color: s.color as Json }));
          else out[key] = value as Json;
        }
        return JSON.stringify(out);
      });
    }

    // the data validations of the sheet (S18), as the conditional formats are: in the order the file gave them, at the cells they are at, a formula as its text and whether the engine can calculate it, a list typed in as its
    // items; and the attributes of the file's list, only when the sheet has them
    if (asArray(config.dvRules).length > 0) {
      const formulaJson = (f: unknown): Json => ({ text: String(asObj(f).text), calculable: asObj(f).ast !== undefined });
      outConfig.dataValidations = asArray(config.dvRules).map(asObj).map((r): Json => {
        const out: JsonObject = {
          ranges: asArray(r.ranges).map(asObj).flatMap((g) => {
            const [r1, c1, r2, c2] = [rowOf(g.startRowId), colOf(g.startColId), rowOf(g.endRowId), colOf(g.endColId)];
            return [r1, c1, r2, c2].some((n) => n === undefined) ? [] : [`${cellAddress(r1 as number, c1 as number)}:${cellAddress(r2 as number, c2 as number)}`];
          }).join(' '),
        };
        for (const [key, value] of Object.entries(r)) {
          if (key === 'id' || key === 'ranges') continue;
          if (key === 'anchor') {
            const [row, col] = [rowOf(asObj(value).rowId), colOf(asObj(value).colId)];
            out.anchor = row === undefined || col === undefined ? 'orphaned' : cellAddress(row, col);
          } else if (key === 'formula1' || key === 'formula2') out[key] = formulaJson(value);
          else out[key] = value as Json;
        }
        return JSON.stringify(out);
      });
    }
    if (config.dvSettings !== undefined) outConfig.dataValidationSettings = config.dvSettings as Json;

    const threads = asArray(sheet.threads)
      .map(asObj)
      .map((t) => {
        const anchor = asObj(t.anchor);
        const row = rowOf(anchor.rowId);
        const col = colOf(anchor.colId);
        const rest = scrubThread({ ...t, anchor: undefined });
        return {
          anchor: row === undefined || col === undefined ? 'orphaned' : cellAddress(row, col),
          ...(rest as JsonObject),
        } as Json;
      });

    return {
      name: String(sheet.name),
      rowCount: Number(sheet.rowCount),
      colCount: Number(sheet.colCount),
      config: outConfig,
      cells: Object.fromEntries(cells.map((c) => [cellAddress(c.row, c.col), c.json])),
      threads,
    };
  });

  const activeIndex = sheetsIn.findIndex((s) => s.id === wb.activeSheetId);
  const out: JsonObject = {
    activeSheet: activeIndex < 0 ? 0 : activeIndex,
    defaultRowHeight: Number(wb.defaultRowHeight),
    defaultColWidth: Number(wb.defaultColWidth),
    styles: outStyles,
    formats: outFormats,
    sheets,
  };
  // workbook properties (S7): the 1904 date system and the calculation settings, only when the workbook has them
  if (wb.date1904 === true) out.date1904 = true;
  if (wb.calcSettings !== undefined) out.calcSettings = digestBinaries(wb.calcSettings);
  // what the workbook keeps as written (S15), only when it keeps something
  const kept = opaqueWorkbookJson(wb);
  if (kept !== undefined) out.opaque = kept;
  // defined names (S8): the scope is the place of the sheet (ids are random), absent for the workbook's
  const names = asArray(wb.names).map(asObj);
  if (names.length > 0) {
    out.names = names.map((n) => {
      const scope = typeof n.scope === 'string' ? sheetsIn.findIndex((s) => s.id === n.scope) : undefined;
      const entry: JsonObject = { name: String(n.name), refersTo: String(n.refersTo) };
      if (scope !== undefined) entry.scope = scope;
      if (n.hidden === true) entry.hidden = true;
      if (typeof n.comment === 'string') entry.comment = n.comment;
      return entry as Json;
    });
  }
  return out;
}

const DYNAMIC_REFS = new Set(['style', 'format']);

/** Inline the style and format pools into each cell (so a pool renumbering is not a difference) for diffing. */
export function resolvePools(model: Json): Json {
  if (!isObj(model)) return model;
  const styles = isObj(model.styles) ? model.styles : {};
  const formats = isObj(model.formats) ? model.formats : {};
  const sheets = Array.isArray(model.sheets) ? model.sheets : [];
  const { styles: _s, formats: _f, ...rest } = model;
  void _s;
  void _f;
  return {
    ...rest,
    sheets: sheets.map((sheet) => {
      if (!isObj(sheet) || !isObj(sheet.cells)) return sheet;
      const cells: JsonObject = {};
      for (const [addr, cell] of Object.entries(sheet.cells)) {
        if (!isObj(cell)) {
          cells[addr] = cell;
          continue;
        }
        const next: JsonObject = { ...cell };
        for (const key of DYNAMIC_REFS) {
          const ref = cell[key];
          if (typeof ref === 'string')
            next[key] = (key === 'style' ? styles : formats)[ref] ?? { unresolved: true };
        }
        cells[addr] = next;
      }
      return { ...sheet, cells };
    }),
  };
}

/** Size counters of a normalised model: sheets, cells, formulas, merges, pooled styles and formats. */
export function countWorkbook(model: Json): ModelCounts {
  const counts: ModelCounts = {
    sheets: 0,
    cells: 0,
    formulas: 0,
    merges: 0,
    styles: 0,
    formats: 0,
  };
  if (!isObj(model)) return counts;
  counts.styles = isObj(model.styles) ? Object.keys(model.styles).length : 0;
  counts.formats = isObj(model.formats) ? Object.keys(model.formats).length : 0;
  const sheets = Array.isArray(model.sheets) ? model.sheets : [];
  counts.sheets = sheets.length;
  for (const sheet of sheets) {
    if (!isObj(sheet)) continue;
    const cells = isObj(sheet.cells) ? Object.values(sheet.cells) : [];
    counts.cells += cells.length;
    counts.formulas += cells.filter((c) => isObj(c) && typeof c.formula === 'string').length;
    const config = isObj(sheet.config) ? sheet.config : {};
    counts.merges += Array.isArray(config.merges) ? config.merges.length : 0;
  }
  return counts;
}

/** Folds cell addresses and row/column keys out of a diff path so `byField` stays readable. */
export function diffField(path: string): string {
  return path
    .replace(/\[\d+\]/g, '[]')
    .replace(/\.cells\.[A-Z]+\d+/g, '.cells.*')
    .replace(/\.(rowHeights|colWidths|filters)\.[A-Z0-9]+/g, '.$1.*');
}

/** Replace absolute repository paths in an error message so goldens do not depend on the checkout location. */
export function scrubMessage(message: string, roots: string[]): string {
  return roots
    .filter(Boolean)
    .sort((a, b) => b.length - a.length)
    .reduce((m, root) => m.split(root).join('<repo>'), message);
}
