import type { ImportLossItem, SpreadsheetExportInput, SpreadsheetImportResult, XlsxOpaqueDropped, XlsxOpaquePart, XlsxOpaqueRel } from '@b32nio/spindle-shared/export/xlsx';
import { hashBytes, type OpaquePart } from '@b32nio/spindle-shared/opaque';
import { admitChartParts, chartBoxOf, chartOver, isChartPartType, type ChartOver } from '@b32nio/spindle-io/chart';
import { sniffImage, svgOverBudgetAt } from '@b32nio/spindle-shared';
import { filterHiddenRowsOf } from '../features/filter';
import { KEPT_ANCHOR_ID, keptAnchorLine, partText, resolveKept, short, type KeptResolved } from '../kept-resolve';
import { MAX_ROOM_OBJECTS, anchorObjects, objectLabel, objectRange, objectSpansHold, recordDrawing, type ObjectsLeftOut, type SheetObject } from '../objects';
import { MAX_KEPT_WARNINGS, ROOM_CAPS, anchorSheetOpaque, type OpaquePartAnchors, type PartsLeftOut, type RoomCaps } from '../opaque';
import { anchorRefs, type RefAnchorEnv, type RefScope } from '../opaque-refs';
import type { SheetImpl } from '../sheet';
import type { WorkbookData } from '../types';
import type { WorkbookImpl } from '../workbook';

// ---------------------------------------------------------------------------
// Opaque content in the XLSX adapter (S15): what the reader kept goes into the workbook (the graph of parts, the bytes by hash, each sheet's elements
// anchored by id), and what the workbook keeps goes back to the writer, with the anchors at the places they are now. What the reader left out is turned
// into loss items here (`xlsx.package.invalidParts`).
// ---------------------------------------------------------------------------

/** The part of `WorkbookData` the kept content fills, from a read file; nothing when the file keeps none. */
export function opaqueOfResult(result: SpreadsheetImportResult): Pick<WorkbookData, 'opaque' | 'opaqueParts'> {
  const kept = result.opaque?.workbook;
  if (kept === undefined || (kept.parts.length === 0 && kept.fragments.length === 0 && kept.rels.length === 0)) return {};
  // (the reader always gives the bytes with the graph)
  return { opaque: kept, opaqueParts: result.opaqueParts as OpaquePart[] };
}

/** The kept parts whose text holds ranges, by content type. */
const PART_SCOPES: Record<string, RefScope> = {
  'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml': 'table',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml': 'pivotTable',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml': 'pivotCache',
  'application/vnd.openxmlformats-officedocument.drawingml.chart+xml': 'chart',
  'application/vnd.ms-office.chartex+xml': 'chart',
};

const relKind = (rel: XlsxOpaqueRel): string => rel.type.slice(rel.type.lastIndexOf('/') + 1);

/**
 * Give each sheet of a workbook just loaded from `result` the elements the file kept for it, anchored to its rows and columns, and the ranges inside their text
 * (and inside the kept tables, pivot tables, pivot caches and charts). `sheetIds[i]` is the id of `result.sheets[i]`. The names a range uses for a sheet are the names the file had.
 */
export function anchorSheets(workbook: WorkbookImpl, sheetIds: readonly string[], result: SpreadsheetImportResult): void {
  const byName = new Map<string, string>();
  result.sheets.forEach((sheet, i) => {
    const key = sheet.name.toLowerCase();
    if (!byName.has(key)) byName.set(key, sheetIds[i]);
  });
  const env: RefAnchorEnv = { sheetByName: (name) => byName.get(name.toLowerCase()), lines: (id) => workbook.sheets.get(id) as SheetImpl | undefined };
  const owner = new Map<string, string>();
  result.sheets.forEach((sheet, i) => {
    if (sheet.opaque === undefined) return;
    const impl = workbook.getSheet(sheetIds[i]) as SheetImpl;
    impl.setOpaque(anchorSheetOpaque(impl, sheet.opaque, { env, sheetId: sheetIds[i] }));
    anchorDrawingObjects(workbook, impl, sheet.opaque, result);
    for (const rel of [...sheet.opaque.fragments.flatMap((f) => f.rels ?? []), ...(sheet.opaque.rels ?? [])]) {
      const kind = relKind(rel);
      if (rel.external !== true && (kind === 'table' || kind === 'pivotTable') && !owner.has(rel.target)) owner.set(rel.target, sheetIds[i]);
    }
  });
  const graph = workbook.opaque;
  if (graph === undefined) return;
  const bytes = new Map((result.opaqueParts ?? []).map((p) => [p.hash, p.bytes] as const));
  const list: OpaquePartAnchors[] = [];
  for (const part of graph.parts) {
    const scope = PART_SCOPES[part.contentType];
    const data = scope === undefined ? undefined : bytes.get(part.hash);
    const text = data === undefined ? undefined : partText(data);
    if (scope === undefined || text === undefined) continue;
    const sheet = owner.get(part.name);
    const anchors = anchorRefs(text, scope, sheet ?? '', env);
    if (anchors.length > 0) list.push({ name: part.name, scope, ...(sheet === undefined ? {} : { sheet }), anchors });
  }
  workbook.setPartAnchors(list);
}

/**
 * The objects of a sheet's drawing, anchored to the rows and columns by id (S16). An object whose anchor corners are not at the places of the drawing's text that the reader said (the
 * text the editor reads is what the reader read, so only a reader that disagrees makes this happen) cannot be written again and is left as an anchor that stays where the file put it.
 */
function anchorDrawingObjects(workbook: WorkbookImpl, impl: SheetImpl, raw: NonNullable<SpreadsheetImportResult['sheets'][number]['opaque']>, result: SpreadsheetImportResult): void {
  const list = raw.objects ?? [];
  const rest = raw.objectsRest ?? 0;
  if (list.length === 0) {
    if (raw.objectsRest !== undefined) impl.setObjects(undefined, rest);
    return;
  }
  const hashes = new Map((workbook.opaque?.parts ?? []).map((p) => [p.name, p.hash] as const));
  const bytes = new Map((result.opaqueParts ?? []).map((p) => [p.hash, p.bytes] as const));
  const texts = new Map<string, string | undefined>();
  const held = list.filter((o) => {
    if (!texts.has(o.drawing)) {
      const data = bytes.get(hashes.get(o.drawing) ?? '');
      texts.set(o.drawing, data === undefined ? undefined : partText(data));
    }
    const source = texts.get(o.drawing);
    return source !== undefined && objectSpansHold(source, o);
  });
  const total = rest + (list.length - held.length);
  impl.setObjects(anchorObjects(impl.objectLines(filterHiddenRowsOf(impl, workbook)), held, hashes), raw.objectsRest === undefined && total === 0 ? undefined : total);
  // (what the reader found is recorded, by the hash of each drawing: the export writes a drawing's corners only over spans that are these, never over ones a peer's value names)
  const modelled = new Map<string, SheetObject[]>();
  for (const o of impl.getObjects()) {
    const list = modelled.get(o.drawing) ?? [];
    list.push(o);
    modelled.set(o.drawing, list);
  }
  // (every object that was read came from a drawing that is kept, so each drawing has its hash)
  const records = [...modelled].map(([name, objects]) => recordDrawing(impl.id, name, hashes.get(name) as string, objects));
  workbook.setDrawingSpans([...(workbook.opaque?.drawingSpans ?? []).filter((r) => r.sheet !== impl.id), ...records]);
}

/** What the workbook keeps, put together as it is now (ranges where the rows and columns are), for the export. */
export interface KeptForExport {
  resolved: KeptResolved;
  workbook: Pick<SpreadsheetExportInput, 'opaque' | 'opaqueParts'>;
  /** The lines for `onWarning`: one for each thing that did not follow, the first 20 one by one and the rest counted. */
  warnings: string[];
}

/** The ids of the lines the export gives for a drawing object the file hides, and for an SVG over the paint budget (the same ids as the import's items; `xlsx.objects.hidden` has no import item of its own: the hidden objects are counted in the items of their kind). */
export const OBJECT_HIDDEN_ID = 'xlsx.objects.hidden';
export const SVG_OVER_BUDGET_ID = 'xlsx.images.svgOverBudget';
export const CHART_OVER_BUDGET_ID = 'xlsx.charts.overBudget';

/** Why a chart is a placeholder for a cost, as the export's line says it (the same reasons as the import's item). */
const chartOverText = (over: ChartOver): string =>
  over.reason === 'paint' ? `over the paint budget at ${over.worstBox === true ? 'the largest bitmap the editor paints, the file giving its box no extent (a box the file does not give: a two-cell anchor)' : 'the extent the file gives it'} (paint weight ${Math.round(over.weight as number)})` : over.reason === 'cap' ? 'over the series, point and pie-slice caps of the editor' : 'beyond the chart parts one workbook reads';

const NO_WEIGHT = -1;

/**
 * The lines for `onWarning` about objects that are kept as the file had them and not drawn as they could be: each object the file hides (`hidden` on its properties: kept, hidden), one line for each, and each SVG part
 * that is over the paint budget at the extent the file gives its object, one line for each part (a picture the file hides is told as hidden only). The first `MAX_KEPT_WARNINGS` of each are given one by one, the rest counted.
 */
export function objectNoteLines(workbook: WorkbookImpl, fileNames?: ReadonlyMap<string, string>): string[] {
  const hidden: string[] = [];
  const over: string[] = [];
  let hiddenCount = 0;
  let overCount = 0;
  const weights = new Map<string, number>();
  const told = new Set<string>();
  // (a chart the editor draws read only from its cached values, over the paint budget at the extent the file gives it: told once for its part, like an SVG)
  const charts = new Map<string, number | undefined>();
  const admitted = admitChartParts([...workbook.opaqueParts.values()].filter((p) => isChartPartType(p.contentType)).map((p) => ({ hash: p.hash, size: p.bytes.byteLength })));
  const overCharts: string[] = [];
  let chartCount = 0;
  const toldCharts = new Set<string>();
  for (const sheet of workbook.sheets.values()) {
    const where = `sheet "${short(fileNames?.get(sheet.id) ?? sheet.name)}"`;
    for (const object of (sheet as SheetImpl).getObjects()) {
      const label = `${objectLabel(object)}${objectRange(object) === '' ? '' : ` at ${objectRange(object)}`}`;
      if (object.hidden === true) {
        hiddenCount++;
        if (hidden.length < MAX_KEPT_WARNINGS) hidden.push(`${OBJECT_HIDDEN_ID}: ${where}, ${label} is hidden in the file (\`hidden\` on its properties): it is kept, hidden, and saved back as the file had it (Excel's behaviour is not verified).`);
        continue;
      }
      if (object.kind === 'chart') {
        const part = object.partRefs[0];
        if (part === undefined || toldCharts.has(part.hash)) continue;
        const held = workbook.opaqueParts.get(part.hash);
        // (a part that is not typed as a chart part is no chart one workbook reads or not: the editor draws a plain placeholder and the import tells it under `xlsx.charts`, so it is not told here)
        const bytes = held !== undefined && isChartPartType(held.contentType) ? held.bytes : undefined;
        const over = bytes === undefined ? undefined : chartOver(part.hash, bytes, chartBoxOf(object.anchor.type, object.size), admitted, charts);
        if (over === undefined) continue;
        toldCharts.add(part.hash);
        chartCount++;
        if (overCharts.length < MAX_KEPT_WARNINGS) overCharts.push(`${CHART_OVER_BUDGET_ID}: ${where}, ${label} (part ${short(part.name)}) is a chart that is ${chartOverText(over)}: it is kept, saved back as the file had it, and shown as a placeholder.`);
        continue;
      }
      const ref = object.kind === 'image' ? object.partRefs[0] : undefined;
      if (ref === undefined || told.has(ref.hash)) continue;
      if (!weights.has(ref.hash)) {
        const bytes = workbook.opaqueParts.get(ref.hash)?.bytes;
        weights.set(ref.hash, (bytes === undefined ? undefined : sniffImage(bytes).weight) ?? NO_WEIGHT);
      }
      const n = weights.get(ref.hash) as number;
      if (n === NO_WEIGHT || !svgOverBudgetAt(n, object.size)) continue;
      told.add(ref.hash);
      overCount++;
      if (over.length < MAX_KEPT_WARNINGS) over.push(`${SVG_OVER_BUDGET_ID}: ${where}, ${label} (part ${short(ref.name)}, paint weight ${Math.round(n)}) is an SVG over the paint budget at the extent the file gives it: it is kept, saved back as the file had it, and shown as a placeholder.`);
    }
  }
  if (hiddenCount > hidden.length) hidden.push(`${OBJECT_HIDDEN_ID}: ${hiddenCount - hidden.length} more objects the file hides are kept, hidden, in the same way.`);
  if (overCount > over.length) over.push(`${SVG_OVER_BUDGET_ID}: ${overCount - over.length} more SVG parts over the paint budget are kept and shown as placeholders, in the same way.`);
  if (chartCount > overCharts.length) overCharts.push(`${CHART_OVER_BUDGET_ID}: ${chartCount - overCharts.length} more charts over a drawing budget are kept and shown as placeholders, in the same way.`);
  return [...hidden, ...over, ...overCharts];
}

/** `fileNames` are the names the sheets have in the file (by sheet id), when they differ from the editor's. */
export async function keptForExport(workbook: WorkbookImpl, fileNames?: ReadonlyMap<string, string>): Promise<KeptForExport> {
  const resolved = resolveKept(workbook, fileNames);
  const warnings = resolved.notes.slice(0, MAX_KEPT_WARNINGS).map(keptAnchorLine);
  if (resolved.notes.length > MAX_KEPT_WARNINGS) warnings.push(`xlsx.package.keptAnchor: ${resolved.notes.length - MAX_KEPT_WARNINGS} more ranges and anchors of kept content did not follow the rows and columns, in the same way.`);
  warnings.push(...objectNoteLines(workbook, fileNames));
  if (workbook.opaque === undefined && workbook.opaqueParts.size === 0) return { resolved, workbook: {}, warnings };
  const graph = workbook.opaque ?? { parts: [], fragments: [], rels: [] };
  const changed = new Map<string, OpaquePart>();
  for (const [name, text] of resolved.partTexts) {
    // (a text is only resolved for a part the graph names)
    const old = graph.parts.find((p) => p.name === name) as XlsxOpaquePart;
    const bytes = new TextEncoder().encode(text);
    changed.set(name, { hash: await hashBytes(bytes), contentType: old.contentType, bytes });
  }
  const parts = graph.parts.map((p) => (changed.has(p.name) ? { ...p, hash: (changed.get(p.name) as OpaquePart).hash } : p));
  // (the bytes the changed parts had are not written unless another part is the same bytes)
  const used = new Set(parts.map((p) => p.hash));
  const kept = [...workbook.opaqueParts.values()].filter((p) => used.has(p.hash));
  for (const part of changed.values()) if (!kept.some((p) => p.hash === part.hash)) kept.push(part);
  const { partAnchors: _anchors, ...rest } = graph;
  return { resolved, workbook: { opaque: { workbook: { ...rest, parts } }, opaqueParts: kept }, warnings };
}

/** The import item for kept content that does not follow the rows and columns of its sheet (what does follow them is not reported: nothing is lost). */
export function keptAnchorItem(count: number, where: string[]): ImportLossItem {
  return {
    id: KEPT_ANCHOR_ID,
    label: 'kept range(s) and anchor(s) that do not follow inserted or deleted rows and columns',
    count,
    where,
    effect:
      'kept: ranges inside kept content that are not one plain range (a name, a formula, a 3-D or structured reference), the anchors of form controls and embedded objects (in a legacy drawing the editor does not read) and the anchors of a drawing that are not objects the editor models (over a limit, not valid, or wrapped in markup compatibility) stay where the file put them when rows or columns are inserted or deleted; every other range of kept content (sparklines, extensions, protected ranges, custom views, tables, pivot tables and caches, chart series) and the pictures, charts, shapes and text boxes of a drawing follow the rows and columns; a save after such an edit tells each one that stayed or went, with this id',
    state: 'kept',
  };
}

/** The import item for the drawing objects a file opened into a shared workbook could not bring to the room: over the room's cap (`xlsx.package.sizeLimit`, counted; the anchors stay in the drawing, kept as written). */
export function roomObjectsItem(left: ObjectsLeftOut, max: number = MAX_ROOM_OBJECTS): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'drawing object(s) not modelled in the shared workbook because they are over what a room carries',
    count: left.count,
    where: left.where,
    effect: `kept: a shared workbook carries at most ${max} drawing objects, whatever the import limits are, so the others are neither drawn nor moved with their cells in the shared workbook: the drawing is kept whole and saved back, and they stay where the file put them`,
    state: 'kept',
  };
}

/** The import item for kept parts a file opened into a shared workbook could not bring to the room: over the room's caps (`xlsx.package.sizeLimit`, counted; they are not in the shared copy). */
export function roomPartsItem(left: PartsLeftOut, caps: RoomCaps = ROOM_CAPS): ImportLossItem {
  return {
    id: 'xlsx.package.sizeLimit',
    label: 'kept part(s) left out of the shared workbook because they are over what a room carries',
    count: left.count,
    where: left.where,
    effect: `lost: not in the shared workbook (a room carries at most ${caps.partBytes} bytes for a part and ${caps.totalBytes} bytes in all, whatever the import limits are; ${left.bytes} bytes were left out), so no collaborator's export has them and what points at them is left out of a save with a line saying so (xlsx.package.invalidParts)`,
    state: 'lost',
  };
}

const REASONS: Record<XlsxOpaqueDropped['reason'], { label: string; effect: string }> = {
  invalid: {
    label: 'kept content left out because it is not valid',
    effect: 'lost: left out of the workbook (a part or element the file has that names something that is not in the package, an unsafe address, markup that is not well-formed, or a part two elements claim); it is not saved back',
  },
  'never-kept': {
    label: 'kept content left out because it needs a macro, ActiveX control or data connection',
    effect: 'lost: left out of the workbook (executable content and data connections are never kept, and what depends on them is not kept without them); it is not saved back',
  },
  orphan: {
    label: 'part(s) that no relationship names',
    effect: 'lost: not kept (a drawing, chart, image, table, pivot table, link, control or custom XML part that nothing in the workbook points at); it is not saved back',
  },
  conflict: {
    label: 'form controls and embedded objects left out because the sheet has notes',
    effect: 'lost: left out of the workbook (the sheet’s notes are written in the same legacy drawing as the controls, and the editor writes that drawing itself); they are not saved back',
  },
};

/** The first few places an item names. */
const MAX_WHERE = 5;

/** One loss item for each reason something kept was left out (`xlsx.package.invalidParts`): how many, and the first few places. */
export function opaqueDroppedItems(dropped: readonly XlsxOpaqueDropped[] | undefined): ImportLossItem[] {
  const items: ImportLossItem[] = [];
  for (const reason of Object.keys(REASONS) as Array<XlsxOpaqueDropped['reason']>) {
    const mine = (dropped ?? []).filter((d) => d.reason === reason);
    if (mine.length === 0) continue;
    const where: string[] = [];
    for (const d of mine) if (where.length < MAX_WHERE) where.push(`${d.what} of ${d.where}`);
    items.push({ id: 'xlsx.package.invalidParts', label: REASONS[reason].label, count: mine.reduce((n, d) => n + (d.count ?? 1), 0), where, effect: REASONS[reason].effect, state: 'lost' });
  }
  return items;
}
