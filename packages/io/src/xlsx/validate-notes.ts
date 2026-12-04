import JSZip from 'jszip';
import { scanXml } from './read/sax';
import { parseXml, NOT_XML, type XmlElement } from './xml';
import { checkFiltersAndLinks } from './validate-filter-links';

// ---------------------------------------------------------------------------
// A structural check of what the writer produces for notes (S9), for the tests (every package a writer test makes goes through it) and
// for the fixture round trips. It is NOT a validation against the ECMA-376 schemas (no schema files are in the repository and none is
// added): it checks, over the whole written package,
//   - the zip: no two entries with one name (read from the central directory, which a zip library would hide);
//   - every part is well-formed (balanced) and holds no character XML cannot hold;
//   - [Content_Types].xml: an Override or a Default for every part, and the comments content type on every comments part, the VML default;
//   - every .rels part: unique ids, and every internal target is a part of the package;
//   - each worksheet: its children in the order of CT_Worksheet (so `legacyDrawing` is before `tableParts` and `extLst`), at most one
//     `legacyDrawing`, whose `r:id` is a vmlDrawing relationship of the sheet;
//   - each comments part: `authors` before `commentList`, every `ref` a cell of the sheet (A1 within XFD1048576) and unique, `authorId` a
//     position in the author list, the text at most 32,767 characters, `shapeId` an unsigned integer;
//   - each VML drawing: `o:idmap` blocks, shape ids `_x0000_s<N>` unique over the package and inside their block, each `ObjectType="Note"`
//     with an integer Row and Column inside the sheet and an Anchor of eight integers, and exactly the cells of the sheet's comments part;
//   - a comments or VML part that no sheet names, or that two sheets name;
//   - the filter, the sort and the links of each worksheet (S10, `validate-filter-links.ts`).
// ---------------------------------------------------------------------------

const MAX_ROW = 1_048_576;
const MAX_COL = 16_384;
const MAX_TEXT = 32_767;
const MAIN = 'main';

/** The children of `worksheet`, in the order the schema (CT_Worksheet) gives them. */
const WORKSHEET_ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios',
  'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations',
  'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches',
  'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls',
  'webPublishItems', 'tableParts', 'extLst',
];

const COMMENTS_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const VML_TYPE = 'application/vnd.openxmlformats-officedocument.vmlDrawing';

/** The entry names of a zip, duplicates included, from its central directory. */
export function zipEntryNames(bytes: Uint8Array): string[] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (end >= 0 && view.getUint32(end, true) !== 0x06054b50) end--;
  if (end < 0) return [];
  const count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  const names: string[] = [];
  const decoder = new TextDecoder();
  for (let i = 0; i < count && view.getUint32(at, true) === 0x02014b50; i++) {
    const nameLength = view.getUint16(at + 28, true);
    const extraLength = view.getUint16(at + 30, true);
    const commentLength = view.getUint16(at + 32, true);
    names.push(decoder.decode(bytes.subarray(at + 46, at + 46 + nameLength)));
    at += 46 + nameLength + extraLength + commentLength;
  }
  return names;
}

/** An attribute's value, `''` when it is not there. */
const attr = (el: XmlElement, name: string): string => el.attrs[name] ?? '';

const dirOf = (part: string): string => part.slice(0, part.lastIndexOf('/') + 1);

/** A relationship target resolved against the folder of the part it belongs to, or `undefined` when it leaves the package. */
function resolve(relsPart: string, target: string): string | undefined {
  const base = dirOf(relsPart).replace(/_rels\/$/, '');
  const segments = target.startsWith('/') ? [] : base.split('/').filter(Boolean);
  for (const segment of target.split('/')) {
    if (segment === '..') {
      if (segments.pop() === undefined) return undefined;
    } else if (segment !== '.' && segment !== '') segments.push(segment);
  }
  return segments.join('/');
}

/** A1 reference to a 0-based cell, or `undefined` when it is not one within the sheet limits. */
function cellOf(ref: string): { row: number; col: number } | undefined {
  const m = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(ref);
  if (m === null) return undefined;
  let col = 0;
  for (const c of m[1]) col = col * 26 + (c.charCodeAt(0) - 64);
  const row = Number(m[2]);
  return col >= 1 && col <= MAX_COL && row <= MAX_ROW ? { row: row - 1, col: col - 1 } : undefined;
}

/** The text of an element and of everything below it that is `t` (comment text) and not phonetic. */
function commentText(el: XmlElement): string {
  let out = '';
  const visit = (e: XmlElement): void => {
    if (e.name === 'rPh') return;
    if (e.name === 't') out += e.text;
    for (const c of e.children) visit(c);
  };
  visit(el);
  return out;
}

interface Relationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

/** Every problem found in the package: an empty list is a package whose notes are as the writer means them to be. */
export async function validateNotesPackage(bytes: Uint8Array): Promise<string[]> {
  const problems: string[] = [];
  const names = zipEntryNames(bytes);
  const seen = new Set<string>();
  for (const name of names) {
    if (seen.has(name)) problems.push(`part ${name} is in the package twice`);
    seen.add(name);
  }
  const zip = await JSZip.loadAsync(bytes);
  const parts = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  const texts = new Map<string, string>();
  for (const part of parts) {
    if (!/\.(xml|rels|vml)$/i.test(part)) continue;
    const text = await zip.files[part].async('string');
    texts.set(part, text);
    if (NOT_XML.test(text)) problems.push(`${part} holds a character XML cannot hold`);
    if (!scanXml(text, { open: () => undefined, close: () => undefined })) problems.push(`${part} is not well-formed`);
  }

  // content types
  const defaults = new Map<string, string>();
  const overrides = new Map<string, string>();
  const types = parseXml(texts.get('[Content_Types].xml') ?? '');
  if (types === null) problems.push('[Content_Types].xml is missing or not XML');
  else {
    for (const c of types.children) {
      if (c.name === 'Default') defaults.set(attr(c, 'Extension').toLowerCase(), attr(c, 'ContentType'));
      else if (c.name === 'Override') {
        const name = attr(c, 'PartName').replace(/^\//, '');
        if (overrides.has(name)) problems.push(`[Content_Types].xml has two Overrides for ${name}`);
        overrides.set(name, attr(c, 'ContentType'));
      }
    }
  }
  for (const part of parts) {
    if (part === '[Content_Types].xml') continue;
    const extension = part.slice(part.lastIndexOf('.') + 1).toLowerCase();
    if (!overrides.has(part) && !defaults.has(extension)) problems.push(`${part} has no content type`);
  }

  // relationships
  const rels = new Map<string, Relationship[]>();
  for (const [part, text] of texts) {
    if (!part.endsWith('.rels')) continue;
    const root = parseXml(text);
    const list: Relationship[] = [];
    const ids = new Set<string>();
    for (const r of root === null ? [] : root.children) {
      if (r.name !== 'Relationship') continue;
      const id = attr(r, 'Id');
      if (id === '' || ids.has(id)) problems.push(`${part}: relationship id "${id}" is empty or used twice`);
      ids.add(id);
      const external = r.attrs.TargetMode === 'External';
      const target = attr(r, 'Target');
      const resolved = external ? target : resolve(part, target);
      if (!external && (resolved === undefined || !seen.has(resolved))) problems.push(`${part}: relationship ${id} points at ${target}, which is not a part of the package`);
      list.push({ id, type: attr(r, 'Type'), target: resolved ?? '', external });
    }
    rels.set(part, list);
  }

  // worksheets, their comments and drawings
  const commentsNamed = new Map<string, number>();
  const vmlNamed = new Map<string, number>();
  const shapeIds = new Set<number>();
  const blocksSeen = new Set<number>();
  for (const [part, text] of texts) {
    if (!/^xl\/worksheets\/[^/]+\.xml$/.test(part)) continue;
    const root = parseXml(text);
    if (root === null || root.name !== 'worksheet') {
      problems.push(`${part} is not a worksheet`);
      continue;
    }
    let last = -1;
    let legacy: XmlElement | undefined;
    for (const child of root.children) {
      const at = WORKSHEET_ORDER.indexOf(child.name);
      if (at < 0) problems.push(`${part}: <${child.name}> is not a child of worksheet`);
      else if (at < last) problems.push(`${part}: <${child.name}> is out of order (after <${WORKSHEET_ORDER[last]}>)`);
      last = Math.max(last, at);
      if (child.name === 'legacyDrawing') {
        if (legacy !== undefined) problems.push(`${part}: more than one <legacyDrawing>`);
        legacy = child;
      }
    }
    const sheetRels = rels.get(part.replace(/([^/]+)$/, '_rels/$1.rels')) ?? [];
    checkFiltersAndLinks(part, root, sheetRels, problems);
    const comments = sheetRels.filter((r) => r.type.endsWith('/comments'));
    const vml = sheetRels.filter((r) => r.type.endsWith('/vmlDrawing'));
    if (comments.length > 1) problems.push(`${part}: more than one comments relationship`);
    if (legacy !== undefined) {
      const id = legacy.rattrs?.id;
      const named = vml.find((r) => r.id === id);
      if (named === undefined) problems.push(`${part}: <legacyDrawing r:id="${id ?? ''}"> is not a vmlDrawing relationship of the sheet`);
    } else if (comments.length > 0) problems.push(`${part}: has comments and no <legacyDrawing>`);
    for (const r of comments) commentsNamed.set(r.target, (commentsNamed.get(r.target) ?? 0) + 1);
    for (const r of vml) vmlNamed.set(r.target, (vmlNamed.get(r.target) ?? 0) + 1);

    const cells = new Set<number>();
    for (const r of comments) {
      if (overrides.get(r.target) !== COMMENTS_TYPE) problems.push(`${r.target} has not the comments content type`);
      checkComments(r.target, texts.get(r.target) ?? '', cells, problems);
    }
    for (const r of vml) {
      if (!overrides.has(r.target) && defaults.get('vml') !== VML_TYPE) problems.push(`${r.target} has not the vmlDrawing content type`);
      checkVml(r.target, texts.get(r.target) ?? '', cells, shapeIds, blocksSeen, problems);
    }
  }
  for (const part of parts) {
    if (/^xl\/comments[^/]*\.xml$/.test(part) && commentsNamed.get(part) !== 1) problems.push(`${part} is named by ${commentsNamed.get(part) ?? 0} sheets (one is right)`);
    if (/^xl\/drawings\/[^/]*\.vml$/.test(part) && vmlNamed.get(part) !== 1) problems.push(`${part} is named by ${vmlNamed.get(part) ?? 0} sheets (one is right)`);
  }
  return problems;
}

/** The comments part: its order, cells, authors and text; the cells it holds are added to `cells` (row * MAX_COL + col). */
function checkComments(part: string, text: string, cells: Set<number>, problems: string[]): void {
  const root = parseXml(text);
  if (root === null || root.name !== 'comments' || root.ns !== MAIN) {
    problems.push(`${part}: the root is not <comments> in the spreadsheetml namespace`);
    return;
  }
  const order = root.children.map((c) => c.name);
  if (order[0] !== 'authors' || order[1] !== 'commentList' || order.length !== 2) problems.push(`${part}: the children are <${order.join('>, <')}> (authors, then commentList)`);
  const authors = root.children.find((c) => c.name === 'authors')?.children.filter((c) => c.name === 'author') ?? [];
  const refs = new Set<string>();
  for (const comment of root.children.find((c) => c.name === 'commentList')?.children ?? []) {
    if (comment.name !== 'comment') {
      problems.push(`${part}: <${comment.name}> in commentList`);
      continue;
    }
    const ref = attr(comment, 'ref');
    const cell = cellOf(ref);
    if (cell === undefined) problems.push(`${part}: ref "${ref}" is not a cell of the sheet`);
    else cells.add(cell.row * MAX_COL + cell.col);
    if (refs.has(ref)) problems.push(`${part}: two comments for ${ref}`);
    refs.add(ref);
    const author = attr(comment, 'authorId');
    if (!/^\d+$/.test(author) || Number(author) >= authors.length) problems.push(`${part}: authorId "${author}" of ${ref} is not in the ${authors.length} authors`);
    if (comment.attrs.shapeId !== undefined && !/^\d+$/.test(comment.attrs.shapeId)) problems.push(`${part}: shapeId "${comment.attrs.shapeId}" of ${ref} is not an unsigned integer`);
    if (comment.children.filter((c) => c.name === 'text').length !== 1) problems.push(`${part}: ${ref} has not exactly one <text>`);
    const length = commentText(comment).length;
    if (length > MAX_TEXT) problems.push(`${part}: the text of ${ref} is ${length} characters (at most ${MAX_TEXT})`);
  }
}

/** The VML drawing of notes: ids and blocks (unique over the package: `shapeIds`, `blocksSeen`), anchors, and the cells against the comments part's. */
function checkVml(part: string, text: string, cells: Set<number>, shapeIds: Set<number>, blocksSeen: Set<number>, problems: string[]): void {
  const idmap = /<o:idmap\b[^>]*\bdata="([^"]*)"/.exec(text)?.[1];
  const blocks = (idmap ?? '').split(',').map(Number);
  if (idmap === undefined || blocks.some((b) => !Number.isInteger(b) || b < 1)) problems.push(`${part}: o:idmap data "${idmap ?? ''}" is not a list of positive integers`);
  for (const block of blocks) {
    if (blocksSeen.has(block)) problems.push(`${part}: id block ${block} is used by another drawing`);
    blocksSeen.add(block);
  }
  const shapeCells = new Set<number>();
  let shapes = 0;
  for (const m of text.matchAll(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
    shapes++;
    const id = /\bid="_x0000_s(\d+)"/.exec(m[1])?.[1];
    if (id === undefined) problems.push(`${part}: a shape has no id of the form _x0000_s<N>`);
    else {
      const n = Number(id);
      if (shapeIds.has(n)) problems.push(`${part}: shape id ${n} is used twice in the package`);
      shapeIds.add(n);
      if (!blocks.includes(Math.floor(n / 1024))) problems.push(`${part}: shape id ${n} is not in an idmap block (${blocks.join(',')})`);
    }
    if (!/<x:ClientData ObjectType="Note">/.test(m[2])) problems.push(`${part}: a shape is not a Note`);
    const row = /<x:Row>(\d+)<\/x:Row>/.exec(m[2])?.[1];
    const col = /<x:Column>(\d+)<\/x:Column>/.exec(m[2])?.[1];
    if (row === undefined || col === undefined || Number(row) >= MAX_ROW || Number(col) >= MAX_COL) problems.push(`${part}: a shape has no Row and Column inside the sheet`);
    else shapeCells.add(Number(row) * MAX_COL + Number(col));
    const anchor = /<x:Anchor>([^<]*)<\/x:Anchor>/.exec(m[2])?.[1];
    if (anchor === undefined || !/^\s*\d+(\s*,\s*\d+){7}\s*$/.test(anchor)) problems.push(`${part}: the anchor "${anchor ?? ''}" is not eight integers`);
  }
  if (shapes !== shapeCells.size) problems.push(`${part}: two shapes on one cell`);
  const same = shapeCells.size === cells.size && [...cells].every((c) => shapeCells.has(c));
  if (!same) problems.push(`${part}: its ${shapeCells.size} cell(s) are not the ${cells.size} of the comments part`);
}
