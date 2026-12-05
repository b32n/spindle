// Ranges inside kept text (S15). A sparkline's data and cell, an x14 conditional format's or validation's range, a protected range, a custom view's selection,
// a table's range, a pivot table's location and source, a chart's series formula... name cells inside their own text. They are anchored the way a merged region
// is: each plain range of such a text is found once, when the file is read, and the ids of the rows and columns at its corners are kept with the place it stands
// at in the text. When the file is written the text is put together again with the ranges where those rows and columns are now (a sheet's name is looked up
// then too, so a renamed sheet is followed); a range that has not moved is written exactly as it was. The text itself is never edited, so the shared document
// holds the same bytes on every peer, an undo or a late joiner needs nothing special, and the answer to "did it follow the rows" comes from the order maps of the
// sheets, which every peer has.
//
// A range that cannot follow (all of its rows or columns were deleted, the sheet it names was deleted, a table or pivot table that would change its size) is written
// where the file had it, and told. A text that is not one plain range (a name, a 3-D or structured reference, a formula) is kept as written and told too.
// Excel's own rules (insert a row inside a range and the range grows; delete a corner row and it shrinks) are the model: the corner is moved at deletion time
// (`shrinkRangeCorners`); a range that is wholly deleted is the one place this differs (Excel removes it; the editor keeps it where the file had it and tells it).

/** The last row and column of a sheet (0-based). */
const MAX_ROW = 1_048_575;
const MAX_COL = 16_383;

/** One plain range of a kept text, anchored. */
export interface OpaqueRefData {
  /** The token as written in the file (still escaped as the text has it): what is written when the range has not moved or cannot follow. */
  text: string;
  /** The id of the sheet the token names with a prefix (`Sheet1!A1`), or the sheet a part's own attribute names (`worksheetSource`): absent when it is the sheet the text is of. */
  sheet?: string;
  /** Whether the token carries the sheet's name as a prefix (written again, with the sheet's name now, when the range changes). */
  pre?: true;
  /** One cell (`A1`), a range (`A1:B2`), whole columns (`A:C`) or whole rows (`1:3`). */
  form: 'cell' | 'range' | 'cols' | 'rows';
  /** The ids of the rows and columns at the corners; absent for the open side of a whole column or row, or for an end at the last row or column. */
  r1?: string;
  c1?: string;
  r2?: string;
  c2?: string;
  /** Where the corners were in the file (0-based). */
  at: [number, number, number, number];
  /** `$` marks, as bits: 1 first row, 2 first column, 4 last row, 8 last column. */
  abs?: number;
}

/** A place in a kept text: the characters from `start` to `end` hold plain ranges, a sheet's name, or something that is not a plain range. */
export interface OpaqueAnchorData {
  start: number;
  end: number;
  /** Plain ranges, written separated by a space. */
  refs?: OpaqueRefData[];
  /** The id of the sheet whose name the characters hold. */
  sheet?: string;
  /** The cell of a sparkline: where the sparkline's element starts and ends, left out whole when the cell's row or column is deleted. */
  unit?: [number, number];
  /** The characters hold a name, a formula, a 3-D or structured reference or a sheet that is not in the file: the text, kept as written and told when rows or columns change. */
  fixed?: string;
}

/** A range that did not follow the rows and columns, or was left out. */
export interface KeptAnchorNote {
  /** The range as written in the file. */
  range: string;
  reason: 'deleted' | 'sheet' | 'notPlain' | 'size' | 'dropped';
}

// ---- tokens ---------------------------------------------------------------------------------------------------------------------------------

const ENTITIES: Record<string, string> = { '&amp;': '&', '&lt;': '<', '&gt;': '>', '&quot;': '"', '&apos;': "'" };
const decode = (text: string): string => text.replace(/&(?:amp|lt|gt|quot|apos);/g, (m) => ENTITIES[m]);
const escapeText = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** The letters of a 0-based column (0 is `A`). */
export function columnLetters(col: number): string {
  let n = col + 1;
  let out = '';
  while (n > 0) {
    const r = (n - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function lettersToColumn(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/;
const COLS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})$/;
const ROWS = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})$/;

interface Parsed {
  /** The sheet name as written (decoded), when the token has one. */
  sheetName?: string;
  form: OpaqueRefData['form'];
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  abs: number;
}

function splitSheet(decoded: string): { sheetName?: string; body: string } | undefined {
  if (decoded.startsWith("'")) {
    let name = '';
    let i = 1;
    for (;;) {
      if (i >= decoded.length) return undefined;
      if (decoded[i] === "'") {
        if (decoded[i + 1] === "'") {
          name += "'";
          i += 2;
          continue;
        }
        break;
      }
      name += decoded[i++];
    }
    if (decoded[i + 1] !== '!' || name === '' || name.includes(':')) return undefined;
    return { sheetName: name, body: decoded.slice(i + 2) };
  }
  const bang = decoded.indexOf('!');
  if (bang < 0) return { body: decoded };
  if (bang === 0 || decoded.indexOf('!', bang + 1) >= 0 || decoded.slice(0, bang).includes(':')) return undefined;
  return { sheetName: decoded.slice(0, bang), body: decoded.slice(bang + 1) };
}

function cellOf(token: string): { row: number; col: number; abs: number } | undefined {
  const m = CELL.exec(token);
  if (m === null) return undefined;
  const row = Number(m[4]) - 1;
  const col = lettersToColumn(m[2]);
  if (row < 0 || row > MAX_ROW || col > MAX_COL) return undefined;
  return { row, col, abs: (m[1] ? 2 : 0) | (m[3] ? 1 : 0) };
}

/** One plain range token (an optional sheet prefix and a cell, a range, whole columns or whole rows), or `undefined` when the text is anything else. */
export function parseRefToken(raw: string): Parsed | undefined {
  const decoded = decode(raw);
  if (decoded.includes('<')) return undefined;
  const split = splitSheet(decoded);
  if (split === undefined) return undefined;
  const { sheetName, body } = split;
  const named = sheetName === undefined ? {} : { sheetName };
  const cols = COLS.exec(body);
  if (cols !== null) {
    const a = lettersToColumn(cols[2]);
    const b = lettersToColumn(cols[4]);
    if (a > MAX_COL || b > MAX_COL) return undefined;
    return { ...named, form: 'cols', r1: 0, r2: MAX_ROW, c1: Math.min(a, b), c2: Math.max(a, b), abs: (cols[1] ? 2 : 0) | (cols[3] ? 8 : 0) };
  }
  const rows = ROWS.exec(body);
  if (rows !== null) {
    const a = Number(rows[2]) - 1;
    const b = Number(rows[4]) - 1;
    if (a < 0 || b < 0 || a > MAX_ROW || b > MAX_ROW) return undefined;
    return { ...named, form: 'rows', c1: 0, c2: MAX_COL, r1: Math.min(a, b), r2: Math.max(a, b), abs: (rows[1] ? 1 : 0) | (rows[3] ? 4 : 0) };
  }
  const colon = body.indexOf(':');
  const first = cellOf(colon < 0 ? body : body.slice(0, colon));
  if (first === undefined) return undefined;
  if (colon < 0) return { ...named, form: 'cell', r1: first.row, c1: first.col, r2: first.row, c2: first.col, abs: first.abs | (first.abs << 2) };
  const second = cellOf(body.slice(colon + 1));
  if (second === undefined) return undefined;
  const ordered = first.row <= second.row && first.col <= second.col;
  return {
    ...named,
    form: 'range',
    r1: Math.min(first.row, second.row),
    c1: Math.min(first.col, second.col),
    r2: Math.max(first.row, second.row),
    c2: Math.max(first.col, second.col),
    // (a range written from its lower right corner to its upper left one is written back without its `$` marks when it changes)
    abs: ordered ? first.abs | (second.abs << 2) : 0,
  };
}

/** Whether a name needs quotes in a reference. */
function needsQuotes(name: string): boolean {
  return !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) || /^[A-Za-z]{1,3}\d+$/.test(name) || /^[Rr]\d*[Cc]?\d*$/.test(name);
}

const quoteName = (name: string): string => (needsQuotes(name) ? `'${name.replace(/'/g, "''")}'` : name);

// ---- scanning a text for the places that hold ranges ------------------------------------------------------------------------------------------

/** What kind of text is scanned, which decides what is looked for. */
export type RefScope = 'sheet' | 'table' | 'pivotTable' | 'pivotCache' | 'chart';

interface Span {
  start: number;
  end: number;
  /** The attribute or element the characters belong to, and for text the element it is in. */
  name: string;
  parent: string;
  /** For `worksheetSource`: the span of the sheet attribute next to a `ref`. */
  sibling?: Span;
  /** The element the attribute is on (the tag's local name). */
  tag: string;
  /** For the cell of a sparkline: where its element starts and ends, so it can be left out whole. */
  unit?: [number, number];
}

const MAX_SPANS = 50_000;
const MAX_DEPTH = 256;
const MAX_ATTRS = 1024;
const ATTR = /\s*([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/y;
const NAME = /[^\s/>]+/y;
const local = (name: string): string => name.slice(name.indexOf(':') + 1);

/** The attributes (by local name) whose value is a range or a list of them, in a text of a sheet. */
const SHEET_ATTRS: ReadonlySet<string> = new Set(['sqref', 'ref', 'activeCell', 'topLeftCell']);
const SHEET_RANGE_TAGS: Record<string, ReadonlySet<string>> = { r: new Set(['cellWatch', 'inputCells']) };

/**
 * The places of `xml` that can hold ranges, front to back: the values of the attributes `sqref`, `ref`, `activeCell` and `topLeftCell` (and `r` of a watched cell or
 * an input cell), the text of `sqref` and `f` elements (`xm:sqref`, `xm:f`, `c:f`), and the `sheet` attribute next to a `ref` that names a sheet. A text it cannot follow
 * (a tag cut short, more than 1,024 attributes on a tag, nesting deeper than 256) gives `undefined`.
 */
export function scanRefSpans(xml: string, scope: RefScope): Span[] | undefined {
  const out: Span[] = [];
  const stack: Array<{ tag: string; start: number; units?: Span[] }> = [];
  const n = xml.length;
  let i = 0;
  while (i < n) {
    const lt = xml.indexOf('<', i);
    if (lt < 0) break;
    i = lt + 1;
    const c = xml.charCodeAt(i);
    if (c === 63 /* ? */) {
      const end = xml.indexOf('?>', i);
      if (end < 0) return undefined;
      i = end + 2;
    } else if (c === 33 /* ! */) {
      const closer = xml.startsWith('!--', i) ? '-->' : xml.startsWith('![CDATA[', i) ? ']]>' : '>';
      const end = xml.indexOf(closer, i + 1);
      if (end < 0) return undefined;
      i = end + closer.length;
    } else if (c === 47 /* / */) {
      const end = xml.indexOf('>', i);
      if (end < 0) return undefined;
      const frame = stack.pop();
      if (frame?.units !== undefined) for (const span of frame.units) span.unit = [frame.start, end + 1];
      i = end + 1;
    } else {
      NAME.lastIndex = i;
      const m = NAME.exec(xml);
      if (m === null) return undefined;
      const tag = local(m[0]);
      i += m[0].length;
      const attrs: Array<{ name: string; start: number; end: number; value: string }> = [];
      for (;;) {
        ATTR.lastIndex = i;
        const a = ATTR.exec(xml);
        if (a === null) break;
        if (attrs.length >= MAX_ATTRS) return undefined;
        const value = a[2] ?? a[3];
        const end = i + a[0].length - 1;
        attrs.push({ name: local(a[1]), start: end - value.length, end, value });
        i += a[0].length;
      }
      const close = xml.indexOf('>', i);
      if (close < 0) return undefined;
      const selfClosing = xml.charCodeAt(close - 1) === 47;
      const parent = stack.length > 0 ? stack[stack.length - 1].tag : '';
      const wantsAttr = (name: string): boolean => {
        if (SHEET_ATTRS.has(name)) return scope === 'sheet' || (name === 'ref' && (scope === 'table' || scope === 'pivotTable' || scope === 'pivotCache'));
        if (scope === 'sheet' && SHEET_RANGE_TAGS[name]?.has(tag)) return true;
        return false;
      };
      let sheetAttr: Span | undefined;
      for (const a of attrs) {
        if (a.name === 'sheet' && ((scope === 'sheet' && tag === 'dataRef') || (scope === 'pivotCache' && tag === 'worksheetSource'))) sheetAttr = { start: a.start, end: a.end, name: 'sheet', parent, tag };
      }
      if (sheetAttr) out.push(sheetAttr);
      for (const a of attrs) {
        if (!wantsAttr(a.name) || (scope === 'table' && tag !== 'table' && tag !== 'autoFilter' && tag !== 'sortState' && tag !== 'sortCondition')) continue;
        if (scope === 'pivotTable' && tag !== 'location') continue;
        if (scope === 'pivotCache' && tag !== 'worksheetSource') continue;
        out.push({ start: a.start, end: a.end, name: a.name, parent, tag, ...(sheetAttr ? { sibling: sheetAttr } : {}) });
      }
      if (!selfClosing) {
        const textual = (tag === 'sqref' && scope === 'sheet') || (tag === 'f' && (scope === 'sheet' || scope === 'chart'));
        if (textual) {
          const end = xml.indexOf('<', close + 1);
          if (end >= 0 && end > close + 1) {
            const span: Span = { start: close + 1, end, name: tag, parent, tag };
            out.push(span);
            // (the cell of a sparkline: the sparkline goes when its cell does)
            if (tag === 'sqref' && parent === 'sparkline') stack[stack.length - 1].units?.push(span);
          }
        }
        if (stack.length >= MAX_DEPTH) return undefined;
        stack.push({ tag, start: lt, ...(tag === 'sparkline' ? { units: [] } : {}) });
      }
      if (out.length > MAX_SPANS) return undefined;
      i = close + 1;
    }
  }
  // (the sheet attribute of a source can come after its ref: the places are in the order of the text)
  return out.sort((a, b) => a.start - b.start);
}

// ---- anchoring ------------------------------------------------------------------------------------------------------------------------------

/** What anchoring needs: the sheet a name stands for (the names the file used), and the row and column ids of a sheet (made when the line has none yet). */
export interface RefAnchorEnv {
  sheetByName(name: string): string | undefined;
  lines(sheetId: string): { ensureRowId(row: number): string; ensureColId(col: number): string } | undefined;
}

const MAX_TOKEN = 1024;

/** A token that is a constant or empty is no range and says nothing (the `0` of a `cfvo`, a quoted text, nothing). */
const isConstant = (decoded: string): boolean => decoded.trim() === '' || /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(decoded.trim()) || /^"[^"]*"$/.test(decoded.trim());

function anchorRef(raw: string, own: string, env: RefAnchorEnv, siblingSheet?: string): OpaqueRefData | undefined {
  if (raw.length > MAX_TOKEN) return undefined;
  const parsed = parseRefToken(raw);
  if (parsed === undefined) return undefined;
  let sheet: string | undefined;
  if (parsed.sheetName !== undefined) {
    sheet = env.sheetByName(parsed.sheetName);
    if (sheet === undefined) return undefined;
  } else if (siblingSheet !== undefined) sheet = siblingSheet;
  const lines = env.lines(sheet ?? own);
  if (lines === undefined) return undefined;
  const open = (v: number, max: number, form: OpaqueRefData['form'], axis: 'row' | 'col'): boolean => (axis === 'row' ? form === 'cols' : form === 'rows') || v === max;
  const ref: OpaqueRefData = {
    text: raw,
    form: parsed.form,
    at: [parsed.r1, parsed.c1, parsed.r2, parsed.c2],
    ...(sheet !== undefined && sheet !== own ? { sheet } : {}),
    ...(parsed.sheetName !== undefined ? { pre: true as const } : {}),
    ...(parsed.abs !== 0 ? { abs: parsed.abs } : {}),
  };
  if (!(parsed.form === 'cols')) ref.r1 = lines.ensureRowId(parsed.r1);
  if (!(parsed.form === 'rows')) ref.c1 = lines.ensureColId(parsed.c1);
  if (!open(parsed.r2, MAX_ROW, parsed.form, 'row')) ref.r2 = lines.ensureRowId(parsed.r2);
  if (!open(parsed.c2, MAX_COL, parsed.form, 'col')) ref.c2 = lines.ensureColId(parsed.c2);
  return ref;
}

/** The characters of a list of ranges separated by white space, with where each starts. */
function tokens(raw: string): string[] {
  return raw.split(/\s+/).filter((t) => t !== '');
}

/**
 * The anchors of one kept text. `own` is the sheet the text is of (the one a range without a sheet name is on): a sheet's element, or the sheet that holds a table or a
 * pivot table. Spans whose text is not one plain range (or a list of them) are kept as `fixed` when they could be one (a formula, a name, a 3-D reference) and left
 * alone when they are a constant. At most `max` anchors are made; the rest are left as written and not told (a text with more has no use for them).
 */
export function anchorRefs(xml: string, scope: RefScope, own: string, env: RefAnchorEnv, max = 20_000): OpaqueAnchorData[] {
  const spans = scanRefSpans(xml, scope);
  if (spans === undefined) return [];
  const out: OpaqueAnchorData[] = [];
  for (const span of spans) {
    if (out.length >= max) break;
    const raw = xml.slice(span.start, span.end);
    if (span.name === 'sheet') {
      const sheet = env.sheetByName(decode(raw));
      out.push(sheet === undefined ? { start: span.start, end: span.end, fixed: raw.slice(0, MAX_TOKEN) } : { start: span.start, end: span.end, sheet });
      continue;
    }
    const decoded = decode(raw);
    if (span.name === 'f' && isConstant(decoded)) continue;
    const siblingSheet = span.sibling === undefined ? undefined : env.sheetByName(decode(xml.slice(span.sibling.start, span.sibling.end)));
    if (span.sibling !== undefined && siblingSheet === undefined) {
      out.push({ start: span.start, end: span.end, fixed: raw.slice(0, MAX_TOKEN) });
      continue;
    }
    // an `f` is one reference (a list would be a union, which is a formula); an `sqref` and the others are lists
    const list = span.name === 'f' ? [raw.trim()] : tokens(raw);
    const refs: OpaqueRefData[] = [];
    let plain = list.length > 0;
    for (const token of list) {
      const ref = anchorRef(token, own, env, siblingSheet);
      if (ref === undefined) {
        plain = false;
        break;
      }
      refs.push(ref);
    }
    if (plain && (span.name !== 'f' || raw.trim() === raw)) out.push({ start: span.start, end: span.end, refs, ...(span.unit ? { unit: span.unit } : {}) });
    else out.push({ start: span.start, end: span.end, fixed: raw.slice(0, MAX_TOKEN) });
  }
  return out;
}

// ---- resolving --------------------------------------------------------------------------------------------------------------------------------

/** What resolving needs: the names the file will have, and where a sheet's rows and columns are now. */
export interface RefResolveEnv {
  /** The name a sheet has in the file, or `undefined` when the sheet is gone. */
  fileName(sheetId: string): string | undefined;
  rowIndex(sheetId: string, id: string): number | undefined;
  colIndex(sheetId: string, id: string): number | undefined;
}

interface Placed {
  /** Where the corners are now (0-based), open sides at the edge. */
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** Where a range is now, or why it is not anywhere. */
function place(ref: OpaqueRefData, sheetId: string, env: RefResolveEnv): Placed | 'deleted' {
  const row = (id: string | undefined, fallback: number): number | undefined => (id === undefined ? fallback : env.rowIndex(sheetId, id));
  const col = (id: string | undefined, fallback: number): number | undefined => (id === undefined ? fallback : env.colIndex(sheetId, id));
  const r1 = row(ref.r1, 0);
  const c1 = col(ref.c1, 0);
  const r2 = row(ref.r2, MAX_ROW);
  const c2 = col(ref.c2, MAX_COL);
  if (r1 === undefined || c1 === undefined || r2 === undefined || c2 === undefined) return 'deleted';
  // (corners that crossed each other: the rows between them were deleted and others moved in; it is no range of the file's any more)
  if (r2 < r1 || c2 < c1) return 'deleted';
  return { r1, c1, r2, c2 };
}

function render(ref: OpaqueRefData, p: Placed, name: string | undefined): string {
  const abs = ref.abs ?? 0;
  const d = (bit: number): string => (abs & bit ? '$' : '');
  let body: string;
  if (ref.form === 'cols') body = `${d(2)}${columnLetters(p.c1)}:${d(8)}${columnLetters(p.c2)}`;
  else if (ref.form === 'rows') body = `${d(1)}${p.r1 + 1}:${d(4)}${p.r2 + 1}`;
  else if (ref.form === 'cell') body = `${d(2)}${columnLetters(p.c1)}${d(1)}${p.r1 + 1}`;
  else body = `${d(2)}${columnLetters(p.c1)}${d(1)}${p.r1 + 1}:${d(8)}${columnLetters(p.c2)}${d(4)}${p.r2 + 1}`;
  return escapeText(`${name === undefined ? '' : `${quoteName(name)}!`}${body}`);
}

/** Whether a range is where the file had it, by the numbers. */
const same = (ref: OpaqueRefData, p: Placed): boolean => ref.at[0] === p.r1 && ref.at[1] === p.c1 && ref.at[2] === p.r2 && ref.at[3] === p.c2;

/** The name of a prefixed token as the file had it, decoded. */
function nameOf(raw: string): string | undefined {
  return splitSheet(decode(raw))?.sheetName;
}

export interface ResolveOptions {
  /** A table or pivot table: a range whose size changed is not followed (Excel repairs a table whose columns do not fit its range), and nothing of the text moves with it. */
  keepSize?: boolean;
}

/**
 * `xml` with each anchored place written as it is now. Returns the text and a note for each range that did not follow. A text none of whose ranges moved is returned as it was.
 */
export function resolveRefs(xml: string, anchors: readonly OpaqueAnchorData[], own: string, env: RefResolveEnv, options: ResolveOptions = {}): { text: string; notes: KeptAnchorNote[] } {
  const notes: KeptAnchorNote[] = [];
  const pieces: Array<{ start: number; end: number; text: string }> = [];
  let sizeBroken = false;
  let dropped = false;
  let last = 0;
  // where each anchor's notes start, so the notes of what a dropped sparkline held (its data) go with it
  const marks: Array<{ start: number; notes: number }> = [];
  for (const a of anchors) {
    if (!(Number.isInteger(a.start) && Number.isInteger(a.end)) || a.start < last || a.end < a.start || a.end > xml.length) continue;
    last = a.end;
    marks.push({ start: a.start, notes: notes.length });
    const raw = xml.slice(a.start, a.end);
    if (a.fixed !== undefined) {
      notes.push({ range: decode(a.fixed), reason: 'notPlain' });
      continue;
    }
    if (a.sheet !== undefined) {
      const name = env.fileName(a.sheet);
      if (name === undefined) notes.push({ range: decode(raw), reason: 'sheet' });
      else if (name !== decode(raw)) pieces.push({ start: a.start, end: a.end, text: escapeText(name) });
      continue;
    }
    const parts: string[] = [];
    let changed = false;
    // the cell of a sparkline whose row or column was deleted: the sparkline goes (as in Excel, where a sparkline lives in its cell)
    const list = a.refs ?? [];
    if (a.unit !== undefined && a.unit[1] <= xml.length && a.unit[0] <= a.start && a.unit[1] >= a.end && list.length > 0 && list.every((ref) => wiped(ref, ref.sheet ?? own, env))) {
      while (pieces.length > 0 && pieces[pieces.length - 1].start >= a.unit[0]) pieces.pop();
      // (this anchor's own mark is at or after the start of the sparkline, so there is always one)
      notes.length = (marks.find((m) => m.start >= (a.unit as [number, number])[0]) as { notes: number }).notes;
      pieces.push({ start: a.unit[0], end: a.unit[1], text: '' });
      for (const ref of list) notes.push({ range: decode(ref.text), reason: 'dropped' });
      last = a.unit[1];
      dropped = true;
      continue;
    }
    for (const ref of list) {
      const sheetId = ref.sheet ?? own;
      const name = env.fileName(sheetId);
      if (name === undefined) {
        notes.push({ range: decode(ref.text), reason: 'sheet' });
        parts.push(ref.text);
        continue;
      }
      const placed = place(ref, sheetId, env);
      if (placed === 'deleted') {
        notes.push({ range: decode(ref.text), reason: 'deleted' });
        parts.push(ref.text);
        continue;
      }
      if (options.keepSize === true && (placed.r2 - placed.r1 !== ref.at[2] - ref.at[0] || placed.c2 - placed.c1 !== ref.at[3] - ref.at[1])) {
        notes.push({ range: decode(ref.text), reason: 'size' });
        sizeBroken = true;
        parts.push(ref.text);
        continue;
      }
      const renamed = ref.pre === true && name !== nameOf(ref.text);
      if (same(ref, placed) && !renamed) {
        parts.push(ref.text);
        continue;
      }
      changed = true;
      parts.push(render(ref, placed, ref.pre === true ? name : undefined));
    }
    if (changed) pieces.push({ start: a.start, end: a.end, text: parts.join(' ') });
  }
  // a table or a pivot table whose range changed size is written as the file had it, wholly: its other ranges would no longer fit it
  if (sizeBroken) return { text: xml, notes };
  if (pieces.length === 0) return { text: xml, notes };
  let text = '';
  let from = 0;
  for (const piece of pieces) {
    text += xml.slice(from, piece.start) + piece.text;
    from = piece.end;
  }
  text += xml.slice(from);
  return { text: dropped ? withoutEmptySparklines(text) : text, notes };
}

/** Whether the row (or the column) a one-row (or one-column) range was in has been deleted: all of the range is gone, so there is nothing for it to shrink to. */
function wiped(ref: OpaqueRefData, sheetId: string, env: RefResolveEnv): boolean {
  if (env.fileName(sheetId) === undefined) return false;
  return (ref.r1 !== undefined && ref.at[0] === ref.at[2] && env.rowIndex(sheetId, ref.r1) === undefined) || (ref.c1 !== undefined && ref.at[1] === ref.at[3] && env.colIndex(sheetId, ref.c1) === undefined);
}

const P = '(?:[A-Za-z_][\\w.-]*:)?';
const EMPTY = [
  new RegExp(`<(${P})sparklines>\\s*</\\1sparklines>`, 'g'),
  new RegExp(`<(${P})sparklineGroup\\b[^>]*>(?:(?!<${P}sparkline[\\s>/])[\\s\\S])*?</\\1sparklineGroup>`, 'g'),
  new RegExp(`<(${P})sparklineGroups>\\s*</\\1sparklineGroups>`, 'g'),
  /<ext\b[^>]*>\s*<\/ext>/g,
  /<extLst\b[^>]*>\s*<\/extLst>/g,
];

/** `xml` without the sparkline lists, groups and extensions that have nothing left in them (a group with no sparkline is not valid). */
function withoutEmptySparklines(xml: string): string {
  let out = xml;
  for (const pattern of EMPTY) out = out.replace(pattern, '');
  return out;
}

// ---- moving the ids of rows (a sort) ---------------------------------------------------------------------------------------------------------

/**
 * `anchors` with the row ids of the corners of the ranges on sheet `target` replaced by `rows` (a sort moves the ids of the rows it sorts, and a range is a place, not
 * the rows that happen to be there: the id now at the place a corner was is the corner). `own` is the sheet the text is of. The same array when nothing changed.
 */
export function moveRowIds(anchors: readonly OpaqueAnchorData[], own: string, target: string, rows: ReadonlyMap<string, string>): readonly OpaqueAnchorData[] {
  let changed = false;
  const next = anchors.map((a) => {
    if (a.refs === undefined) return a;
    let any = false;
    const refs = a.refs.map((ref) => {
      if ((ref.sheet ?? own) !== target) return ref;
      const r1 = ref.r1 === undefined ? undefined : rows.get(ref.r1);
      const r2 = ref.r2 === undefined ? undefined : rows.get(ref.r2);
      if (r1 === undefined && r2 === undefined) return ref;
      any = true;
      return { ...ref, ...(r1 === undefined ? {} : { r1 }), ...(r2 === undefined ? {} : { r2 }) };
    });
    if (!any) return a;
    changed = true;
    return { ...a, refs };
  });
  return changed ? next : anchors;
}

// ---- deleting rows or columns (the corners of a range) ----------------------------------------------------------------------------------------

/** What a delete of rows or columns of sheet `target` leaves at its edges: the ids that go, the id that moves into the place of the first deleted line, and the one just before it. */
export interface DeletedLines {
  axis: 'row' | 'col';
  target: string;
  gone: ReadonlySet<string>;
  /** The id of the line after the deleted ones (it takes the place of the first deleted), when there is one. */
  after?: string;
  /** The id of the line before the deleted ones, when there is one. */
  before?: string;
}

/**
 * `anchors` with the corners of the ranges on `target` that a delete removes moved onto the lines that stay: a deleted top (or left) corner becomes the line now at its place
 * (the next one that stays inside the range), a deleted bottom (or right) corner the one before the deleted lines (the last one that stays inside): the range shrinks, as a range
 * of the sheet does. A range with both corners deleted (or a corner with no line left to move onto) is left as it is (nothing of it stays: the export keeps it where the file had it and tells it as `deleted`). `own` is the
 * sheet the text is of. The same array when nothing changed.
 */
export function shrinkRangeCorners(anchors: readonly OpaqueAnchorData[], own: string, lines: DeletedLines): readonly OpaqueAnchorData[] {
  const rows = lines.axis === 'row';
  let changed = false;
  const next = anchors.map((a) => {
    if (a.refs === undefined) return a;
    let any = false;
    const refs = a.refs.map((ref) => {
      if ((ref.sheet ?? own) !== lines.target) return ref;
      const first = rows ? ref.r1 : ref.c1;
      const last = rows ? ref.r2 : ref.c2;
      const goneFirst = first !== undefined && lines.gone.has(first);
      const goneLast = last !== undefined && lines.gone.has(last);
      // (both corners gone: nothing of the range stays; a corner with no line to move onto stays, and is told when it is the whole range that is gone)
      if ((goneFirst && (goneLast || lines.after === undefined)) || (goneLast && lines.before === undefined)) return ref;
      if (!goneFirst && !goneLast) return ref;
      any = true;
      if (goneFirst) return rows ? { ...ref, r1: lines.after } : { ...ref, c1: lines.after };
      return rows ? { ...ref, r2: lines.before } : { ...ref, c2: lines.before };
    });
    if (!any) return a;
    changed = true;
    return { ...a, refs };
  });
  return changed ? next : anchors;
}

// ---- sanitising (a peer, a saved document) -----------------------------------------------------------------------------------------------------

const MAX_ANCHORS = 20_000;
const MAX_REFS = 4096;
const MAX_ID = 64;
const isId = (v: unknown): v is string => typeof v === 'string' && v.length > 0 && v.length <= MAX_ID && v !== '__proto__' && v !== 'constructor' && v !== 'prototype';
const isObject = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);
const position = (v: unknown, max: number): v is number => typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= max;

function sanitizeRef(value: unknown): OpaqueRefData | undefined {
  if (!isObject(value)) return undefined;
  const { text, form, at, sheet, pre, abs, r1, c1, r2, c2 } = value;
  if (typeof text !== 'string' || text.length === 0 || text.length > MAX_TOKEN) return undefined;
  if (form !== 'cell' && form !== 'range' && form !== 'cols' && form !== 'rows') return undefined;
  if (!Array.isArray(at) || at.length !== 4 || !position(at[0], MAX_ROW) || !position(at[1], MAX_COL) || !position(at[2], MAX_ROW) || !position(at[3], MAX_COL)) return undefined;
  const out: OpaqueRefData = { text: `\0${text}`.slice(1), form, at: [at[0], at[1], at[2], at[3]] };
  if (isId(sheet)) out.sheet = `\0${sheet}`.slice(1);
  if (pre === true) out.pre = true;
  if (typeof abs === 'number' && Number.isInteger(abs) && abs > 0 && abs < 16) out.abs = abs;
  if (isId(r1)) out.r1 = `\0${r1}`.slice(1);
  if (isId(c1)) out.c1 = `\0${c1}`.slice(1);
  if (isId(r2)) out.r2 = `\0${r2}`.slice(1);
  if (isId(c2)) out.c2 = `\0${c2}`.slice(1);
  return out;
}

/** The anchors of a kept text, rebuilt from anything (a peer's value, a saved document): only well-formed ones, in order, in bounds. `undefined` when none is left. */
export function sanitizeAnchors(value: unknown): OpaqueAnchorData[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: OpaqueAnchorData[] = [];
  for (const item of value.slice(0, MAX_ANCHORS)) {
    if (!isObject(item) || !Number.isInteger(item.start) || !Number.isInteger(item.end)) continue;
    const start = item.start as number;
    const end = item.end as number;
    if (start < 0 || end < start || end > 8 * 1024 * 1024) continue;
    const unit = Array.isArray(item.unit) && item.unit.length === 2 && Number.isInteger(item.unit[0]) && Number.isInteger(item.unit[1]) && item.unit[0] >= 0 && item.unit[0] <= start && item.unit[1] >= end && item.unit[1] <= 8 * 1024 * 1024 ? ([item.unit[0], item.unit[1]] as [number, number]) : undefined;
    if (typeof item.fixed === 'string' && item.fixed.length <= MAX_TOKEN) out.push({ start, end, fixed: `\0${item.fixed}`.slice(1) });
    else if (isId(item.sheet)) out.push({ start, end, sheet: `\0${item.sheet}`.slice(1) });
    else if (Array.isArray(item.refs)) {
      const refs = item.refs.slice(0, MAX_REFS).flatMap((r) => sanitizeRef(r) ?? []);
      if (refs.length > 0) out.push({ start, end, refs, ...(unit ? { unit } : {}) });
    }
  }
  return out.length > 0 ? out : undefined;
}
