import type { XlsxObjectCorner, XlsxObjectKind, XlsxObjectSpan, XlsxOpaqueObject } from '@b32nio/spindle-shared/export/xlsx';
import { flat, truncate } from '../read/capped';
import { decodePart } from '../read/package';
import { namespaceOf, scanXml, type SaxAttrs, type SaxScope } from '../read/sax';
import { NS_MC, NS_XDR, NS_XDR_STRICT } from '../xml';

// ---------------------------------------------------------------------------
// The objects of a kept drawing (S16): the anchors of `xdr:wsDr` read once, forward, from the part's text. The drawing stays as it came (a kept part, byte for byte);
// what is read here is where each object is (cells and offsets, in EMU), what it is (picture, chart, shape, text box, control, other), its name and alternative
// text, the parts it shows, and the places in the text its anchor corners are written at, so the export can write them again where the object's cells are now.
//
// Bounded by the part's size (one forward pass, a handful of fields per anchor, text cut), and by `room`: the objects the caller still has room for. An anchor that
// is not read (over `room`, a corner or a size that is not valid) is counted in `rest`: it stays where the file put it. An anchor is an element of the spreadsheet drawing namespace (the prefix is the file's choice), directly in
// the drawing or in the `Choice` of a markup compatibility block (the `Fallback` of a block with no `Choice` anchor is read instead; one that repeats a `Choice` is not).
// ---------------------------------------------------------------------------

/** Most characters of a name and of an alternative text that are kept. */
export const MAX_OBJECT_NAME = 255;
export const MAX_OBJECT_ALT = 2000;

/** The last column and row (0-based), and the largest offset or extent (EMU: well past any sheet, a file that has more is not valid). */
const MAX_COL = 16_383;
const MAX_ROW = 1_048_575;
const MAX_EMU = 2_147_483_647;

const ANCHORS: ReadonlySet<string> = new Set(['oneCellAnchor', 'twoCellAnchor', 'absoluteAnchor']);
const CORNER_CHILDREN: ReadonlySet<string> = new Set(['col', 'colOff', 'row', 'rowOff']);
const META: ReadonlySet<string> = new Set(['from', 'to', 'pos', 'ext', 'clientData']);

/** A whole number of 1 to 10 digits, as a number, or `undefined`. */
function whole(text: string | undefined): number | undefined {
  return text !== undefined && /^[0-9]{1,10}$/.test(text) ? Number(text) : undefined;
}

/** A whole number of 1 to 10 digits that may be negative (`ST_Coordinate` is signed: a picture can start before the edge of its cell), or `undefined`. */
function signed(text: string | undefined): number | undefined {
  return text !== undefined && /^-?[0-9]{1,10}$/.test(text) ? Number(text) : undefined;
}

const SIGNED_CHILDREN: ReadonlySet<string> = new Set(['colOff', 'rowOff']);

/** A drawing's drawing elements, read in one pass; what an anchor collects while it is open. */
interface Open {
  anchor: XlsxOpaqueObject['anchor'];
  editAs?: XlsxOpaqueObject['editAs'];
  from?: { corner: Partial<Record<string, number>>; span: XlsxObjectSpan };
  to?: { corner: Partial<Record<string, number>>; span: XlsxObjectSpan };
  pos?: { x: number | undefined; y: number | undefined };
  /** Where the anchor element starts (its end is put in when it closes), as the corners' spans are. */
  span: XlsxObjectSpan;
  /** How deep the anchor element is (2 in the drawing, 4 in the branch of a markup compatibility block). */
  level: number;
  ext?: { cx: number | undefined; cy: number | undefined };
  /** The first drawing element of the anchor (`pic`, `sp`, `graphicFrame`...), and for markup compatibility the first one inside it. */
  content?: string;
  chart?: string;
  control: boolean;
  textBox: boolean;
  name?: string;
  alt?: string;
  title?: string;
  hidden?: boolean;
  embed?: string;
  crop?: { l: number; t: number; r: number; b: number };
  size?: { cx: number; cy: number };
  named: boolean;
  /** The content was inside markup compatibility and `content` is already the element of its `Choice`. */
  unwrapped?: true;
  /** The anchor holds another anchor element or a second `from` or `to`: what a corner span would write over is not one element of this anchor, so it is not modelled. */
  unsafe?: true;
}

const EDIT_AS: ReadonlySet<string> = new Set(['twoCell', 'oneCell', 'absolute']);

/** The corner of an anchor from what its four children said, or `undefined` when one is missing or not valid. */
function cornerOf(parts: Partial<Record<string, number>>): XlsxObjectCorner | undefined {
  const { col, colOff, row, rowOff } = parts;
  if (col === undefined || colOff === undefined || row === undefined || rowOff === undefined) return undefined;
  return col <= MAX_COL && row <= MAX_ROW && Math.abs(colOff) <= MAX_EMU && Math.abs(rowOff) <= MAX_EMU ? { col, colOff, row, rowOff } : undefined;
}

/** A crop edge in thousandths of a percent as a fraction of the image (0 to 1), or 0 when missing or not a number; out of range is cut into it. */
function edge(value: string | undefined): number {
  if (value === undefined || !/^-?[0-9]{1,9}$/.test(value)) return 0;
  return Math.min(1, Math.max(0, Number(value) / 100_000));
}

function kindOf(o: Open): XlsxObjectKind {
  if (o.control) return 'control';
  switch (o.content) {
    case 'pic':
      return 'image';
    case 'graphicFrame':
      return o.chart !== undefined ? 'chart' : 'other';
    case 'sp':
      return o.textBox ? 'textbox' : 'shape';
    case 'grpSp':
    case 'cxnSp':
      return 'shape';
    default:
      return 'other';
  }
}

export interface DrawingRead {
  objects: XlsxOpaqueObject[];
  /** Anchors that are not in `objects`. */
  rest: number;
  /** How many of those were left out only because `room` was used up (the rest are not valid or not readable). */
  overRoom: number;
}

/**
 * The objects of the drawing whose text is `text` (the part decoded as UTF-8, offsets are into this string), at most `room` of them. `rels` maps a relationship id of the
 * drawing to the name of the part it targets (internal ones only).
 */
export function readDrawing(text: string, drawing: string, rels: ReadonlyMap<string, string>, room: number): DrawingRead {
  const objects: XlsxOpaqueObject[] = [];
  let rest = 0;
  let overRoom = 0;
  let depth = 0;
  // the local names of the open elements below the anchor (index 0 is the anchor's first child), to know a child from a grandchild
  const below: string[] = [];
  let open: Open | undefined;
  // markup compatibility at the top: the branch (`Choice`, `Fallback`) the scan is in, so an anchor of a `Choice` is counted once
  let wrapped = false;
  let branch = '';
  // how many anchors the `Choice` branches of the block in progress held (a `Fallback` is read only when there were none)
  let chosen = 0;
  let corner: { which: 'from' | 'to'; child: string; text: string } | undefined;

  const finish = (end: number): void => {
    const o = open as Open;
    open = undefined;
    const from = o.from === undefined ? undefined : cornerOf(o.from.corner);
    const to = o.to === undefined ? undefined : cornerOf(o.to.corner);
    const size = o.ext !== undefined ? (o.ext.cx !== undefined && o.ext.cy !== undefined && o.ext.cx <= MAX_EMU && o.ext.cy <= MAX_EMU ? { cx: o.ext.cx, cy: o.ext.cy } : null) : (o.size ?? undefined);
    const pos = o.pos !== undefined ? (o.pos.x !== undefined && o.pos.y !== undefined && Math.abs(o.pos.x) <= MAX_EMU && Math.abs(o.pos.y) <= MAX_EMU ? { x: o.pos.x, y: o.pos.y } : null) : undefined;
    // each kind of anchor needs what the format gives it: a one-cell anchor its corner and extent, a two-cell its two corners (the first not after the second), an absolute one its position and extent
    const valid =
      o.unsafe === undefined &&
      size !== null &&
      pos !== null &&
      (o.anchor === 'oneCell'
        ? from !== undefined && o.from !== undefined && size !== undefined
        : o.anchor === 'twoCell'
          ? from !== undefined && to !== undefined && from.row <= to.row && from.col <= to.col
          : pos !== undefined && size !== undefined);
    if (!valid) {
      rest++;
      return;
    }
    if (objects.length >= room) {
      rest++;
      overRoom++;
      return;
    }
    const object: XlsxOpaqueObject = {
      kind: kindOf(o),
      anchor: o.anchor,
      drawing,
      parts: [],
      spans: { anchor: { ...o.span, end } },
    };
    if (from) {
      object.from = from;
      object.spans.from = (o.from as NonNullable<Open['from']>).span;
    }
    if (to) {
      object.to = to;
      object.spans.to = (o.to as NonNullable<Open['to']>).span;
    }
    if (o.editAs) object.editAs = o.editAs;
    if (pos) object.pos = pos;
    if (size) object.size = size;
    if (o.name) object.name = o.name;
    const alt = o.alt || o.title;
    if (alt) object.alt = alt;
    if (o.hidden) object.hidden = true;
    const target = o.embed === undefined ? undefined : rels.get(o.embed);
    const chart = o.chart === undefined ? undefined : rels.get(o.chart);
    if (object.kind === 'image' && target !== undefined) object.parts.push(flat(target));
    if (object.kind === 'chart' && chart !== undefined) object.parts.push(flat(chart));
    if (object.kind === 'image' && o.crop && (o.crop.l > 0 || o.crop.t > 0 || o.crop.r > 0 || o.crop.b > 0) && o.crop.l + o.crop.r < 1 && o.crop.t + o.crop.b < 1) object.crop = o.crop;
    objects.push(object);
  };

  const begin = (name: string, attrs: SaxAttrs, level: number, start: number, qname: string): void => {
    const editAs = attrs.editAs;
    open = { span: { start, end: 0, tag: flat(qname) }, anchor: name === 'oneCellAnchor' ? 'oneCell' : name === 'twoCellAnchor' ? 'twoCell' : 'absolute', level, control: false, textBox: false, named: false, ...(editAs !== undefined && EDIT_AS.has(editAs) ? { editAs: editAs as Open['editAs'] } : {}) };
    below.length = 0;
  };
  const isNs = (scope: SaxScope | undefined, qname: string, ...uris: string[]): boolean => uris.includes(namespaceOf(scope, qname) as string);

  const onOpen = (name: string, attrs: SaxAttrs, start: number, qname: string, scope: SaxScope | undefined): void => {
    depth++;
    if (!open) {
      if (depth === 2) {
        if (ANCHORS.has(name) && isNs(scope, qname, NS_XDR, NS_XDR_STRICT)) begin(name, attrs, 2, start, qname);
        else if (name === 'AlternateContent' && isNs(scope, qname, NS_MC)) {
          wrapped = true;
          chosen = 0;
        }
      } else if (wrapped) {
        // wsDr > AlternateContent > Choice|Fallback > anchor
        if (depth === 3) branch = name;
        else if (depth === 4 && ANCHORS.has(name) && isNs(scope, qname, NS_XDR, NS_XDR_STRICT) && (branch === 'Choice' || (branch === 'Fallback' && chosen === 0))) {
          if (branch === 'Choice') chosen++;
          begin(name, attrs, 4, start, qname);
        }
      }
      return;
    }
    const parent = below[below.length - 1];
    below.push(name);
    if (ANCHORS.has(name)) open.unsafe = true;
    if (below.length === 1) {
      if ((name === 'from' && open.from !== undefined) || (name === 'to' && open.to !== undefined)) open.unsafe = true;
      if (name === 'from' || name === 'to') {
        const holder = { corner: {} as Partial<Record<string, number>>, span: { start, end: 0, tag: flat(qname) } };
        if (name === 'from') open.from = holder;
        else open.to = holder;
        corner = { which: name, child: '', text: '' };
      } else if (name === 'pos') open.pos = { x: signed(attrs.x), y: signed(attrs.y) };
      else if (name === 'ext') open.ext = { cx: whole(attrs.cx), cy: whole(attrs.cy) };
      else if (!META.has(name) && open.content === undefined) open.content = name;
      return;
    }
    if (below.length === 2 && corner && CORNER_CHILDREN.has(name)) {
      corner.child = name;
      corner.text = '';
      return;
    }
    // inside the content element: what it is, and what the picture or chart points at
    // (markup compatibility around the content: anchor > AlternateContent > Choice > the element; the content is that element)
    if (open.content === 'AlternateContent' && !open.unwrapped && below.length === 3 && parent === 'Choice') {
      open.content = name;
      open.unwrapped = true;
    }
    if (name === 'cNvPr' && !open.named) {
      open.named = true;
      if (attrs.name) open.name = truncate(attrs.name, MAX_OBJECT_NAME);
      if (attrs.descr) open.alt = truncate(attrs.descr, MAX_OBJECT_ALT);
      if (attrs.title) open.title = truncate(attrs.title, MAX_OBJECT_ALT);
      if (attrs.hidden === '1' || attrs.hidden === 'true') open.hidden = true;
    } else if (name === 'cNvSpPr' && (attrs.txBox === '1' || attrs.txBox === 'true')) open.textBox = true;
    else if (name === 'blip' && open.embed === undefined && attrs.embed) open.embed = flat(attrs.embed);
    else if (name === 'srcRect' && open.crop === undefined) open.crop = { l: edge(attrs.l), t: edge(attrs.t), r: edge(attrs.r), b: edge(attrs.b) };
    else if (name === 'chart' && open.chart === undefined && attrs.id) open.chart = flat(attrs.id);
    else if (name === 'compatExt' || name === 'slicer' || name === 'timeslicer') open.control = true;
    else if (name === 'ext' && parent === 'xfrm' && open.size === undefined) {
      const cx = whole(attrs.cx);
      const cy = whole(attrs.cy);
      if (cx !== undefined && cy !== undefined && cx > 0 && cy > 0 && cx <= MAX_EMU && cy <= MAX_EMU) open.size = { cx, cy };
    }
  };

  const onClose = (name: string, end: number): void => {
    if (open) {
      if (depth === open.level) finish(end);
      else {
        if (below.length === 1 && corner && (name === 'from' || name === 'to')) {
          ((corner.which === 'from' ? open.from : open.to) as NonNullable<Open['from']>).span.end = end;
          corner = undefined;
        } else if (below.length === 2 && corner && corner.child !== '') {
          ((corner.which === 'from' ? open.from : open.to) as NonNullable<Open['from']>).corner[corner.child] = (SIGNED_CHILDREN.has(corner.child) ? signed : whole)(corner.text.trim());
          corner.child = '';
        }
        below.pop();
      }
    } else if (wrapped && depth === 2) wrapped = false;
    depth--;
  };

  const ok = scanXml(text, {
    open: (name, attrs, _selfClosing, start, _end, scope, qname) => onOpen(name, attrs, start, qname, scope),
    close: onClose,
    text: (t) => {
      if (corner && corner.child !== '' && corner.text.length < 24) corner.text += t;
    },
  });
  if (!ok) return { objects: [], rest: rest + objects.length + (open ? 1 : 0), overRoom: 0 };
  return { objects, rest, overRoom };
}

/**
 * The objects of a drawing part from its bytes: the text as the editor reads it back (UTF-8, a byte order mark kept as a character so the places in it stay valid). A part that is not UTF-8 has
 * none read (the offsets of an anchor's corners cannot be used, so each anchor stays as the file has it) and its anchors are counted in `rest`. The loss detector uses this too.
 */
export function readDrawingBytes(bytes: Uint8Array, drawing: string, rels: ReadonlyMap<string, string>, room: number): DrawingRead {
  let text: string;
  try {
    text = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes);
  } catch {
    return { ...readDrawing(decodePart(bytes), drawing, rels, 0), overRoom: 0 };
  }
  return readDrawing(text, drawing, rels, room);
}
