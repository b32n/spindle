// Where a kept range's corner goes when its row or column is deleted (S15). A range of kept content (a sparkline's data, a table, a protected range...) is the ids of the
// rows and columns at its corners. Rows and columns that are deleted leave the order maps, so a deleted corner has no place any more: what it becomes is a pure function
// of two things every peer of a room has, the order maps as they converged and, for each corner that a delete took away, the lines that come next to it (its heirs),
// written by the peer that deleted it as a key of its own (never one value that two peers rewrite, so two deletes at once lose nothing of each other). A deleted top (left)
// corner is the first of its heirs after it that stays, a deleted bottom (right) corner the first before it that stays; a range with no corner left to stand on is wholly
// deleted. Nothing here is edited by a reader: the export, the indicator and a late joiner all compute the same answer from the same state.

import type { OpaqueAnchorData } from './opaque-refs';

/** How many lines after (and before) a deleted corner are kept as heirs: a delete of any size by one peer is exact (the heirs are the lines after the whole block), several deletes at once are exact up to this many lines. */
export const MAX_HEIR_LINES = 8;
/** The most corners with heirs on one sheet (a delete that would add more leaves them without: those ranges are told as wholly deleted). */
export const MAX_HEIR_ENTRIES = 4096;
/** A list of heirs that has fewer lines that stay than this after a delete is filled up again. */
export const MIN_LIVE_HEIRS = 4;
const MAX_STEPS = 64;
const MAX_ID = 64;

/** The ids of the lines next to a deleted corner, nearest first: `a` the ones after it (the corner of a top or left side moves onto them), `b` the ones before it. */
export interface LineHeirs {
  a?: string[];
  b?: string[];
}

/** The heirs of a sheet's deleted corners, by `heirKey`. */
export type KeptHeirs = Map<string, LineHeirs>;

export type Axis = 'row' | 'col';

/** The key of the heirs of a row (`r:<id>`) or a column (`c:<id>`). */
export const heirKey = (axis: Axis, id: string): string => `${axis === 'row' ? 'r' : 'c'}:${id}`;

const isId = (v: unknown): v is string => typeof v === 'string' && v.length > 0 && v.length <= MAX_ID && v !== '__proto__' && v !== 'constructor' && v !== 'prototype';
const isKey = (v: unknown): v is string => typeof v === 'string' && v.length >= 3 && (v.startsWith('r:') || v.startsWith('c:')) && isId(v.slice(2));

function sanitizeList(value: unknown): string[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out = value.filter(isId).slice(0, MAX_HEIR_LINES).map((id) => `\0${id}`.slice(1));
  return out.length > 0 ? out : undefined;
}

/** The heirs of one corner, rebuilt from anything a peer wrote (`undefined` when no valid line is left). */
export function sanitizeLineHeirs(value: unknown): LineHeirs | undefined {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const a = sanitizeList((value as LineHeirs).a);
  const b = sanitizeList((value as LineHeirs).b);
  return a === undefined && b === undefined ? undefined : { ...(a ? { a } : {}), ...(b ? { b } : {}) };
}

/** The heirs of a sheet, rebuilt from entries (a saved document, a peer): only well-formed keys and lists, at most `MAX_HEIR_ENTRIES`. `undefined` when none is left. */
export function sanitizeHeirs(value: unknown): KeptHeirs | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: KeptHeirs = new Map();
  for (const item of value) {
    if (out.size >= MAX_HEIR_ENTRIES) break;
    if (!Array.isArray(item) || !isKey(item[0])) continue;
    const heirs = sanitizeLineHeirs(item[1]);
    if (heirs) out.set(`\0${item[0]}`.slice(1), heirs);
  }
  return out.size > 0 ? out : undefined;
}

/**
 * Where line `id` is now, looking at its heirs when it is gone: `indexOf` is the order map, `toward` which side the corner moves to (`after` for a top or left corner, `before`
 * for a bottom or right one). `undefined` when neither the line nor any heir (nor theirs) stays.
 */
export function resolveLine(heirs: KeptHeirs | undefined, axis: Axis, id: string, toward: 'after' | 'before', indexOf: (id: string) => number | undefined): number | undefined {
  const seen = new Set<string>();
  const queue = [id];
  for (let step = 0; step < queue.length && step < MAX_STEPS; step++) {
    const line = queue[step];
    if (seen.has(line)) continue;
    seen.add(line);
    const index = indexOf(line);
    if (index !== undefined) return index;
    const next = heirs?.get(heirKey(axis, line))?.[toward === 'after' ? 'a' : 'b'];
    if (next) queue.push(...next);
  }
  return undefined;
}

/** The ids at the corners of the plain ranges of `anchors` that are on sheet `target` (`own` is the sheet the text is of), by axis, added to `into`. */
export function cornerIds(anchors: readonly OpaqueAnchorData[], own: string, target: string, axis: Axis, into: Set<string>): void {
  for (const a of anchors) {
    for (const ref of a.refs ?? []) {
      if ((ref.sheet ?? own) !== target) continue;
      for (const id of axis === 'row' ? [ref.r1, ref.r2] : [ref.c1, ref.c2]) if (id !== undefined) into.add(id);
    }
  }
}

/** What a delete needs of the lines of its sheet (all indices before the delete). */
export interface LineAccess {
  /** The id of the line at an index, if it has one. */
  idAt(index: number): string | undefined;
  /** The id of the line at an index (made when it has none yet). */
  ensure(index: number): string;
  indexOf(id: string): number | undefined;
  /** How many lines the sheet has. */
  size: number;
}

/**
 * The heirs a delete of `count` lines from `start` writes: for each deleted corner (`corners` holds the ids kept ranges stand on) the lines after the deleted block and the lines
 * before it, and for each corner deleted earlier whose heirs the delete took some of, its heirs again with the lines that came after them (so a column deleted after another,
 * one at a time, still finds the line that stays). Only the entries that changed are returned.
 */
export function heirsForDelete(existing: KeptHeirs | undefined, corners: ReadonlySet<string>, axis: Axis, start: number, count: number, lines: LineAccess): Map<string, LineHeirs> {
  const gone = new Set<string>();
  for (let i = start; i < start + count; i++) {
    const id = lines.idAt(i);
    if (id !== undefined) gone.add(id);
  }
  const out = new Map<string, LineHeirs>();
  const end = start + count;
  const after = (from: number, have: string[]): string[] => {
    const list = [...have];
    for (let i = from; i < lines.size && list.length < MAX_HEIR_LINES; i++) if (!gone.has(lines.idAt(i) ?? '')) list.push(lines.ensure(i));
    return list;
  };
  const before = (from: number, have: string[]): string[] => {
    const list = [...have];
    for (let i = from; i >= 0 && list.length < MAX_HEIR_LINES; i--) if (!gone.has(lines.idAt(i) ?? '')) list.push(lines.ensure(i));
    return list;
  };
  let entries = existing?.size ?? 0;
  for (const id of gone) {
    const key = heirKey(axis, id);
    const known = existing?.has(key) === true;
    if (!corners.has(id) || (entries >= MAX_HEIR_ENTRIES && !known)) continue;
    const a = after(end, []);
    const b = before(start - 1, []);
    out.set(key, { ...(a.length > 0 ? { a } : {}), ...(b.length > 0 ? { b } : {}) });
    if (!known) entries++;
  }
  const prefix = axis === 'row' ? 'r:' : 'c:';
  const dead = (id: string): boolean => gone.has(id) || lines.indexOf(id) === undefined;
  for (const [key, heirs] of existing ?? []) {
    if (!key.startsWith(prefix) || out.has(key)) continue;
    const a = heirs.a === undefined ? undefined : refill(heirs.a, dead, 1, end, lines, after);
    const b = heirs.b === undefined ? undefined : refill(heirs.b, dead, -1, start - 1, lines, before);
    if (a === undefined && b === undefined) continue;
    out.set(key, { ...heirs, ...(a === undefined ? {} : { a }), ...(b === undefined ? {} : { b }) });
  }
  return out;
}

/**
 * A list of heirs after a delete took some of its lines. The lines that are gone stay in it, where they were (an undo of the delete that took them brings them back, and the corner is
 * then the nearest one again); when fewer than MIN_LIVE_HEIRS lines that stay are left, the lines that follow the farthest one that stays (or the lines next to the deleted block when
 * none stays) are added, and past MAX_HEIR_LINES the gone lines nearest the corner go first (the most recent deletes are the ones an undo brings back first). `undefined`: nothing to change.
 */
function refill(list: string[], dead: (id: string) => boolean, step: 1 | -1, blockEdge: number, lines: LineAccess, fill: (from: number, have: string[]) => string[]): string[] | undefined {
  const alive = list.filter((id) => !dead(id));
  if (alive.length >= MIN_LIVE_HEIRS) return undefined;
  // (the farthest of the lines that stay, where it is now: the new lines are those beyond it)
  let edge: number | undefined;
  for (const id of alive) {
    const index = lines.indexOf(id) as number;
    if (edge === undefined || (step === 1 ? index > edge : index < edge)) edge = index;
  }
  const more = fill(edge === undefined ? blockEdge : edge + step, alive).slice(alive.length);
  if (more.length === 0) return undefined;
  const next = [...list, ...more];
  // (a list has gone lines to drop whenever it is over the bound: it was within it, and the lines added are the room that gone ones leave)
  while (next.length > MAX_HEIR_LINES) next.splice(next.findIndex(dead), 1);
  return next;
}
