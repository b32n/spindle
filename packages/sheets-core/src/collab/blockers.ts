// What the collaboration (Y.Doc) layout cannot hold.
//
// A workbook that contains such a construct must not be attached to a room: the shared copy would silently lose it.
// `getCollabBlockers` lists those constructs so a host can tell the user why collaboration is unavailable for this
// workbook, and `WorkbookImpl.attachCollab` refuses with the same list. The rule for new workbook constructs is that
// they are representable in the Y.Doc (an additive Y key) before they ship; a construct that is temporarily
// model-only is added here as a check and removed again when its Y representation lands. This file imports no Yjs.

import { MAX_CF_RAW_ROOM, MAX_CF_RULES_ROOM } from '../conditional-format';
import { MAX_DV_RULES_ROOM } from '../data-validation';
import { MAX_ROOM_OBJECTS } from '../objects';
import { ROOM_CAPS } from '../opaque';
import type { WorkbookData } from '../types';

/** One kind of content that collaboration cannot carry, with how many places in the workbook have it. */
export interface CollabBlocker {
  /** Stable id, e.g. `collab.unsupportedChart`. */
  id: string;
  /** A sentence a host can show to the user. */
  message: string;
  /** How many places in the workbook are affected. */
  count: number;
}

/** Thrown by `attachCollab` when the workbook has content collaboration cannot hold. */
export class CollabBlockedError extends Error {
  readonly blockers: CollabBlocker[];
  constructor(blockers: CollabBlocker[]) {
    super(
      'Collaboration is not available for this workbook: ' +
        blockers.map((b) => `${b.message} (${b.count})`).join('; '),
    );
    this.name = 'CollabBlockedError';
    this.blockers = blockers;
  }
}

/**
 * The content of a workbook that collaboration cannot hold (empty when the workbook can be attached).
 *
 * Every construct the workbook model has is carried by the Y layout, so only size is a blocker: the kept parts (the pictures and charts of drawings, pivot caches, embedded objects...) over what a
 * shared workbook carries (a part over `ROOM_CAPS.partBytes`, all of them over `ROOM_CAPS.totalBytes` or `ROOM_CAPS.parts`: every peer refuses what is over them, so the shared copy would lose
 * it), the drawing objects over `MAX_ROOM_OBJECTS` the conditional format rules over `MAX_CF_RULES_ROOM` (a flat key each) the original text they keep over `MAX_CF_RAW_ROOM` characters and the data validation rules over `MAX_DV_RULES_ROOM` (a flat key each). A file opened into a shared workbook is cut to the caps instead and says so (`capPartsForRoom`, `capObjectsForRoom`, `capCfForRoom`).
 */
export function getCollabBlockers(workbook: Pick<WorkbookData, 'sheets'> & Partial<Pick<WorkbookData, 'opaqueParts'>>, caps: { partBytes: number; totalBytes: number; parts: number; objects: number; cfRules?: number; cfRaw?: number; dvRules?: number } = { ...ROOM_CAPS, objects: MAX_ROOM_OBJECTS, cfRules: MAX_CF_RULES_ROOM, cfRaw: MAX_CF_RAW_ROOM, dvRules: MAX_DV_RULES_ROOM }): CollabBlocker[] {
  const blockers: CollabBlocker[] = [];
  let objects = 0;
  for (const sheet of workbook.sheets) objects += sheet.config.objects?.length ?? 0;
  if (objects > caps.objects) blockers.push({ id: 'collab.objectsOverCap', message: `The workbook has more drawing objects (pictures, charts, shapes) than a shared workbook carries (${caps.objects})`, count: objects });
  let cfRules = 0;
  for (const sheet of workbook.sheets) cfRules += sheet.config.cfRules?.length ?? 0;
  const cfCap = caps.cfRules ?? MAX_CF_RULES_ROOM;
  if (cfRules > cfCap) blockers.push({ id: 'collab.cfRulesOverCap', message: `The workbook has more conditional format rules than a shared workbook carries (${cfCap})`, count: cfRules });
  let cfRaw = 0;
  for (const sheet of workbook.sheets) for (const rule of sheet.config.cfRules ?? []) cfRaw += rule.raw?.length ?? 0;
  const cfRawCap = caps.cfRaw ?? MAX_CF_RAW_ROOM;
  if (cfRaw > cfRawCap) blockers.push({ id: 'collab.cfRawOverCap', message: `The conditional format rules of the workbook keep more original text than a shared workbook carries (${cfRawCap} characters)`, count: cfRaw });
  let dvRules = 0;
  for (const sheet of workbook.sheets) dvRules += sheet.config.dvRules?.length ?? 0;
  const dvCap = caps.dvRules ?? MAX_DV_RULES_ROOM;
  if (dvRules > dvCap) blockers.push({ id: 'collab.dvRulesOverCap', message: `The workbook has more data validation rules than a shared workbook carries (${dvCap})`, count: dvRules });
  const parts = workbook.opaqueParts ?? [];
  let bytes = 0;
  let large = 0;
  for (const part of parts) {
    bytes += part.bytes.byteLength;
    if (part.bytes.byteLength > caps.partBytes) large++;
  }
  const over = large + (bytes > caps.totalBytes || parts.length > caps.parts ? 1 : 0);
  if (over > 0) blockers.push({ id: 'collab.keptPartsOverCap', message: `The workbook keeps content (pictures, charts, embedded objects) larger than a shared workbook carries (${caps.partBytes} bytes for a part, ${caps.totalBytes} bytes and ${caps.parts} parts in all)`, count: over });
  return blockers;
}
