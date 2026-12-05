import type { XlsxOpaqueBreak, XlsxOpaqueIgnoredError, XlsxOpaqueRange } from '@b32nio/spindle-shared/export/xlsx';
import { MAX_COL, MAX_ROW, parseRangeRef } from '../read/cell-ref';
import type { SaxAttrs } from '../read/sax';
import { intAttr, xsdBoolAttr } from '../read/values';

// ---------------------------------------------------------------------------
// The two kinds of sheet element that are kept in a structured form because their anchors move with the rows and columns (S15): the manual
// page breaks (`rowBreaks`, `colBreaks`) and the ranges whose errors are ignored (`ignoredErrors`). The editor holds each of them by the stable
// ids of the rows and columns they are at, so an insert or a delete moves them; every value is checked against the file format on the way in.
// ---------------------------------------------------------------------------

/** Excel allows 1,026 manual breaks on each axis; a file with more is cut here, and counted. */
export const MAX_BREAKS = 4096;
/** `ignoredError` entries on a sheet, and the ranges of one (its `sqref` is also cut at `MAX_SQREF_CHARS`). */
export const MAX_IGNORED_ERRORS = 65_536;
export const MAX_IGNORED_RANGES = 4096;
export const MAX_SQREF_CHARS = 64 * 1024;

/** The checks of CT_IgnoredError, by the name of the attribute that switches each off. */
export const IGNORED_ERROR_FLAGS: readonly string[] = ['evalError', 'twoDigitTextYear', 'numberStoredAsText', 'formula', 'formulaRange', 'unlockedFormula', 'emptyCellReference', 'listDataValidation', 'calculatedColumn'];
const FLAGS: ReadonlySet<string> = new Set(IGNORED_ERROR_FLAGS);

/** Where the things a sheet scan keeps in this form are collected, and what it left out. */
export class StructuredKept {
  rowBreaks: XlsxOpaqueBreak[] | undefined;
  colBreaks: XlsxOpaqueBreak[] | undefined;
  ignoredErrors: XlsxOpaqueIgnoredError[] | undefined;
  /** Entries over a count limit, and entries that are not valid in the file format (counted, never silent). */
  overLimit = 0;
  invalid = 0;
  private readonly seen = new Set<string>();

  /** Call at a child of the worksheet that may be one of these: false when it is not, or when a second one of the kind was met (the caller reports it). */
  section(tag: string): 'new' | 'repeated' | undefined {
    if (tag !== 'rowBreaks' && tag !== 'colBreaks' && tag !== 'ignoredErrors') return undefined;
    if (this.seen.has(tag)) return 'repeated';
    this.seen.add(tag);
    if (tag === 'rowBreaks') this.rowBreaks = [];
    else if (tag === 'colBreaks') this.colBreaks = [];
    else this.ignoredErrors = [];
    return 'new';
  }

  /** A `brk` of `rowBreaks` or `colBreaks`; `room` says whether the package's range budget still has room (it is spent by the caller). */
  brk(axis: 'row' | 'col', attrs: SaxAttrs, room: boolean): boolean {
    const list = axis === 'row' ? this.rowBreaks : this.colBreaks;
    const limit = axis === 'row' ? MAX_ROW : MAX_COL;
    const id = intAttr(attrs.id);
    if (id === undefined || id < 0 || id >= limit) {
      this.invalid++;
      return false;
    }
    const target = list as XlsxOpaqueBreak[];
    if (target.length >= MAX_BREAKS || !room) {
      this.overLimit++;
      return false;
    }
    const out: XlsxOpaqueBreak = { id };
    const min = intAttr(attrs.min);
    const max = intAttr(attrs.max);
    if (min !== undefined && min >= 0 && min < (axis === 'row' ? MAX_COL : MAX_ROW)) out.min = min;
    if (max !== undefined && max >= 0 && max < (axis === 'row' ? MAX_COL : MAX_ROW)) out.max = max;
    if (xsdBoolAttr(attrs.man) === true) out.man = true;
    if (xsdBoolAttr(attrs.pt) === true) out.pt = true;
    target.push(out);
    return true;
  }

  /** An `ignoredError`: its ranges (`sqref`, each valid one) and the checks it switches off. Returns how many ranges were kept (the caller draws on its budget). */
  ignoredError(attrs: SaxAttrs, room: number): number {
    const list = this.ignoredErrors as XlsxOpaqueIgnoredError[];
    const sqref = attrs.sqref;
    if (sqref === undefined || sqref.length > MAX_SQREF_CHARS) {
      this.invalid++;
      return 0;
    }
    if (list.length >= MAX_IGNORED_ERRORS || room <= 0) {
      this.overLimit++;
      return 0;
    }
    const ranges: XlsxOpaqueRange[] = [];
    for (const token of sqref.split(/\s+/)) {
      if (token === '') continue;
      const bounds = parseRangeRef(token);
      if (bounds === undefined) {
        this.invalid++;
        continue;
      }
      if (ranges.length >= Math.min(MAX_IGNORED_RANGES, room)) {
        this.overLimit++;
        break;
      }
      ranges.push(bounds);
    }
    if (ranges.length === 0) return 0;
    const flags: string[] = [];
    for (const name of IGNORED_ERROR_FLAGS) if (xsdBoolAttr(attrs[name]) === true) flags.push(name);
    list.push({ ranges, flags });
    return ranges.length;
  }
}

/** Whether `name` is one of the checks of CT_IgnoredError (the writer's check on what a document holds). */
export const isIgnoredErrorFlag = (name: string): boolean => FLAGS.has(name);
