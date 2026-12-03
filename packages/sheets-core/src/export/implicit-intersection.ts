// Where Excel's implicit intersection applies in a legacy formula (one a file saved without the array or dynamic-array mark).
//
// Excel works out a formula in a value, a reference or an array context depending on where an operand sits: the operands of an operator, and a
// parameter of a function that takes a value, are in a value context (a range there is intersected with the formula's row or column); a
// parameter that takes a reference lets a bare range through; an array parameter works out everything inside it as an array. The class of each
// parameter of each built-in function is in `formula-parser/functions/arg-classes.ts`; this walks the tokens of a formula and, for every range operand, says whether
// that rule intersects it. The importer puts `@` before those operands (the engine's own meaning for a range written for a value) and the
// exporter takes the same `@` off again, so the file keeps the text it had.
//
// It reads tokens, never builds a tree, and keeps its own stack of open calls in an array: a formula nested thousands deep costs a loop, not
// recursion. A formula longer than the parser's limit (10,000 characters: the parser refuses it, so an import keeps it as the file's text) is left alone on import and on export (a collab
// peer's long formula costs an export nothing), and the work is linear in its tokens; `editAt` builds the result from pieces.
// The limit is on the formula without the `@` this adds: an import leaves a formula alone when its `@` would push it (with its `=`) to the limit, and an export measures the length it
// has with the import's `@` taken off, so a file formula the import left alone or one that fits only without `@` never goes out as `_xlfn.SINGLE`.

import { argClass, type ArgClass } from '../formula-parser/functions/arg-classes';
import { MAX_FORMULA_LENGTH } from '../formula-parser/parser';
import { tokenize, type Token } from '../formula-parser/tokenizer';
import { foldDefinedName } from '@b32nio/spindle-shared';

/** A range operand (with its sheet prefix) at `pos`; `explicit`: an `@` is directly before it (at `pos - 1`); `intersect`: the rule intersects it. */
export interface RangeOperand {
  pos: number;
  explicit: boolean;
  intersect: boolean;
}

/** What an operand in a place does: `mode` `a` is an array context (nothing is intersected), `bare` lets an operand that fills the whole place through as a reference. */
interface Slot {
  mode: 'v' | 'a';
  bare: boolean;
}

interface Frame {
  call?: string;
  argIndex: number;
  /** The place of the call or group itself (what a passed-through argument takes). */
  own: Slot;
  slot: Slot;
}

const ROOT: Slot = { mode: 'v', bare: false };

const isOp = (t: Token | undefined, text: string): boolean => t?.kind === 'op' && t.text === text;

/**
 * The multi-cell range operands (and the names in `multi`) of the formula, in order, each with whether the legacy rule intersects it; undefined when the
 * formula has nothing to talk about: it has no colon (and no name in `multi`), the tokenizer rejects it, its parentheses do not match, or it has a union
 * at the top, an intersection (space), a spill reference or a range of ranges (what Excel does there is not decided by one operand), or it is longer than
 * `maxLength` (the parser's limit unless the caller measures a longer text that the limit applies to without its `@`).
 * A group with a comma inside is a union and is skipped (`SUM((A1:A2,C1))`), and so is an array constant.
 */
export function rangeOperands(formula: string, multi?: ReadonlySet<string>, maxLength: number = MAX_FORMULA_LENGTH): RangeOperand[] | undefined {
  // every range has a colon: most formulas need no tokenizing
  if (formula.length > maxLength || (!formula.includes(':') && !(multi && multi.size > 0))) return undefined;
  let tokens: Token[];
  try {
    tokens = tokenize(formula);
  } catch {
    return undefined;
  }
  const n = tokens.length;
  // the matching close of every `(`, and how many commas sit directly inside it
  const close = new Int32Array(n).fill(-1);
  const commas = new Int32Array(n);
  const open: number[] = [];
  for (let i = 0; i < n; i++) {
    const t = tokens[i];
    if (t.kind !== 'op') continue;
    if (t.text === '(') open.push(i);
    else if (t.text === ')') {
      const o = open.pop();
      if (o === undefined) return undefined;
      close[o] = i;
    } else if (t.text === ',' && open.length > 0) commas[open[open.length - 1]]++;
    else if (t.text === '{') {
      // an array constant holds literals only: its commas and semicolons are not arguments
      while (i < n && !isOp(tokens[i], '}')) i++;
    }
  }
  if (open.length > 0) return undefined;

  const wholeSlot = (first: number, last: number): boolean => {
    const before = tokens[first - 1];
    const after = tokens[last + 1];
    return (before === undefined || isOp(before, '(') || isOp(before, ',')) && (after === undefined || after.kind === 'eof' || isOp(after, ')') || isOp(after, ','));
  };
  const placeOf = (parent: Slot, first: number, last: number): Slot => ({ mode: parent.mode, bare: parent.bare && wholeSlot(first, last) });
  const slotOf = (call: string, index: number, own: Slot): Slot => {
    if (own.mode === 'a') return own;
    const cls: ArgClass = argClass(call, index);
    if (cls === 'p') return own;
    return cls === 's' ? { mode: 'v', bare: false } : cls === 'r' ? { mode: 'v', bare: true } : { mode: 'a', bare: true };
  };

  const found: RangeOperand[] = [];
  const frames: Frame[] = [];
  for (let i = 0; i < n; i++) {
    const t = tokens[i];
    if (t.kind === 'op') {
      if (t.text === '(') {
        const parent = frames.length > 0 ? frames[frames.length - 1].slot : ROOT;
        const prev = tokens[i - 1];
        if (prev?.kind === 'ident') {
          const own = placeOf(parent, i - 1, close[i]);
          const call = prev.text;
          frames.push({ call, argIndex: 0, own, slot: slotOf(call, 0, own) });
        } else if (commas[i] > 0) {
          i = close[i]; // a union
        } else {
          const own = placeOf(parent, i, close[i]);
          frames.push({ argIndex: 0, own, slot: own });
        }
      } else if (t.text === ')') {
        frames.pop();
      } else if (t.text === ',') {
        const top = frames[frames.length - 1];
        if (top === undefined) return undefined; // a union at the top
        top.argIndex++;
        top.slot = slotOf(top.call as string, top.argIndex, top.own);
      } else if (t.text === '{') {
        while (i < n && !isOp(tokens[i], '}')) i++;
      } else if (t.text === '#') return undefined;
      continue;
    }
    if (i > 0 && t.space && tokens[i - 1].kind !== 'op') return undefined;
    // an optional sheet prefix, then a range of more than one cell: A1:B2 is `cell : cell`, A:A and 1:1 are one token
    const start = t.kind === 'sheet' ? i + 1 : i;
    if (t.kind === 'sheet' && t.end !== undefined) {
      i++; // a 3D reference is one operand: the cell after its prefix is not a range of its own
      continue;
    }
    const first = tokens[start];
    let length = 0;
    if (first?.kind === 'colrange' || first?.kind === 'rowrange') length = 1;
    // a defined name that can be a range (`Total`, or `Sheet1!Total`; `Total(` is a call)
    else if (first?.kind === 'ident' && multi?.has(foldDefinedName(first.text)) && !isOp(tokens[start + 1], '(')) length = 1;
    else if (first?.kind === 'cell') {
      const colon = tokens[start + 1];
      const last = tokens[start + 2];
      if (colon?.kind === 'op' && colon.text === ':' && last?.kind === 'cell') {
        if (last.row !== first.row || last.col !== first.col) length = 3;
      }
    }
    if (length === 0) continue;
    const before = tokens[i - 1];
    const after = tokens[start + length];
    if (isOp(before, ':') || isOp(after, ':')) return undefined;
    const explicit = isOp(before, '@');
    const slot = frames.length > 0 ? frames[frames.length - 1].slot : ROOT;
    const whole = wholeSlot(explicit ? i - 1 : i, start + length - 1);
    found.push({ pos: t.pos, explicit, intersect: slot.mode === 'v' && !(slot.bare && whole) });
    i = start + length - 1;
  }
  return found;
}

/** The formula with `@` put in at each of the positions (ascending), or with the character before each one taken out (`remove`): one pass, the result joined from pieces. */
export function editAt(formula: string, positions: readonly number[], remove: boolean): string {
  const pieces: string[] = [];
  let from = 0;
  for (const pos of positions) {
    pieces.push(formula.slice(from, remove ? pos - 1 : pos));
    if (!remove) pieces.push('@');
    from = pos;
  }
  pieces.push(formula.slice(from));
  return pieces.join('');
}
