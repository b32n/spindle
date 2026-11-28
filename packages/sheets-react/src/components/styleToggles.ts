import type { CellStyle } from '@b32nio/spindle-sheets-core';

// Underline and strike-through can both be set on a cell: the model holds one of them in `textDecoration` and an
// imported strike next to an underline in `strikethrough` (with `underlineKind` for the underline variants). The toolbar,
// the shortcut and the toolbar state all read both fields through these helpers.

export const isUnderlined = (s: CellStyle | undefined): boolean => s?.textDecoration === 'underline';

export const isStruck = (s: CellStyle | undefined): boolean => s?.textDecoration === 'line-through' || s?.strikethrough === true;

/** Toggle the underline (any variant: it is removed with its `underlineKind`); an existing strike stays. */
export function toggleUnderline(s: CellStyle): CellStyle {
  const struck = isStruck(s);
  const next: CellStyle = { ...s };
  delete next.underlineKind;
  delete next.strikethrough;
  if (isUnderlined(s)) {
    next.textDecoration = struck ? 'line-through' : 'none';
  } else {
    next.textDecoration = 'underline';
    if (struck) next.strikethrough = true;
  }
  return next;
}

/** Toggle the strike-through (also one imported next to an underline); an existing underline and its variant stay. */
export function toggleStrikethrough(s: CellStyle): CellStyle {
  const next: CellStyle = { ...s };
  delete next.strikethrough;
  if (isStruck(s)) {
    next.textDecoration = isUnderlined(s) ? 'underline' : 'none';
  } else if (isUnderlined(s)) {
    next.strikethrough = true;
  } else {
    next.textDecoration = 'line-through';
  }
  return next;
}

/** Set (or, with undefined, remove) the fill colour. A pattern fill would mix its colour into the chosen one, so it goes. */
export function withBackgroundColor(s: CellStyle, backgroundColor: string | undefined): CellStyle {
  const next: CellStyle = { ...s, backgroundColor };
  delete next.fillPattern;
  delete next.patternColor;
  return next;
}
