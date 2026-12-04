import type { Cell, CellFormat, CellStyle, FormatType } from '@b32nio/spindle-sheets-core';
import { hyperlinkText } from '@b32nio/spindle-sheets-core';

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

/** The change of style a Ctrl+key shortcut makes (bold, italic, underline), or `undefined` for a key that is none of them. */
export function styleShortcut(key: string): ((s: CellStyle) => CellStyle) | undefined {
  switch (key) {
    case 'b':
      return (s) => ({ ...s, bold: !s?.bold });
    case 'i':
      return (s) => ({ ...s, italic: !s?.italic });
    case 'u':
      return toggleUnderline;
    default:
      return undefined;
  }
}

/** What the toolbar shows of the active cell: its style and number format looked up in the pools (`get` of a pool), and its link. */
export function selectedFormatOf(
  cell: Cell | undefined,
  styles: { get(id: string): CellStyle | undefined },
  formats: { get(id: string): CellFormat | undefined }
) {
  const style = cell?.styleId ? styles.get(cell.styleId) : {};
  const format = cell?.formatId ? formats.get(cell.formatId) : { type: 'text' as FormatType };
  return {
    bold: style?.bold,
    italic: style?.italic,
    underline: isUnderlined(style),
    strikethrough: isStruck(style),
    fontFamily: style?.fontFamily,
    fontSize: style?.fontSize,
    fontColor: style?.fontColor,
    backgroundColor: style?.backgroundColor,
    align: style?.textAlign,
    verticalAlign: style?.verticalAlign,
    textWrap: style?.textWrap,
    textRotation: style?.textRotation,
    format: format?.type,
    hyperlink: hyperlinkText(cell?.hyperlink),
  };
}
