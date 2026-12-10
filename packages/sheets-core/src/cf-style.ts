// What a conditional format's differential format (`CfFormat`, a closed record mirroring the editor's style) does to a cell, in the editor's own vocabulary (S17): the part of it that is a style (`Partial<CellStyle>`, merged field
// by field over the cell's own style), the number format (a `CellFormat` made from the Excel code with the function a file import uses for a cell's), and the groups of properties two rules compete for (the rule of the higher
// priority wins a group, the groups it leaves alone come from the next rule that sets them). Pure functions, no canvas, no workbook, so what is painted for a format is tested without either.
//
// Precedence (the editor's reading, UNVERIFIED in Excel, D8): a conditional format is over the cell's own style, over the default format of its row or column; its number format REPLACES the cell's for display. A flag that is
// false switches the cell's own off (`bold: false`). A rule that sets any decoration (underline, its kind, strike-through) wins all three of them.

import type { CellFormat, CellStyle } from './types';
import { fromExcelNumberFormatCode } from './export/xlsx-number-format';
import { CSS_OF_KIND, keptBorderKind } from './border-kinds';
import type { CfBorder, CfFormat } from './conditional-format';

/** The groups of properties of a differential format (one bit each): a rule wins a group whole, or leaves it. */
export const CF_BOLD = 1;
export const CF_ITALIC = 2;
export const CF_DECORATION = 4;
export const CF_FONT_COLOR = 8;
/** The fill: the colour, and the pattern and its colour. A colour scale's fill competes for it too. */
export const CF_FILL = 16;
export const CF_BORDER_TOP = 32;
export const CF_BORDER_RIGHT = 64;
export const CF_BORDER_BOTTOM = 128;
export const CF_BORDER_LEFT = 256;
export const CF_NUMBER_FORMAT = 512;
/** The data bar and the icon: one of each is drawn for a cell, from the rule of the highest priority that has one. */
export const CF_BAR = 1024;
export const CF_ICON = 2048;

/** A differential format made ready: its style (in the editor's fields), the groups it sets, and its number format. */
export interface PreparedFormat {
  style: Partial<CellStyle>;
  /** The groups of `style` it sets (and `CF_NUMBER_FORMAT` when it has a number format). */
  mask: number;
  format?: CellFormat;
}

/** The groups and the style fields each one holds. */
const GROUPS: ReadonlyArray<readonly [number, ReadonlyArray<keyof CellStyle>]> = [
  [CF_BOLD, ['bold']],
  [CF_ITALIC, ['italic']],
  [CF_DECORATION, ['textDecoration', 'underlineKind', 'strikethrough']],
  [CF_FONT_COLOR, ['fontColor']],
  [CF_FILL, ['backgroundColor', 'fillPattern', 'patternColor']],
  [CF_BORDER_TOP, ['borderTop', 'borderTopKind']],
  [CF_BORDER_RIGHT, ['borderRight', 'borderRightKind']],
  [CF_BORDER_BOTTOM, ['borderBottom', 'borderBottomKind']],
  [CF_BORDER_LEFT, ['borderLeft', 'borderLeftKind']],
];

/** The CSS shorthand of a border (`1px solid #rrggbb`, black when the format names no colour), as the editor stores a cell's. */
function cssBorder(border: CfBorder): string {
  const css = CSS_OF_KIND[border.style];
  return `${css.width}px ${css.style} ${border.color ?? '#000000'}`;
}

/** The style a differential format sets, field by field, and which groups it sets. */
export function prepareCfFormat(format: CfFormat): PreparedFormat {
  const style: Partial<CellStyle> = {};
  let mask = 0;
  if (format.bold !== undefined) {
    style.bold = format.bold;
    mask |= CF_BOLD;
  }
  if (format.italic !== undefined) {
    style.italic = format.italic;
    mask |= CF_ITALIC;
  }
  if (format.underline !== undefined || format.strikethrough !== undefined) {
    mask |= CF_DECORATION;
    if (format.underline === true) {
      style.textDecoration = 'underline';
      if (format.underlineKind !== undefined) style.underlineKind = format.underlineKind;
      // (the rule's strike-through, set or not: the cell's own goes, as its underline does)
      style.strikethrough = format.strikethrough === true;
    } else if (format.strikethrough === true) style.textDecoration = 'line-through';
    else if (format.underline === false) {
      // (switched off: the cell's own underline goes, and its strike-through with it when the rule says so)
      style.textDecoration = 'none';
      style.strikethrough = false;
    } else style.strikethrough = false;
  }
  if (format.fontColor !== undefined) {
    style.fontColor = format.fontColor;
    mask |= CF_FONT_COLOR;
  }
  // (a pattern with no colour paints nothing: it does not take the fill from a rule of a lower priority)
  const patterned = format.fillPattern !== undefined && format.patternColor !== undefined;
  if (format.backgroundColor !== undefined || patterned) {
    if (format.backgroundColor !== undefined) style.backgroundColor = format.backgroundColor;
    if (patterned) {
      style.fillPattern = format.fillPattern;
      style.patternColor = format.patternColor;
    }
    mask |= CF_FILL;
  }
  const sides = [
    [format.borderTop, CF_BORDER_TOP, 'borderTop'],
    [format.borderRight, CF_BORDER_RIGHT, 'borderRight'],
    [format.borderBottom, CF_BORDER_BOTTOM, 'borderBottom'],
    [format.borderLeft, CF_BORDER_LEFT, 'borderLeft'],
  ] as const;
  for (const [border, bit, field] of sides) {
    if (border === undefined) continue;
    style[field] = cssBorder(border);
    const kind = keptBorderKind(border.style);
    if (kind !== undefined) style[`${field}Kind`] = kind;
    mask |= bit;
  }
  const prepared: PreparedFormat = { style, mask };
  if (format.numberFormat !== undefined) {
    prepared.format = fromExcelNumberFormatCode(format.numberFormat);
    prepared.mask |= CF_NUMBER_FORMAT;
  }
  return prepared;
}

/** Copy the fields of the groups of `from.style` that are in `groups` (and not yet in `taken`) into `into`; the groups copied. */
export function takeCfGroups(into: Partial<CellStyle>, from: PreparedFormat, taken: number): number {
  let copied = 0;
  const free = from.mask & ~taken;
  for (const [bit, fields] of GROUPS) {
    if ((free & bit) === 0) continue;
    for (const field of fields) {
      const value = from.style[field];
      if (value !== undefined) (into as Record<string, unknown>)[field] = value;
    }
    copied |= bit;
  }
  return copied;
}

/** Every field of a cell's style (a typed record, so a field added to `CellStyle` is a compile error here): the fields `overlayCfStyle` writes, each one, every time. */
const STYLE_FIELDS: Record<keyof CellStyle, true> = {
  bold: true, italic: true, fontFamily: true, fontSize: true, fontColor: true, backgroundColor: true, textAlign: true, verticalAlign: true, borderTop: true, borderRight: true, borderBottom: true, borderLeft: true, textWrap: true,
  textDecoration: true, underlineKind: true, strikethrough: true, textRotation: true, indent: true, shrinkToFit: true, fillPattern: true, patternColor: true, borderTopKind: true, borderRightKind: true, borderBottomKind: true,
  borderLeftKind: true,
};
const STYLE_KEYS = Object.keys(STYLE_FIELDS) as Array<keyof CellStyle>;

/**
 * `base` (the cell's own style, or none) with the fields of `over` laid over it, written into `out` (an object the caller keeps and reuses: every field is written each time, a field that neither has is `undefined`,
 * so the object keeps one shape and nothing is deleted or allocated). A flag a rule switched off (`strikethrough: false` over a cell struck through) leaves no decoration, and a rule that sets the fill without a
 * pattern (a solid fill) replaces the pattern of the cell's own fill (the fill is one group). Returns `out`.
 */
export function overlayCfStyle(out: CellStyle, base: CellStyle | undefined, over: Partial<CellStyle>): CellStyle {
  const target = out as Record<string, unknown>;
  for (const key of STYLE_KEYS) target[key] = over[key] !== undefined ? over[key] : base?.[key];
  // (a rule that only switched a strike-through off, over a cell struck through, leaves it with none)
  if (over.strikethrough === false && over.textDecoration === undefined && base?.textDecoration === 'line-through') out.textDecoration = 'none';
  // (the fill is one group: a rule that sets it wins the pattern of the cell's own fill too, so a solid fill over a pattern is a solid fill)
  if ((over.backgroundColor !== undefined || over.fillPattern !== undefined) && over.fillPattern === undefined) {
    out.fillPattern = undefined;
    out.patternColor = undefined;
  }
  return out;
}

/**
 * The style to draw a cell with once its conditional format is laid over it (S17): `base` (the cell's own style) with the fields of `cf.style` over it and a colour scale's `cf.fill` as the background (a flat colour: the
 * pattern of the cell's own fill is not under it), written into `out`, an object the caller keeps for the item and reuses. `base` itself when the format sets no style.
 */
export function cfStyleOf(out: CellStyle, base: CellStyle | undefined, cf: { style?: Partial<CellStyle>; fill?: string }): CellStyle | undefined {
  if (cf.style === undefined && cf.fill === undefined) return base;
  overlayCfStyle(out, base, cf.style ?? {});
  if (cf.fill !== undefined) {
    out.backgroundColor = cf.fill;
    out.fillPattern = undefined;
    out.patternColor = undefined;
  }
  return out;
}
