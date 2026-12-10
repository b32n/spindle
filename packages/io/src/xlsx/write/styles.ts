import type { SpreadsheetBorder, SpreadsheetCellStyle, SpreadsheetDefaultFormat, SpreadsheetNumberFormat } from '@b32nio/spindle-shared/export/xlsx';
import { clampIndent, clampRotation, FILL_PATTERNS, isFontSize, LINE_STYLES, toArgb, UNDERLINE_KINDS } from '../style-values';
import { NOT_XML } from '../xml';
import { NS_MAIN, XML_DECLARATION, xmlAttr } from './xml';

// ---------------------------------------------------------------------------
// `styles.xml`: the fonts, fills, borders, number formats and cell formats (`cellXfs`) the cells of the workbook use, each written once.
// A cell's resolved style (what the editor holds: flat, `#rrggbb` colours, theme and indexed colours already resolved by the reader) is
// turned into the parts of a format and looked up by what it says, so a million cells with twenty looks are twenty formats.
//
// Every value is one ECMA-376 allows (a style can come from a peer or a hostile file): what is not is left out, as the reader leaves it out.
// The limits are Excel's: at most 64,000 cell formats and 200 custom number formats; a format past them is not written and the cell has
// the default one (counted in `lost`, for the writer's warning), never a value the file format does not allow.
// ---------------------------------------------------------------------------

/** Excel's limit on cell formats (`cellXfs`) in a workbook. */
export const MAX_CELL_FORMATS = 64_000;
/** Differential formats (`dxfs`) a workbook may have: the editor's own bound, the one Excel has for cell formats (`xf`s), 64,000. */
export const MAX_DXFS = 64_000;
/** Custom number formats Excel keeps (its documentation says 200 to 250 depending on the language: the low end is used). */
export const MAX_NUMBER_FORMATS = 200;
/** First id of a custom number format (the ids below are built in). */
const FIRST_CUSTOM_FORMAT = 164;
/** Longest number format code Excel accepts. */
export const MAX_FORMAT_CODE = 255;

/** The built-in number formats whose meaning does not depend on the locale, by the code the editor holds for them. Dates and times (14 to 22, 27 to 36, 50 to 58) are written as custom codes. */
const BUILTIN_FORMAT_IDS: ReadonlyMap<string, number> = new Map([
  ['General', 0], ['0', 1], ['0.00', 2], ['#,##0', 3], ['#,##0.00', 4], ['0%', 9], ['0.00%', 10], ['0.00E+00', 11], ['# ?/?', 12], ['# ??/??', 13],
  ['#,##0_);(#,##0)', 37], ['#,##0_);[Red](#,##0)', 38], ['#,##0.00_);(#,##0.00)', 39], ['#,##0.00_);[Red](#,##0.00)', 40],
  ['mm:ss', 45], ['[h]:mm:ss', 46], ['##0.0E+0', 48], ['@', 49],
]);

const HORIZONTAL: ReadonlyMap<string, string> = new Map([['left', 'left'], ['center', 'center'], ['right', 'right']]);
const VERTICAL: ReadonlyMap<string, string> = new Map([['top', 'top'], ['middle', 'center'], ['bottom', 'bottom']]);

/** `<name .../>` for the attributes that are set. */
const tag = (name: string, attrs: Record<string, string | number | undefined>): string => {
  let out = `<${name}`;
  for (const [key, value] of Object.entries(attrs)) if (value !== undefined) out += ` ${key}="${xmlAttr(String(value))}"`;
  return `${out}/>`;
};

/** A font as the style says it: only what it sets (a font with no size or name is the editor's default one). */
export function fontXml(style: SpreadsheetCellStyle): string | undefined {
  let out = '';
  if (typeof style.bold === 'boolean') out += style.bold ? '<b/>' : '<b val="0"/>';
  if (typeof style.italic === 'boolean') out += style.italic ? '<i/>' : '<i val="0"/>';
  if (typeof style.strikethrough === 'boolean') out += style.strikethrough ? '<strike/>' : '<strike val="0"/>';
  if (typeof style.underline === 'boolean') {
    const kind = style.underline && typeof style.underlineStyle === 'string' && UNDERLINE_KINDS.has(style.underlineStyle) ? style.underlineStyle : undefined;
    out += style.underline ? (kind === undefined ? '<u/>' : `<u val="${kind}"/>`) : '<u val="none"/>';
  }
  if (typeof style.fontSize === 'number' && isFontSize(style.fontSize)) out += `<sz val="${style.fontSize}"/>`;
  const color = typeof style.fontColor === 'string' ? toArgb(style.fontColor) : undefined;
  if (color !== undefined) out += `<color rgb="${color}"/>`;
  // (a name is text of the file: one XML cannot hold, or an empty one, is no name)
  if (typeof style.fontFamily === 'string' && style.fontFamily.length > 0 && style.fontFamily.length <= 31 && !NOT_XML.test(style.fontFamily)) out += `<name val="${xmlAttr(style.fontFamily)}"/>`;
  return out === '' ? undefined : `<font>${out}</font>`;
}

/** A fill as the style says it: the pattern with its colours, or a solid fill of the background; `undefined` when it sets none. */
export function fillXml(style: SpreadsheetCellStyle): string | undefined {
  const pattern = typeof style.fillPattern === 'string' && FILL_PATTERNS.has(style.fillPattern) ? style.fillPattern : undefined;
  const patternColor = typeof style.patternColor === 'string' ? toArgb(style.patternColor) : undefined;
  const background = typeof style.backgroundColor === 'string' ? toArgb(style.backgroundColor) : undefined;
  if (pattern !== undefined && patternColor !== undefined) {
    return `<fill><patternFill patternType="${pattern}"><fgColor rgb="${patternColor}"/>${background === undefined ? '' : `<bgColor rgb="${background}"/>`}</patternFill></fill>`;
  }
  return background === undefined ? undefined : `<fill><patternFill patternType="solid"><fgColor rgb="${background}"/><bgColor indexed="64"/></patternFill></fill>`;
}

function sideXml(name: string, side: SpreadsheetBorder | undefined): string {
  if (typeof side !== 'object' || side === null) return `<${name}/>`;
  const style = typeof side.style === 'string' && LINE_STYLES.has(side.style) ? side.style : 'thin';
  const color = typeof side.color === 'string' ? toArgb(side.color) : undefined;
  return color === undefined ? `<${name} style="${style}"/>` : `<${name} style="${style}"><color rgb="${color}"/></${name}>`;
}

/** A border: the four sides in the order of the schema (left, right, top, bottom, diagonal). `undefined` when the style has none. */
export function borderXml(style: SpreadsheetCellStyle): string | undefined {
  const b = style.border;
  if (typeof b !== 'object' || b === null) return undefined;
  return `<border>${sideXml('left', b.left)}${sideXml('right', b.right)}${sideXml('top', b.top)}${sideXml('bottom', b.bottom)}<diagonal/></border>`;
}

/** The border of a differential format: the sides the style sets (in the order of the schema, top and bottom after left and right), `undefined` when it sets none. */
export function dxfBorderXml(style: SpreadsheetCellStyle): string | undefined {
  const b = style.border;
  if (typeof b !== 'object' || b === null) return undefined;
  const sides = (['left', 'right', 'top', 'bottom'] as const).filter((name) => typeof b[name] === 'object' && b[name] !== null).map((name) => sideXml(name, b[name]));
  return sides.length === 0 ? undefined : `<border>${sides.join('')}</border>`;
}

/** The `alignment` element of a style, `undefined` when it sets nothing. A text rotation below zero is written the way the file counts it (91 to 180 turn the text clockwise). */
export function alignmentXml(style: SpreadsheetCellStyle): string | undefined {
  const rotation = typeof style.textRotation === 'number' ? clampRotation(style.textRotation) : undefined;
  const attrs: Record<string, string | number | undefined> = {
    horizontal: typeof style.horizontalAlign === 'string' ? HORIZONTAL.get(style.horizontalAlign) : undefined,
    vertical: typeof style.verticalAlign === 'string' ? VERTICAL.get(style.verticalAlign) : undefined,
    textRotation: rotation === undefined ? undefined : rotation < 0 ? 90 - rotation : rotation,
    wrapText: typeof style.wrapText === 'boolean' ? (style.wrapText ? 1 : 0) : undefined,
    indent: typeof style.indent === 'number' ? clampIndent(style.indent) : undefined,
    shrinkToFit: style.shrinkToFit === true ? 1 : undefined,
  };
  return Object.values(attrs).every((v) => v === undefined) ? undefined : tag('alignment', attrs);
}

/** A differential format (`dxf`): the parts of a style a conditional format or a table style changes, in the order of the schema (font, numFmt, fill, alignment, border). */
export interface DxfStyle {
  style?: SpreadsheetCellStyle;
  numberFormat?: SpreadsheetNumberFormat;
}

/** A cell fill as a `dxf` has it: a solid fill is its colour as both colours (a differential format shows the background one). */
const dxfFill = (fill: string): string => fill.replace(/<fgColor rgb="([^"]*)"\/><bgColor indexed="64"\/>/, '<fgColor rgb="$1"/><bgColor rgb="$1"/>');

export class StyleTable {
  private readonly fonts: string[] = ['<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'];
  private readonly fontIds = new Map<string, number>();
  private readonly fills: string[] = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
  private readonly fillIds = new Map<string, number>();
  private readonly borders: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  private readonly borderIds = new Map<string, number>([['<border><left/><right/><top/><bottom/><diagonal/></border>', 0]]);
  private readonly formats: string[] = [];
  private readonly formatIds = new Map<string, number>();
  private readonly xfs: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  private readonly xfIds = new Map<string, number>();
  private readonly dxfs: string[] = [];
  /** The format of a style object seen before: a million cells that share ten style objects are looked up, not rebuilt. */
  private readonly byStyle = new WeakMap<object, Map<SpreadsheetNumberFormat | undefined, number>>();
  /** Formats the limits kept out: custom number formats past `MAX_NUMBER_FORMATS` and cell formats past `MAX_CELL_FORMATS`. */
  lost = { numberFormats: 0, cellFormats: 0, dxfs: 0 };
  private readonly dxfIds = new Map<string, number>();

  private intern(list: string[], ids: Map<string, number>, xml: string | undefined, first = 0): number {
    if (xml === undefined) return 0;
    let id = ids.get(xml);
    if (id === undefined) {
      id = list.length + first;
      list.push(xml);
      ids.set(xml, id);
    }
    return id;
  }

  /** The id of a number format: a built-in one, or a custom one from 164 up; `undefined` when the code cannot be written (the cell has General). */
  numberFormatId(format: SpreadsheetNumberFormat | undefined): number | undefined {
    const code = typeof format === 'object' && format !== null ? format.code : undefined;
    if (typeof code !== 'string' || code === '') return 0;
    const builtin = BUILTIN_FORMAT_IDS.get(code);
    if (builtin !== undefined) return builtin;
    if (code.length > MAX_FORMAT_CODE || NOT_XML.test(code)) return undefined;
    const known = this.formatIds.get(code);
    if (known !== undefined) return known;
    if (this.formats.length >= MAX_NUMBER_FORMATS) {
      this.lost.numberFormats++;
      return undefined;
    }
    const id = FIRST_CUSTOM_FORMAT + this.formats.length;
    this.formats.push(`<numFmt numFmtId="${id}" formatCode="${xmlAttr(code)}"/>`);
    this.formatIds.set(code, id);
    return id;
  }

  /** The index in `cellXfs` of a cell's format: 0 (the default one) when the style and the number format say nothing. */
  format(style: SpreadsheetCellStyle | undefined, numberFormat: SpreadsheetNumberFormat | undefined): number {
    const object = typeof style === 'object' && style !== null ? style : undefined;
    let known: Map<SpreadsheetNumberFormat | undefined, number> | undefined;
    if (object !== undefined) {
      known = this.byStyle.get(object);
      const hit = known?.get(numberFormat);
      if (hit !== undefined) return hit;
    }
    const index = this.build(object, numberFormat);
    // (a style object is cached by its identity: one that is changed after it was seen would be looked up wrong, and the writer is given the model as a snapshot)
    if (object !== undefined) {
      if (known === undefined) this.byStyle.set(object, (known = new Map()));
      known.set(numberFormat, index);
    }
    return index;
  }

  private build(style: SpreadsheetCellStyle | undefined, numberFormat: SpreadsheetNumberFormat | undefined): number {
    const s = style ?? {};
    const fontXmlText = fontXml(s);
    const fillXmlText = fillXml(s);
    const borderXmlText = borderXml(s);
    const alignment = alignmentXml(s);
    const numFmtId = this.numberFormatId(numberFormat) ?? 0;
    if (fontXmlText === undefined && fillXmlText === undefined && borderXmlText === undefined && alignment === undefined && numFmtId === 0) return 0;
    const fontId = this.intern(this.fonts, this.fontIds, fontXmlText);
    const fillId = this.intern(this.fills, this.fillIds, fillXmlText);
    const borderId = this.intern(this.borders, this.borderIds, borderXmlText);
    const key = `${numFmtId}|${fontId}|${fillId}|${borderId}|${alignment ?? ''}`;
    const known = this.xfIds.get(key);
    if (known !== undefined) return known;
    if (this.xfs.length >= MAX_CELL_FORMATS) {
      this.lost.cellFormats++;
      return 0;
    }
    const apply = `${numFmtId === 0 ? '' : ' applyNumberFormat="1"'}${fontId === 0 ? '' : ' applyFont="1"'}${fillId === 0 ? '' : ' applyFill="1"'}${borderId === 0 ? '' : ' applyBorder="1"'}${alignment === undefined ? '' : ' applyAlignment="1"'}`;
    const head = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"${apply}`;
    const xf = alignment === undefined ? `${head}/>` : `${head}>${alignment}</xf>`;
    const index = this.xfs.length;
    this.xfs.push(xf);
    this.xfIds.set(key, index);
    return index;
  }

  /** The format of a column's or a row's default (`style` and `numberFormat` of a `SpreadsheetDefaultFormat`). */
  defaultFormat(format: SpreadsheetDefaultFormat | undefined): number {
    return typeof format === 'object' && format !== null ? this.format(format.style, format.numberFormat) : 0;
  }

  /**
   * Add a differential format (for a conditional format or a table style) and give its index in `dxfs`. The table is deduplicated: equal formats are one entry. `undefined` when the workbook has `MAX_DXFS` already
   * (counted in `lost.dxfs`), `null` for a format that writes nothing (an empty `dxf` is not written: the rule has no `dxfId`). A border is written with the sides it sets only (a side a differential format does not name is not changed), not with an empty element for each of the others.
   */
  addDxf(dxf: DxfStyle): number | null | undefined {
    const style = dxf.style ?? {};
    const code = dxf.numberFormat?.code;
    const id = this.numberFormatId(dxf.numberFormat);
    const font = fontXml(style);
    const fill = fillXml(style);
    const border = dxfBorderXml(style);
    const alignment = alignmentXml(style);
    let out = '';
    if (font !== undefined) out += font;
    if (id !== undefined && id !== 0 && typeof code === 'string') out += `<numFmt numFmtId="${id}" formatCode="${xmlAttr(code)}"/>`;
    if (fill !== undefined) out += dxfFill(fill);
    if (alignment !== undefined) out += alignment;
    if (border !== undefined) out += border;
    if (out === '') return null;
    const xml = `<dxf>${out}</dxf>`;
    const known = this.dxfIds.get(xml);
    if (known !== undefined) return known;
    if (this.dxfs.length >= MAX_DXFS) {
      this.lost.dxfs++;
      return undefined;
    }
    this.dxfs.push(xml);
    this.dxfIds.set(xml, this.dxfs.length - 1);
    return this.dxfs.length - 1;
  }

  /** The number of cell formats (the default one included). */
  get formatCount(): number {
    return this.xfs.length;
  }

  xml(): string {
    const group = (name: string, items: readonly string[]): string => `<${name} count="${items.length}">${items.join('')}</${name}>`;
    return (
      `${XML_DECLARATION}<styleSheet xmlns="${NS_MAIN}">` +
      (this.formats.length > 0 ? group('numFmts', this.formats) : '') +
      group('fonts', this.fonts) +
      group('fills', this.fills) +
      group('borders', this.borders) +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      group('cellXfs', this.xfs) +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      group('dxfs', this.dxfs) +
      '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
      '</styleSheet>'
    );
  }
}
