// The values a style may hold in a file, as ECMA-376 defines them (18.18 simple types). The reader keeps only what is in range and the
// writer never writes anything else, so a hostile file (or a hostile peer in a shared room) cannot make a styles.xml with a value the file format does not allow.

/** `ST_PatternType`: the 19 names of a pattern fill. */
export const FILL_PATTERNS: ReadonlySet<string> = new Set([
  'none', 'solid', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis',
  'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625',
]);

/** `ST_BorderStyle` without `none`: the thirteen line styles. */
export const LINE_STYLES: ReadonlySet<string> = new Set([
  'thin', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double',
  'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'thick',
]);

/** The underline kinds the editor keeps besides a single one (`ST_UnderlineValues`). */
export const UNDERLINE_KINDS: ReadonlySet<string> = new Set(['double', 'singleAccounting', 'doubleAccounting']);

/** Largest indent (levels) a cell format may have, and the font sizes (points) Excel accepts. */
export const MAX_INDENT = 250;
export const MIN_FONT_SIZE = 1;
export const MAX_FONT_SIZE = 409;

/** An indent as the file may hold it: a whole number of levels from 0 to `MAX_INDENT` (more is cut to the limit, a fraction rounded down, anything that is no number is 0). */
export function clampIndent(value: number): number {
  return Number.isFinite(value) ? Math.min(MAX_INDENT, Math.max(0, Math.floor(value))) : 0;
}

/** Whether a font size is one the file may hold. */
export const isFontSize = (value: number): boolean => Number.isFinite(value) && value >= MIN_FONT_SIZE && value <= MAX_FONT_SIZE;

/** A text rotation in degrees, whole and within -90..90 (a fraction is rounded; `undefined` for what is no number). */
export function clampRotation(value: number): number | undefined {
  return Number.isFinite(value) ? Math.min(90, Math.max(-90, Math.round(value))) : undefined;
}

/** `AARRGGBB` for a `#rgb`, `#rrggbb` or `#aarrggbb` colour (the `#` optional), or `undefined` for any other text: what the file's `rgb` attribute may hold. */
export function toArgb(color: string): string | undefined {
  const m = /^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/.exec(color);
  if (!m) return undefined;
  const hex = m[1].toUpperCase();
  if (hex.length === 8) return hex;
  return `FF${hex.length === 3 ? [...hex].map((c) => c + c).join('') : hex}`;
}
