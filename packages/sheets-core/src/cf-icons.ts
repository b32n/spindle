// The icons of the 17 icon sets of conditional formatting (S17), as vector shapes: a table of what each icon of each set is (a shape and a colour, lowest threshold first) and one function that draws a shape with
// path commands only (`beginPath`, `moveTo`, `lineTo`, `arc`, `closePath`, `fill`, `stroke`; no image, no SVG string, no text), so the canvas draws them sharp at any zoom and a test can read what was drawn.
//
// The set names are ST_IconSetType of ECMA-376 (sml.xsd, the only text of the standard on hand; clause numbers unverified) and the number of icons of a set is the number of thresholds a rule of it has. What each icon
// LOOKS like (which arrow points where, which colour, how a rating or a quarter fills) is the editor's own reading of the sets as spreadsheet programs show them, UNVERIFIED against Excel (D8): the order of the
// icons of a set is from the lowest bucket to the highest (index 0 is the icon of a value below every threshold but the first).

import type { SpreadsheetCfIconSet } from '@b32nio/spindle-shared/export/xlsx';

/** What an icon is drawn as. */
export type CfIconShape =
  | 'arrowUp' | 'arrowUpRight' | 'arrowRight' | 'arrowDownRight' | 'arrowDown'
  | 'flag' | 'circle' | 'circleRim' | 'diamond' | 'triangle'
  | 'circleCross' | 'circleBang' | 'circleCheck' | 'cross' | 'bang' | 'check'
  | 'bars' | 'quarters';

/** One icon: its shape and colour (`#rrggbb`); `level` (0..4) is how many of the four bars of a rating are lit, or how many quarters of a pie are filled. */
export interface CfIconSpec {
  shape: CfIconShape;
  color: string;
  level?: number;
}

const RED = '#e03b3b';
const YELLOW = '#f2c200';
const GREEN = '#2ea44f';
const GRAY = '#8c8c8c';
const DARK_GRAY = '#4d4d4d';
const BLACK = '#000000';
const PINK = '#f4a6a6';

const icons = (shape: CfIconShape, ...colors: string[]): CfIconSpec[] => colors.map((color) => ({ shape, color }));
const arrows = (colors: [string, string, string, string, string], pick: number[]): CfIconSpec[] => {
  const shapes: CfIconShape[] = ['arrowDown', 'arrowDownRight', 'arrowRight', 'arrowUpRight', 'arrowUp'];
  return pick.map((i) => ({ shape: shapes[i], color: colors[i] }));
};
const coloredArrows: [string, string, string, string, string] = [RED, YELLOW, YELLOW, YELLOW, GREEN];
const grayArrows: [string, string, string, string, string] = [GRAY, GRAY, GRAY, GRAY, GRAY];

/** The icons of each set, lowest first (the number of them is the number of thresholds of the set: `CF_ICON_SET_SIZES`). */
export const CF_ICON_SPECS: ReadonlyMap<SpreadsheetCfIconSet, readonly CfIconSpec[]> = new Map<SpreadsheetCfIconSet, readonly CfIconSpec[]>([
  ['3Arrows', arrows(coloredArrows, [0, 2, 4])],
  ['3ArrowsGray', arrows(grayArrows, [0, 2, 4])],
  ['3Flags', icons('flag', RED, YELLOW, GREEN)],
  ['3TrafficLights1', icons('circle', RED, YELLOW, GREEN)],
  ['3TrafficLights2', icons('circleRim', RED, YELLOW, GREEN)],
  ['3Signs', [{ shape: 'diamond', color: RED }, { shape: 'triangle', color: YELLOW }, { shape: 'circle', color: GREEN }]],
  ['3Symbols', [{ shape: 'circleCross', color: RED }, { shape: 'circleBang', color: YELLOW }, { shape: 'circleCheck', color: GREEN }]],
  ['3Symbols2', [{ shape: 'cross', color: RED }, { shape: 'bang', color: YELLOW }, { shape: 'check', color: GREEN }]],
  ['4Arrows', arrows(coloredArrows, [0, 1, 3, 4])],
  ['4ArrowsGray', arrows(grayArrows, [0, 1, 3, 4])],
  ['4RedToBlack', icons('circle', BLACK, GRAY, PINK, RED)],
  ['4Rating', [1, 2, 3, 4].map((level) => ({ shape: 'bars' as const, color: DARK_GRAY, level }))],
  ['4TrafficLights', icons('circle', BLACK, RED, YELLOW, GREEN)],
  ['5Arrows', arrows(coloredArrows, [0, 1, 2, 3, 4])],
  ['5ArrowsGray', arrows(grayArrows, [0, 1, 2, 3, 4])],
  ['5Rating', [0, 1, 2, 3, 4].map((level) => ({ shape: 'bars' as const, color: DARK_GRAY, level }))],
  ['5Quarters', [0, 1, 2, 3, 4].map((level) => ({ shape: 'quarters' as const, color: DARK_GRAY, level }))],
]);

/** The icon of `set` at `index` (0 lowest); `undefined` for a set or an index it does not have. */
export function cfIconSpec(set: string, index: number): CfIconSpec | undefined {
  const list = CF_ICON_SPECS.get(set as SpreadsheetCfIconSet);
  return list === undefined || !Number.isInteger(index) ? undefined : list[index];
}

/** The path commands a canvas has to have for `drawCfIcon` (a 2D context has them; a test has a recorder with them). */
export interface CfIconContext {
  fillStyle: unknown;
  strokeStyle: unknown;
  lineWidth: number;
  beginPath(): void;
  moveTo(x: number, y: number): void;
  lineTo(x: number, y: number): void;
  arc(x: number, y: number, radius: number, start: number, end: number): void;
  closePath(): void;
  fill(): void;
  stroke(): void;
}

/** The points of an arrow pointing up in a unit square (tip first, clockwise), as pairs of x and y. */
const ARROW: readonly number[] = [0.5, 0.04, 0.96, 0.5, 0.68, 0.5, 0.68, 0.96, 0.32, 0.96, 0.32, 0.5, 0.04, 0.5];
const ARROW_ANGLE: Readonly<Record<string, number>> = { arrowUp: 0, arrowUpRight: 45, arrowRight: 90, arrowDownRight: 135, arrowDown: 180 };
const GRAY_OFF = '#d0d0d0';
const WHITE = '#ffffff';
const RIM = '#404040';

function polygon(ctx: CfIconContext, points: readonly number[], x: number, y: number, s: number): void {
  ctx.beginPath();
  ctx.moveTo(x + points[0] * s, y + points[1] * s);
  for (let i = 2; i < points.length; i += 2) ctx.lineTo(x + points[i] * s, y + points[i + 1] * s);
  ctx.closePath();
  ctx.fill();
}

function disc(ctx: CfIconContext, x: number, y: number, s: number, rim: boolean): void {
  ctx.beginPath();
  ctx.arc(x + s / 2, y + s / 2, s * 0.45, 0, Math.PI * 2);
  ctx.closePath();
  ctx.fill();
  if (rim) {
    ctx.strokeStyle = RIM;
    ctx.lineWidth = Math.max(1, s / 12);
    ctx.stroke();
  }
}

/** A line of the white symbol inside a disc, or of a symbol alone (`cross`, `bang`, `check` are strokes of a colour). */
function stroke(ctx: CfIconContext, color: string, width: number, points: readonly number[], x: number, y: number, s: number): void {
  ctx.strokeStyle = color;
  ctx.lineWidth = width;
  ctx.beginPath();
  ctx.moveTo(x + points[0] * s, y + points[1] * s);
  for (let i = 2; i < points.length; i += 2) ctx.lineTo(x + points[i] * s, y + points[i + 1] * s);
  ctx.stroke();
}

/** The dot of an exclamation mark. */
function dot(ctx: CfIconContext, color: string, cx: number, cy: number, r: number): void {
  ctx.fillStyle = color;
  ctx.beginPath();
  ctx.arc(cx, cy, r, 0, Math.PI * 2);
  ctx.closePath();
  ctx.fill();
}

const CROSS = [0.32, 0.32, 0.68, 0.68];
const CROSS_2 = [0.68, 0.32, 0.32, 0.68];
const BANG = [0.5, 0.25, 0.5, 0.56];
const CHECK = [0.28, 0.52, 0.45, 0.68, 0.74, 0.34];

/**
 * Draw the icon of `set` at `index` in the square of side `size` whose top left corner is (`x`, `y`): path commands only. Nothing is drawn for a set or an index the table does not have. The context's fill and
 * stroke styles and line width are left changed (the caller saves and restores what it needs).
 */
export function drawCfIcon(ctx: CfIconContext, set: string, index: number, x: number, y: number, size: number): void {
  const spec = cfIconSpec(set, index);
  if (spec === undefined) return;
  const s = size;
  ctx.fillStyle = spec.color;
  switch (spec.shape) {
    case 'arrowUp':
    case 'arrowUpRight':
    case 'arrowRight':
    case 'arrowDownRight':
    case 'arrowDown': {
      // (the arrow of the unit square turned about its centre)
      const angle = (ARROW_ANGLE[spec.shape] * Math.PI) / 180;
      const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
      const turned: number[] = [];
      for (let i = 0; i < ARROW.length; i += 2) {
        const [dx, dy] = [ARROW[i] - 0.5, ARROW[i + 1] - 0.5];
        turned.push(0.5 + dx * cos - dy * sin, 0.5 + dx * sin + dy * cos);
      }
      polygon(ctx, turned, x, y, s);
      return;
    }
    case 'flag':
      polygon(ctx, [0.22, 0.06, 0.92, 0.3, 0.22, 0.54], x, y, s);
      polygon(ctx, [0.12, 0.06, 0.22, 0.06, 0.22, 0.94, 0.12, 0.94], x, y, s);
      return;
    case 'circle':
      disc(ctx, x, y, s, false);
      return;
    case 'circleRim':
      disc(ctx, x, y, s, true);
      return;
    case 'diamond':
      polygon(ctx, [0.5, 0.04, 0.96, 0.5, 0.5, 0.96, 0.04, 0.5], x, y, s);
      return;
    case 'triangle':
      polygon(ctx, [0.5, 0.08, 0.96, 0.92, 0.04, 0.92], x, y, s);
      return;
    case 'circleCross':
      disc(ctx, x, y, s, false);
      stroke(ctx, WHITE, Math.max(1, s / 8), CROSS, x, y, s);
      stroke(ctx, WHITE, Math.max(1, s / 8), CROSS_2, x, y, s);
      return;
    case 'circleBang':
      disc(ctx, x, y, s, false);
      stroke(ctx, WHITE, Math.max(1, s / 8), BANG, x, y, s);
      dot(ctx, WHITE, x + s * 0.5, y + s * 0.7, Math.max(0.5, s / 16));
      return;
    case 'circleCheck':
      disc(ctx, x, y, s, false);
      stroke(ctx, WHITE, Math.max(1, s / 8), CHECK, x, y, s);
      return;
    case 'cross':
      stroke(ctx, spec.color, Math.max(1.5, s / 5), [0.2, 0.2, 0.8, 0.8], x, y, s);
      stroke(ctx, spec.color, Math.max(1.5, s / 5), [0.8, 0.2, 0.2, 0.8], x, y, s);
      return;
    case 'bang':
      stroke(ctx, spec.color, Math.max(1.5, s / 5), [0.5, 0.1, 0.5, 0.6], x, y, s);
      dot(ctx, spec.color, x + s * 0.5, y + s * 0.84, Math.max(1, s / 9));
      return;
    case 'check':
      stroke(ctx, spec.color, Math.max(1.5, s / 5), [0.12, 0.54, 0.4, 0.84, 0.9, 0.18], x, y, s);
      return;
    case 'bars': {
      // (four bars, each taller than the one before; the lit ones are the icon's colour, the others light gray)
      for (let i = 0; i < 4; i++) {
        ctx.fillStyle = i < (spec.level as number) ? spec.color : GRAY_OFF;
        const left = 0.08 + i * 0.23;
        const top = 0.9 - (i + 1) * 0.2;
        polygon(ctx, [left, top, left + 0.17, top, left + 0.17, 0.92, left, 0.92], x, y, s);
      }
      return;
    }
    case 'quarters': {
      // (an empty circle in white (`WHITE`, not the light gray of the bars) with the filled quarters of a pie in the icon's colour, from twelve o'clock clockwise, and the circle's rim in the icon's colour)
      const [cx, cy, r] = [x + s / 2, y + s / 2, s * 0.45];
      ctx.fillStyle = WHITE;
      ctx.beginPath();
      ctx.arc(cx, cy, r, 0, Math.PI * 2);
      ctx.closePath();
      ctx.fill();
      const level = spec.level as number;
      if (level > 0) {
        ctx.fillStyle = spec.color;
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.lineTo(cx, cy - r);
        ctx.arc(cx, cy, r, -Math.PI / 2, -Math.PI / 2 + (level * Math.PI) / 2);
        ctx.closePath();
        ctx.fill();
      }
      ctx.strokeStyle = spec.color;
      ctx.lineWidth = Math.max(1, s / 12);
      ctx.beginPath();
      ctx.arc(cx, cy, r, 0, Math.PI * 2);
      ctx.closePath();
      ctx.stroke();
    }
  }
}
