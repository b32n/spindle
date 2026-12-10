import { CF_ICON_SET_SIZES } from './conditional-format';
import { CF_ICON_SPECS, cfIconSpec, drawCfIcon, type CfIconContext } from './cf-icons';

// The shape table of the 17 icon sets and the one function that draws an icon with path commands only.

function recording(): { ctx: CfIconContext; log: string[] } {
  const log: string[] = [];
  const state: Record<string, unknown> = {};
  const ctx = new Proxy(state, {
    get: (t, k: string) => (k in t ? t[k] : (...a: number[]) => log.push(`${k}(${a.map((n) => Math.round(n * 100) / 100).join(',')})`)),
    set: (t, k: string, v) => {
      t[k] = v;
      log.push(`${k}=${String(v)}`);
      return true;
    },
  }) as unknown as CfIconContext;
  return { ctx, log };
}

const COMMANDS = new Set(['beginPath', 'moveTo', 'lineTo', 'arc', 'closePath', 'fill', 'stroke']);
const commandsOf = (log: string[]): string[] => log.filter((l) => !l.includes('=')).map((l) => l.slice(0, l.indexOf('(')));

describe('the table', () => {
  it('has the 17 sets of ST_IconSetType, each with as many icons as it has thresholds', () => {
    expect([...CF_ICON_SPECS.keys()].sort()).toEqual([...CF_ICON_SET_SIZES.keys()].sort());
    for (const [set, size] of CF_ICON_SET_SIZES) expect(CF_ICON_SPECS.get(set as never)).toHaveLength(size);
  });

  it('gives the icon of a set and an index, and nothing for a set or an index it does not have (a name of the prototype is not a set)', () => {
    expect(cfIconSpec('3Arrows', 2)).toEqual({ shape: 'arrowUp', color: '#2ea44f' });
    expect(cfIconSpec('3Arrows', 3)).toBeUndefined();
    expect(cfIconSpec('3Arrows', 1.5)).toBeUndefined();
    expect(cfIconSpec('3Arrows', -1)).toBeUndefined();
    for (const name of ['__proto__', 'constructor', 'toString', 'nope']) expect(cfIconSpec(name, 0)).toBeUndefined();
  });
});

describe('drawCfIcon', () => {
  it.each([...CF_ICON_SPECS].flatMap(([set, list]) => list.map((spec, index) => [set, index, spec] as const)))('%s icon %d is drawn with path commands only, in its own colour', (set, index, spec) => {
    const { ctx, log } = recording();
    drawCfIcon(ctx, set, index, 10, 20, 16);
    const commands = commandsOf(log);
    expect(commands.length).toBeGreaterThan(2);
    for (const c of commands) expect(COMMANDS.has(c)).toBe(true);
    // (the first colour set is the icon's own, except the bars and quarters which first set the colour of their unlit parts)
    const fills = log.filter((l) => l.startsWith('fillStyle='));
    expect(fills.length).toBeGreaterThan(0);
    if (spec.shape === 'bars') expect(fills.slice(1).filter((f) => f === `fillStyle=${spec.color}`)).toHaveLength(spec.level ?? 0);
    else if (spec.shape === 'quarters') expect(fills.includes(`fillStyle=${spec.color}`) || (spec.level ?? 0) === 0).toBe(true);
    else expect(fills[0]).toBe(`fillStyle=${spec.color}`);
    // (every coordinate is in the icon's square, give or take a stroke)
    for (const l of log.filter((x) => /^(moveTo|lineTo)\(/.test(x))) {
      const [x, y] = l.slice(l.indexOf('(') + 1, -1).split(',').map(Number);
      expect(x).toBeGreaterThanOrEqual(10 - 0.01);
      expect(x).toBeLessThanOrEqual(26.01);
      expect(y).toBeGreaterThanOrEqual(20 - 0.01);
      expect(y).toBeLessThanOrEqual(36.01);
    }
  });

  it('draws the arrows turned about their centre: up has its tip on top, right on the right, down at the bottom', () => {
    const tip = (index: number, set = '3Arrows'): number[] => {
      const { ctx, log } = recording();
      drawCfIcon(ctx, set, index, 0, 0, 100);
      const first = log.find((l) => l.startsWith('moveTo('));
      return (first as string).slice(7, -1).split(',').map(Number);
    };
    expect(tip(2)).toEqual([50, 4]);
    expect(tip(1)).toEqual([96, 50]);
    expect(tip(0)).toEqual([50, 96]);
    // (the diagonal arrows are the same turned 45 degrees: the tip of the up-right one is up and to the right of the centre)
    const [x, y] = tip(3, '5Arrows');
    expect(x).toBeGreaterThan(50);
    expect(y).toBeLessThan(50);
  });

  it('draws bars lit up to the level, and quarters filled up to the level (none for level 0, a full circle for 4)', () => {
    const quarters = (index: number): string[] => {
      const { ctx, log } = recording();
      drawCfIcon(ctx, '5Quarters', index, 0, 0, 20);
      return log;
    };
    expect(quarters(0).filter((l) => l.startsWith('arc(')).length).toBe(2);
    expect(quarters(1).filter((l) => l.startsWith('arc(')).length).toBe(3);
    expect(quarters(4).some((l) => l.startsWith('arc(10,10,9,-1.57,4.71)'))).toBe(true);
    const bars = (set: string, index: number): string[] => {
      const { ctx, log } = recording();
      drawCfIcon(ctx, set, index, 0, 0, 20);
      return log.filter((l) => l.startsWith('fillStyle=')).slice(1);
    };
    expect(bars('5Rating', 0)).toEqual(Array(4).fill('fillStyle=#d0d0d0'));
    expect(bars('5Rating', 2).filter((f) => f === 'fillStyle=#4d4d4d')).toHaveLength(2);
    expect(bars('4Rating', 3).filter((f) => f === 'fillStyle=#4d4d4d')).toHaveLength(4);
  });

  it('draws nothing for an icon the table does not have', () => {
    const { ctx, log } = recording();
    drawCfIcon(ctx, '3Stars', 0, 0, 0, 16);
    drawCfIcon(ctx, '3Arrows', 7, 0, 0, 16);
    expect(log).toEqual([]);
  });

  it('draws the small sizes with strokes a pixel wide at the least', () => {
    const { ctx, log } = recording();
    drawCfIcon(ctx, '3Symbols2', 2, 0, 0, 4);
    expect(log.filter((l) => l.startsWith('lineWidth=')).every((l) => Number(l.slice(10)) >= 1)).toBe(true);
  });
});
