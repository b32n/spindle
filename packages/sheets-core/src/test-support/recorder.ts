// A 2D context that records everything done to it (every call with its arguments, every property set), for the tests that read what a frame draws: through the real renderer, no pixels. Text is measured by a fixed width
// per character so the layout does not depend on a font.

export interface Recorder {
  ctx: CanvasRenderingContext2D;
  /** Every call and every property set, in order: `fillRect(0,0,60,20)`, `fillStyle=#ffffff`. */
  log: string[];
}

const round = (v: unknown): string => (typeof v === 'number' ? String(Math.round(v * 1000) / 1000) : typeof v === 'string' ? JSON.stringify(v) : Array.isArray(v) ? `[${v.map(round).join(',')}]` : String(v));

export function recorder(): Recorder {
  const log: string[] = [];
  const state: Record<string, unknown> = {};
  const ctx = new Proxy(state, {
    get: (t, k: string) => {
      if (k === 'measureText') return (text: string) => ({ width: text.length * 6, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 });
      if (k in t) return t[k];
      return (...args: unknown[]) => {
        log.push(`${k}(${args.map(round).join(',')})`);
        return undefined;
      };
    },
    set: (t, k: string, v) => {
      t[k] = v;
      log.push(`${k}=${round(v).replace(/^"|"$/g, '')}`);
      return true;
    },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, log };
}
