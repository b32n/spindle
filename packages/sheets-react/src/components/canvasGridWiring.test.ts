import { readFileSync } from 'fs';
import { join } from 'path';

// A source-level guard, not a behaviour test: jest here runs in node without a DOM, so CanvasGrid (which draws on a canvas from effects) cannot
// be mounted. The behaviour of the chain is in canvasFormats.test.ts; this fails if CanvasGrid stops handing its result to the renderer, or
// hands it other arguments than the ones that test uses. Comments are stripped before matching, so a call that is commented out does not count.

/** The source without its `//` and `/* *\/` comments (string and template literals are kept whole, so a `//` in a URL is not a comment). */
function stripComments(source: string): string {
  return source.replace(/('(?:[^'\\\n]|\\.)*'|"(?:[^"\\\n]|\\.)*"|`(?:[^`\\]|\\.)*`)|\/\*[\s\S]*?\*\/|\/\/[^\n]*/g, (all, literal) => literal ?? ' ');
}

const squash = (text: string) => text.replace(/\s+/g, ' ').trim();

/** The text between the parenthesis after `open` and its match, whitespace squashed; `undefined` when `open` or the match is missing. */
function callArguments(source: string, open: string): string | undefined {
  const at = source.indexOf(open);
  if (at < 0) return undefined;
  let depth = 0;
  for (let i = at + open.length - 1; i < source.length; i++) {
    if (source[i] === '(') depth++;
    else if (source[i] === ')' && --depth === 0) return squash(source.slice(at + open.length, i));
  }
  return undefined;
}

describe('the helpers of this guard', () => {
  it('strips line and block comments but not the look-alikes inside literals', () => {
    expect(squash(stripComments("a(); // b();\n/* c();\n d(); */ e('//x', \"/*y*/\", `//z`);"))).toBe("a(); e('//x', \"/*y*/\", `//z`);");
  });

  it('reads the arguments of a call over several lines and tolerates nested parentheses', () => {
    expect(callArguments('x(\n  a,\n  f(b, c),\n  d\n)', 'x(')).toBe('a, f(b, c), d');
    expect(callArguments('x(a, (b', 'x(')).toBeUndefined();
    expect(callArguments('y(a)', 'x(')).toBeUndefined();
  });
});

describe('CanvasGrid hands the formats of columns and rows to the renderer', () => {
  const source = stripComments(readFileSync(join(__dirname, 'CanvasGrid.tsx'), 'utf8'));

  it('imports canvasLineFormats and widenedVisibleRange from ./lineFormats', () => {
    expect(source).toMatch(/import\s*\{[^}]*\bcanvasLineFormats\b[^}]*\}\s*from\s*'\.\/lineFormats'/);
    expect(source).toMatch(/import\s*\{[^}]*\bwidenedVisibleRange\b[^}]*\}\s*from\s*'\.\/lineFormats'/);
  });

  it('takes the visible range from the renderer, widened by widenedVisibleRange with the sheet\'s counts, and the frozen counts from the sheet', () => {
    expect(squash(source)).toContain('const { startRow, endRow, startCol, endCol } = widenedVisibleRange(viewport, sheet.rowCount, sheet.colCount);');
    expect(squash(source)).toContain('const viewport = renderer.getViewport();');
    expect(squash(source)).toContain('const frozenRows = sheet.getFrozenRows();');
    expect(squash(source)).toContain('const frozenCols = sheet.getFrozenCols();');
  });

  it('spreads its result, called with the sheet, the visible and the frozen ranges and the pools, into the render state it gives the renderer', () => {
    const state = source.match(/const renderState: RenderState = \{([\s\S]*?)\n\s*\};/);
    expect(state).not.toBeNull();
    expect(callArguments(state![1], '...canvasLineFormats(')).toBe('sheet, { startRow, endRow, startCol, endCol }, { rows: frozenRows, cols: frozenCols }, styles, formatPool');
    expect(source).toMatch(/renderer\.setState\(renderState\)/);
  });

  it('is not satisfied by a commented-out call', () => {
    const commented = stripComments('// const renderState: RenderState = { ...canvasLineFormats(sheet) };\n/* renderer.setState(renderState); */');
    expect(commented).not.toMatch(/canvasLineFormats/);
    expect(commented).not.toMatch(/renderer\.setState/);
  });
});

describe('CanvasGrid draws the objects of the sheet (S16)', () => {
  const source = squash(stripComments(readFileSync(join(__dirname, 'CanvasGrid.tsx'), 'utf8')));

  it('imports ObjectOverlay and hands it the sheet, the workbook (the kept parts are read there), the scroll and the header sizes, after the canvas', () => {
    expect(source).toMatch(/import \{ ObjectOverlay \} from '\.\/ObjectOverlay'/);
    const props = source.match(/<ObjectOverlay ([\s\S]*?)\/>/);
    expect(props).not.toBeNull();
    expect(props![1].trim()).toBe('sheet={sheet} workbook={workbook} scrollTop={scrollTop} scrollLeft={scrollLeft} headerWidth={colWidth} headerHeight={headerHeight} width={width} height={height}');
    expect(source.indexOf('<ObjectOverlay')).toBeGreaterThan(source.indexOf('<canvas'));
  });
});

describe('CanvasGrid hands the painter of the conditional formats to the renderer (S17)', () => {
  const source = squash(stripComments(readFileSync(join(__dirname, 'CanvasGrid.tsx'), 'utf8')));

  it('imports useCfPainter from ./useCfPainter and calls it with the workbook and the sheet, once, before the effects', () => {
    expect(source).toMatch(/import \{ useCfPainter \} from '\.\/useCfPainter'/);
    const calls = source.match(/useCfPainter\(/g) ?? [];
    // (the import is not a call: one call in the component)
    expect(calls).toHaveLength(1);
    expect(source).toContain('const { painter: cfPainter, version: cfVersion } = useCfPainter(workbook, sheet);');
    expect(source.indexOf('= useCfPainter(')).toBeLessThan(source.indexOf('const [commentVersion'));
  });

  it('puts the painter in the render state through sheetViewState, and runs the render effect again when the painter or what it does could have changed (its version)', () => {
    expect(source).toContain('...sheetViewState(sheet, workbook, cfPainter),');
    const deps = source.match(/sheet\.getFilters\(\), cfPainter, cfVersion, \]\);/);
    expect(deps).not.toBeNull();
  });

  it('is not satisfied by a commented-out call', () => {
    const commented = stripComments('// const cfPainter = useCfPainter(workbook, sheet, () => undefined);');
    expect(commented).not.toMatch(/useCfPainter/);
  });
});
