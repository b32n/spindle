import { readFileSync } from 'fs';
import { join } from 'path';

// A source-level guard, not a behaviour test: jest here runs in node without a DOM, so CanvasGrid (which draws on a canvas from effects) cannot
// be mounted. The behaviour of the chain is in canvasFormats.test.ts; this fails if CanvasGrid stops handing its result to the renderer.

describe('CanvasGrid hands the formats of columns and rows to the renderer', () => {
  const source = readFileSync(join(__dirname, 'CanvasGrid.tsx'), 'utf8');

  it('imports canvasLineFormats from ./lineFormats', () => {
    expect(source).toMatch(/import\s*\{[^}]*\bcanvasLineFormats\b[^}]*\}\s*from\s*'\.\/lineFormats'/);
  });

  it('spreads its result, called with the sheet, the visible and frozen ranges and the pools, into the render state it gives the renderer', () => {
    const state = source.match(/const renderState: RenderState = \{([\s\S]*?)\n\s*\};/);
    expect(state).not.toBeNull();
    expect(state![1]).toMatch(/\.\.\.canvasLineFormats\(\s*sheet,\s*\{[^}]*startRow[^}]*endRow[^}]*startCol[^}]*endCol[^}]*\},\s*\{[^}]*frozenRows[^}]*frozenCols[^}]*\},\s*styles,\s*formatPool\s*\)/);
    expect(source).toMatch(/renderer\.setState\(renderState\)/);
  });
});
