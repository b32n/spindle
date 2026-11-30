import fs from 'node:fs';
import path from 'node:path';

// WorkbookCanvas.tsx and Toolbar.tsx are never mounted under Jest (their lines are instrumented and have no hits, Toolbar's only through static markup;
// CanvasGrid.tsx is not instrumented at all): this reads the source and guards the one-line calls that wire the name manager. Its logic is in
// nameManager.ts and NameManagerModal.tsx, tested directly, and the keyboard path (Ctrl+F3, Escape, the focus back on the grid) by e2e S-NAM-03.

const read = (file: string) => fs.readFileSync(path.join(__dirname, file), 'utf8');

describe('name manager wiring', () => {
  const canvas = read('WorkbookCanvas.tsx');
  const toolbar = read('Toolbar.tsx');

  it('the toolbar has a Name manager button that calls onNameManager, shown only when the prop is given', () => {
    expect(toolbar).toMatch(/onNameManager\?: \(\) => void/);
    expect(toolbar).toMatch(/\{onNameManager && \(\s*<ToolbarButton onClick=\{onNameManager\} tooltip="Name manager">/);
  });

  it('the canvas opens the dialog from the toolbar and from Ctrl+F3 with the selection as the reference, and renders it with the read-only flag', () => {
    expect(canvas).toMatch(/onNameManager=\{\(\) => setNameManager\(\{ reference: referenceForSelection\(workbook, workbook\.getSelection\(\)\) \}\)\}/);
    expect(canvas).toMatch(/case 'f3':[\s\S]{0,200}setNameManager\(\{ reference: referenceForSelection\(workbook, workbook\.getSelection\(\)\) \}\)/);
    expect(canvas).toMatch(/<NameManagerModal workbook=\{workbook\} initialReference=\{nameManager\.reference\} readOnly=\{readOnly\}/);
  });

  it('closing the dialog gives the keyboard back to the grid, by the tested function, in one line', () => {
    expect(canvas).toMatch(/onClose=\{\(\) => \{ setNameManager\(null\); setDimensionVersion\(\(v\) => v \+ 1\); requestAnimationFrame\(\(\) => focusGridCanvas\(canvasGridRef\.current\)\); \}\}/);
    expect(canvas).toContain("import { focusGridCanvas, referenceForSelection } from './nameManager';");
  });

  it('the name box asks the workbook for the name of the selected block', () => {
    expect(read('FormulaBar.tsx')).toMatch(/const cellReference = nameBoxLabel\(workbook, block, a1Label\);/);
  });

  it('the package exports the dialog and its logic', () => {
    const index = fs.readFileSync(path.join(__dirname, '..', 'index.ts'), 'utf8');
    expect(index).toContain("export * from './components/NameManagerModal'");
    expect(index).toMatch(/nameRows, saveName, removeName/);
  });
});
