import fs from 'node:fs';
import path from 'node:path';

// WorkbookCanvas.tsx and Toolbar.tsx are not instrumented by Jest: this guards the one-line calls that wire the name manager (its logic is in
// nameManager.ts and NameManagerModal.tsx, tested directly).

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

  it('the name box asks the workbook for the name of the selected block', () => {
    expect(read('FormulaBar.tsx')).toMatch(/const cellReference = nameBoxLabel\(workbook, block, a1Label\);/);
  });

  it('the package exports the dialog and its logic', () => {
    const index = fs.readFileSync(path.join(__dirname, '..', 'index.ts'), 'utf8');
    expect(index).toContain("export * from './components/NameManagerModal'");
    expect(index).toMatch(/nameRows, saveName, removeName/);
  });
});
