import { readFileSync } from 'fs';
import { join } from 'path';

// A source-level guard, not a behaviour test (jest here runs in node without a DOM, so CanvasGrid and WorkbookCanvas cannot be mounted): the behaviour of every piece is in dvEntry.test.ts,
// dvDropdown.test.ts, dataValidationOverlay.test.tsx and useDvEntry.test.tsx. This fails if the grid stops judging the text of a paste, stops mounting the dropdown, or the canvas stops asking before it writes a
// typed entry. Comments are stripped before matching, so a call that is commented out does not count.

function stripComments(source: string): string {
  return source.replace(/('(?:[^'\\\n]|\\.)*'|"(?:[^"\\\n]|\\.)*"|`(?:[^`\\]|\\.)*`)|\/\*[\s\S]*?\*\/|\/\/[^\n]*/g, (all, literal) => literal ?? ' ');
}
const squash = (text: string): string => text.replace(/\s+/g, ' ').trim();
const read = (file: string): string => squash(stripComments(readFileSync(join(__dirname, file), 'utf8')));

describe('CanvasGrid judges a paste of text and mounts the dropdown', () => {
  const grid = read('CanvasGrid.tsx');

  it('imports the overlay and judgePasted, and takes the two callbacks', () => {
    expect(grid).toMatch(/import \{ DataValidationOverlay \} from '\.\/DataValidationOverlay'/);
    expect(grid).toMatch(/import \{ judgePasted \} from '\.\/dvEntry'/);
    expect(grid).toContain('onPickListValue?: (cell: CellPosition, text: string) => void;');
    expect(grid).toContain('onNotice?: (text: string | undefined) => void;');
  });

  it('writes the cells of a paste from outside the grid that the validation allows, and tells what it left out; a paste of cells copied inside the grid and a fill are not judged', () => {
    expect(grid).toContain('const judged = judgePasted(workbook, undefined, wanted);');
    expect(grid).toContain('for (const { row: targetRow, col: targetCol, raw: value } of judged.allowed) {');
    expect(grid).toContain('onNotice?.(judged.notice);');
    // (the internal paste and the fill do not go through it)
    const internal = grid.slice(grid.indexOf('const pasteInternalClipboard'), grid.indexOf('const handlePaste'));
    expect(internal).not.toContain('judgePasted');
    const from = grid.indexOf('const fillLine');
    expect(from).toBeGreaterThan(0);
    expect(grid.slice(from, grid.indexOf('setIsFilling(false);', from))).not.toContain('judgePasted');
  });

  it('mounts the overlay over the canvas with the active cell, whether the editor is open, read only, the pick callback and the scroll and the size of the box', () => {
    const at = grid.indexOf('<DataValidationOverlay');
    expect(at).toBeGreaterThan(grid.indexOf('<ObjectOverlay'));
    const element = grid.slice(at, grid.indexOf('/>', at) + 2);
    for (const prop of ['workbook={workbook}', 'sheet={sheet}', 'activeCell={activeCell ?? null}', 'readOnly={readOnly}', 'onPick={(cell, text) => onPickListValue?.(cell, text)}', 'scrollTop={scrollTop}', 'scrollLeft={scrollLeft}', 'headerWidth={colWidth}', 'headerHeight={headerHeight}', 'width={width}', 'height={height}']) {
      expect(element).toContain(prop);
    }
    expect(element).toContain('editing={externalEditingCell !== undefined && externalEditingCell !== null}');
  });
});

describe('WorkbookCanvas asks before it writes an entry the validation does not allow', () => {
  const canvas = read('WorkbookCanvas.tsx');

  it('uses the entry hook, and commits through the guard: the editor stays open until the question is answered, and the answer to write comes back as a validated commit', () => {
    expect(canvas).toContain('const dvEntry = useDvEntry(workbook);');
    expect(canvas).toContain('const retry = (): void => commitEdit(valueToCommit, moveToNextCell, true);');
    expect(canvas).toContain('if (validated !== true && !dvEntry.guard(targetSheetId, currentEditingCell.row, currentEditingCell.col, valueToCommit, retry, cancelEdit, () => undefined)) return;');
    // (the guard comes before the write)
    expect(canvas.indexOf('dvEntry.guard(targetSheetId')).toBeLessThan(canvas.indexOf('applyCellInput(targetSheetId, currentEditingCell.row'));
  });

  it('judges what the formula bar gives, and writes it when it is allowed or the answer is yes', () => {
    expect(canvas).toContain('if (dvEntry.guard(undefined, activeCell.row, activeCell.col, formula, () => { write(); showCell(); }, showCell, () => undefined)) write();');
    // (the bar shows the cell again after a question: a new key for the bar)
    expect(canvas).toContain('<FormulaBar key={formulaBarEpoch}');
  });

  it('writes a value chosen from the list as a typed entry (text that starts with = is the text), hands the grid the notice callback, and shows the question and the notice', () => {
    expect(canvas).toContain('onPickListValue={(cell, text) => { writePicked(workbook, (row, col, raw) => applyCellInput(undefined, row, col, raw), cell, text); setDimensionVersion((v) => v + 1); }}');
    expect(canvas).toContain('onNotice={dvEntry.tell}');
    expect(canvas).toContain('<DataValidationNotice text={dvEntry.notice} onDismiss={() => dvEntry.tell(undefined)} />');
    expect(canvas).toContain('{dvEntry.ask !== undefined && <DataValidationAlert ask={dvEntry.ask} onOutcome={dvEntry.answer} />}');
  });
});
