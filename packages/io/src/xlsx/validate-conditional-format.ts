import { cfRuleProblem } from './cf-check';
import { MAX_CF_BLOCK_RANGES } from './cf-values';
import { MAX_COL, MAX_ROW } from './read/cell-ref';
import { type XmlElement } from './xml';

// ---------------------------------------------------------------------------
// The structural check of what the writer produces for conditional formats (S17), part of the package validator (`validate-package.ts`). Not a run of the ECMA-376 schema files (none is in the repository): it
// checks what the file format forbids and the editor can get wrong, on top of what the allow-list of the schema (`schema/`, every attribute against its enumeration or range) already checks for every part:
// `sqref` (a list of ranges of the sheet, one to `MAX_CF_BLOCK_RANGES`), the children of CT_ConditionalFormatting (`cfRule`s, at least one, then an `extLst`), and each rule against `cfRuleProblem` (the
// children of CT_CfRule, CT_ColorScale, CT_DataBar, CT_IconSet and CT_Cfvo in order and in the counts the schema gives, the number of thresholds of an icon set against the icons of its name, a colour scale's
// colours against its thresholds, what each `type` needs) and its `dxfId` against the styles part's `dxfs`. Clause numbers of the standard are not quoted (the text is not on hand).
// ---------------------------------------------------------------------------

const CELL = /^\$?([A-Z]{1,3})\$?(\d{1,7})$/;

function cell(ref: string): { row: number; col: number } | undefined {
  const m = CELL.exec(ref);
  if (m === null) return undefined;
  let col = 0;
  for (const c of m[1]) col = col * 26 + (c.charCodeAt(0) - 64);
  const row = Number(m[2]);
  return col >= 1 && col <= MAX_COL && row >= 1 && row <= MAX_ROW ? { row, col } : undefined;
}

/** Whether `token` is a cell or a range of the sheet with its corners in order. */
function isRange(token: string): boolean {
  const parts = token.split(':');
  if (parts.length > 2) return false;
  const a = cell(parts[0]);
  const b = parts.length === 2 ? cell(parts[1]) : a;
  return a !== undefined && b !== undefined && a.row <= b.row && a.col <= b.col;
}

/** The problems of the `conditionalFormatting` elements of a worksheet (children of the root, any number of them); `dxfCount` is the number of `dxf` in the styles part. */
export function checkConditionalFormatting(part: string, root: XmlElement, dxfCount: number, problems: string[]): void {
  for (const block of root.children) {
    if (block.name !== 'conditionalFormatting') continue;
    const sqref = block.attrs.sqref;
    const tokens = sqref === undefined ? [] : sqref.split(' ');
    if (sqref === undefined || sqref === '' || tokens.length > MAX_CF_BLOCK_RANGES || tokens.some((t) => !isRange(t))) problems.push(`${part}: <conditionalFormatting sqref="${(sqref ?? '').slice(0, 60)}"> is not a list of 1 to ${MAX_CF_BLOCK_RANGES} ranges of the sheet separated by single blanks`);
    const rules = block.children.filter((c) => c.name === 'cfRule');
    if (rules.length === 0) problems.push(`${part}: <conditionalFormatting> has no cfRule`);
    block.children.forEach((child, i) => {
      if (child.name !== 'cfRule' && !(child.name === 'extLst' && i === block.children.length - 1)) problems.push(`${part}: <conditionalFormatting> has <${child.name}> where only cfRules and a last extLst are allowed`);
    });
    for (const rule of rules) {
      const problem = cfRuleProblem(rule);
      if (problem !== undefined) problems.push(`${part}: ${problem}`);
      const dxfId = rule.attrs.dxfId;
      if (dxfId !== undefined && !(Number(dxfId) < dxfCount)) problems.push(`${part}: cfRule dxfId="${dxfId}" but the styles part has ${dxfCount} differential formats`);
    }
  }
}
