import { DV_COMPARE_TYPES, DV_TWO_BOUNDS, MAX_DV_BLOCK_RANGES, MAX_DV_MESSAGE, MAX_DV_READ_FORMULA, MAX_DV_TITLE } from './dv-values';
import { MAX_COL, MAX_ROW } from './read/cell-ref';
import { type XmlElement } from './xml';

// ---------------------------------------------------------------------------
// The structural check of what the writer produces for data validations (S18), part of the package validator (`validate-package.ts`). Not a run of the ECMA-376 schema files (none is in the repository): it checks
// what the file format forbids and the editor can get wrong, on top of what the allow-list of the schema (`schema/`, every attribute against its enumeration or range) already checks for every part: the children
// of CT_DataValidations (`dataValidation`s, one to 65,534, their number in `count`), `sqref` (a list of ranges of the sheet, one to `MAX_DV_BLOCK_RANGES`), the children of CT_DataValidation (`formula1` then
// `formula2`, once each), what each type needs (a bound, a source, a formula; a second bound for `between` and `notBetween`) and the limits of a title (32 characters) and of a message (255) and of a formula.
// Clause numbers of the standard are not quoted (the text is not on hand).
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

/** The most `dataValidation` elements CT_DataValidations holds (its `maxOccurs`). */
const MAX_VALIDATIONS = 65_534;

/** The problems of one `dataValidation`, as texts (`part` first). */
function ruleProblems(part: string, rule: XmlElement, problems: string[]): void {
  const sqref = rule.attrs.sqref;
  const tokens = sqref === undefined ? [] : sqref.split(' ');
  if (sqref === undefined || sqref === '' || tokens.length > MAX_DV_BLOCK_RANGES || tokens.some((t) => !isRange(t))) problems.push(`${part}: <dataValidation sqref="${(sqref ?? '').slice(0, 60)}"> is not a list of 1 to ${MAX_DV_BLOCK_RANGES} ranges of the sheet separated by single blanks`);
  const type = rule.attrs.type ?? 'none';
  const names = rule.children.map((c) => c.name);
  const order = names.every((n, i) => (n === 'formula1' && !names.slice(0, i).includes('formula1') && !names.slice(0, i).includes('formula2')) || (n === 'formula2' && !names.slice(0, i).includes('formula2')));
  if (!order) problems.push(`${part}: <dataValidation> has children other than an optional formula1 and then an optional formula2`);
  const [f1, f2] = [rule.children.find((c) => c.name === 'formula1'), rule.children.find((c) => c.name === 'formula2')];
  for (const f of [f1, f2]) if (f !== undefined && (f.text.trim() === '' || f.text.length > MAX_DV_READ_FORMULA)) problems.push(`${part}: <dataValidation> has a formula that is empty or over ${MAX_DV_READ_FORMULA} characters`);
  if ((DV_COMPARE_TYPES.has(type) || type === 'custom' || type === 'list') && f1 === undefined) problems.push(`${part}: <dataValidation type="${type}"> has no formula1`);
  if (DV_COMPARE_TYPES.has(type) && DV_TWO_BOUNDS.has(rule.attrs.operator ?? 'between') && f2 === undefined) problems.push(`${part}: <dataValidation type="${type}" operator="${rule.attrs.operator ?? 'between'}"> has no formula2`);
  if (!DV_COMPARE_TYPES.has(type) && rule.attrs.operator !== undefined) problems.push(`${part}: <dataValidation type="${type}"> has an operator, which only the comparing types have`);
  for (const [attr, max] of [['errorTitle', MAX_DV_TITLE], ['error', MAX_DV_MESSAGE], ['promptTitle', MAX_DV_TITLE], ['prompt', MAX_DV_MESSAGE]] as const) {
    const v = rule.attrs[attr];
    if (v !== undefined && v.length > max) problems.push(`${part}: <dataValidation ${attr}> is over ${max} characters`);
  }
}

/** The problems of the `dataValidations` element of a worksheet (a child of the root, at most one). */
export function checkDataValidations(part: string, root: XmlElement, problems: string[]): void {
  for (const list of root.children) {
    if (list.name !== 'dataValidations') continue;
    const rules = list.children.filter((c) => c.name === 'dataValidation');
    for (const child of list.children) if (child.name !== 'dataValidation') problems.push(`${part}: <dataValidations> has <${child.name}> where only dataValidation is allowed`);
    if (rules.length === 0 || rules.length > MAX_VALIDATIONS) problems.push(`${part}: <dataValidations> has ${rules.length} dataValidation element(s), where the schema allows 1 to ${MAX_VALIDATIONS}`);
    if (list.attrs.count !== String(rules.length)) problems.push(`${part}: <dataValidations count="${(list.attrs.count ?? '').slice(0, 12)}"> but it holds ${rules.length}`);
    for (const rule of rules) ruleProblems(part, rule, problems);
  }
}
