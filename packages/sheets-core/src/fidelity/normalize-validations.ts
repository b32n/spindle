// The data validations of a sheet for the model golden of the XLSX fidelity harness (S18; `scripts/xlsx-fidelity/normalize.ts` calls it): in the order the file gave them, one line (JSON text) a rule, at the cells they are at (ids are
// random), a formula as its text and whether the engine can calculate it, a list typed in as its items; and the attributes of the file's list when the sheet has them. Here, not in the script, so that jest measures it.

type Loose = Record<string, unknown>;
const asArray = (v: unknown): unknown[] => (Array.isArray(v) ? v : []);
const asObj = (v: unknown): Loose => (v && typeof v === 'object' ? (v as Loose) : {});

/** What a sheet's config adds to the golden for its validations (`dataValidations`: lines, `dataValidationSettings`), nothing for a sheet that has none. */
export function normalizeDataValidations(
  config: Loose,
  rowOf: (id: unknown) => number | undefined,
  colOf: (id: unknown) => number | undefined,
  cellAddress: (row: number, col: number) => string
): { dataValidations?: string[]; dataValidationSettings?: unknown } {
  const out: { dataValidations?: string[]; dataValidationSettings?: unknown } = {};
  const formulaJson = (f: unknown): Loose => ({ text: String(asObj(f).text), calculable: asObj(f).ast !== undefined });
  const rules = asArray(config.dvRules);
  if (rules.length > 0) {
    out.dataValidations = rules.map(asObj).map((r) => {
      const line: Loose = {
        ranges: asArray(r.ranges)
          .map(asObj)
          .flatMap((g) => {
            const [r1, c1, r2, c2] = [rowOf(g.startRowId), colOf(g.startColId), rowOf(g.endRowId), colOf(g.endColId)];
            return [r1, c1, r2, c2].some((n) => n === undefined) ? [] : [`${cellAddress(r1 as number, c1 as number)}:${cellAddress(r2 as number, c2 as number)}`];
          })
          .join(' '),
      };
      for (const [key, value] of Object.entries(r)) {
        if (key === 'id' || key === 'ranges') continue;
        // (the anchor is the ids of a cell, which are random: the cell it is at)
        if (key === 'anchor') {
          const [row, col] = [rowOf(asObj(value).rowId), colOf(asObj(value).colId)];
          line.anchor = row === undefined || col === undefined ? 'orphaned' : cellAddress(row, col);
        } else if (key === 'formula1' || key === 'formula2') line[key] = formulaJson(value);
        else line[key] = value;
      }
      return JSON.stringify(line);
    });
  }
  if (config.dvSettings !== undefined) out.dataValidationSettings = config.dvSettings;
  return out;
}
