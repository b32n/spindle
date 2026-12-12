/**
 * @internal The key of the import's internal option that holds the file's cells and the built data whole until the model is made, as the open did before it let them go as it took them.
 * It is the memory benchmark's reference for what the editor shipped: not part of the package's public surface (not exported by the index, not in its types, not documented for hosts).
 * A registered symbol, so the benchmark can reach it from the built package as `Symbol.for('spindle.sheets.import.holdCells')`.
 */
export const HOLD_CELLS: unique symbol = Symbol.for('spindle.sheets.import.holdCells') as never;

/** @internal The options an import takes, with the internal key. */
export type InternalImportOptions = { [HOLD_CELLS]?: boolean };
