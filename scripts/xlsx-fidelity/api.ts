import type { LossSnapshot } from '../fidelity-core/types';

/** The import options the harness uses (`recalculateOnLoad`: evaluate every formula the engine can, instead of keeping the file's saved results). */
export interface ImportOptions {
  recalculateOnLoad?: boolean;
}

/** The export option the harness uses: what the export could not write as the model holds it, one message each (`onWarning` of `exportToXlsx`). */
export interface ExportOptions {
  onWarning?: (message: string) => void;
}

/** The slice of a sheets-core `WorkbookImpl` the harness needs. */
export interface WorkbookLike {
  getData(): unknown;
}

/**
 * The editor-level XLSX API, injected so the same harness runs against sheets-core source (Jest) and
 * against its built output (the CLI) without importing either itself.
 */
export interface XlsxEditorApi {
  createWorkbook(): WorkbookLike;
  importFromXlsx(
    bytes: Uint8Array,
    workbook: WorkbookLike,
    options?: ImportOptions
  ): Promise<{ warnings: string[]; loss: LossSnapshot }>;
  exportToXlsx(workbook: WorkbookLike, options?: ExportOptions): Promise<Uint8Array>;
  inspectXlsx(bytes: Uint8Array): Promise<LossSnapshot>;
  /** The names (upper case) of the functions the editor's formula engine has, from its catalogue of functions: what the loss claims read formulas against. */
  functionNames(): ReadonlySet<string>;
}

/** The parts of `@b32nio/spindle-sheets-core` the API is built from. */
export interface SheetsCoreModule {
  WorkbookImpl: new (id: string, name: string) => WorkbookLike;
  importFromXlsx(
    bytes: Uint8Array,
    workbook: never,
    options?: ImportOptions
  ): Promise<{ warnings: string[]; loss: LossSnapshot }>;
  exportToXlsx(workbook: never, options?: ExportOptions): Promise<Uint8Array>;
  inspectXlsx(bytes: Uint8Array, options?: { detail: 'full' }): Promise<LossSnapshot>;
  getAllFunctionDocs(): Array<{ name: string }>;
}

/** Bind the harness to a sheets-core module. `inspectXlsx` is asked for the `full` detail level (every loss id, not only the dialog's). */
export function createApi(core: SheetsCoreModule): XlsxEditorApi {
  return {
    createWorkbook: () => new core.WorkbookImpl('fixture', 'Untitled'),
    importFromXlsx: (bytes, workbook, options) => core.importFromXlsx(bytes, workbook as never, options),
    exportToXlsx: (workbook, options) => core.exportToXlsx(workbook as never, options),
    inspectXlsx: (bytes) => core.inspectXlsx(bytes, { detail: 'full' }),
    functionNames: () => new Set(core.getAllFunctionDocs().map((d) => d.name)),
  };
}

/** The built `@b32nio/spindle-sheets-core` (run `npm run build` first). */
export async function loadBuiltApi(): Promise<XlsxEditorApi> {
  return createApi((await import('@b32nio/spindle-sheets-core')) as unknown as SheetsCoreModule);
}
