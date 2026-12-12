import { hasImportLoss, type ImportLossReport } from '@b32nio/spindle-shared';
import { IMPORT_DECLINED, type WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { importWorkbookFile, type ImportAnswer, type SheetsFileImportOptions } from './file-io';
import { openingFromProgress, type OpeningState } from './importProgress';

/** How an Open ended: `opened`, `declined` (the person said no to what the file would lose), `cancelled` (the person stopped it), `failed` (`onError` was told). */
export type OpenOutcome = 'opened' | 'declined' | 'cancelled' | 'failed';

export interface OpenFlow {
  file: File;
  workbook: WorkbookImpl;
  /** What the importer is given besides the file (the limits, the worker...); `signal`, `onProgress` and `replaceSharedWorkbook` are the flow's own. */
  options: Omit<SheetsFileImportOptions, 'signal' | 'onProgress' | 'replaceSharedWorkbook' | 'confirmLoss'>;
  /** Stops the import (the person's Cancel). */
  controller: AbortController;
  /** The question about what the file would lose: `false` declines, `{ delimiter }` accepts a CSV or TSV split at that delimiter. */
  confirm: (file: File, report: ImportLossReport) => Promise<ImportAnswer>;
  /** What the editor tells the person (`undefined`: nothing). */
  show: (state: OpeningState | undefined) => void;
  /** After the workbook was replaced: the editor drops what pointed into the old one, then the host is told. */
  opened: (info: { fileName: string; warnings: string[]; loss: ImportLossReport }) => void;
  failed: (error: Error) => void;
  /** Overridable for tests. */
  load?: typeof importWorkbookFile;
}

/**
 * The editor's Open for a file: read it (in a worker when `options.createWorker` is given), asking what the file would lose (the loss notice: what is kept and what is lost) once the
 * scan is done and before anything is read, and replace the workbook, telling the person where it is. The scan, the read and the build of the model all run off the page's thread or in slices
 * of a few milliseconds (documentation/import-worker.md), so the notice, Cancel and the editor stay alive throughout. A cancel (`controller.abort()`) ends it with the workbook unchanged
 * and is not an error: `failed` is not called. A shared workbook is replaced for everyone, so the report carries the note that says so, and the import carries the confirmation it was just given.
 */
export async function openFile(flow: OpenFlow): Promise<OpenOutcome> {
  const { file, workbook, controller, show } = flow;
  try {
    const inRoom = workbook.getCollabHandle() !== null;
    show({ phase: 'checking', fileName: file.name, cells: 0 });
    const { warnings, loss } = await (flow.load ?? importWorkbookFile)(workbook, file, {
      ...flow.options,
      signal: controller.signal,
      onProgress: (progress) => show(openingFromProgress(file.name, progress)),
      replaceSharedWorkbook: inRoom,
      confirmLoss: async (report) => {
        // the question has its own dialog (nothing of ours is in the way while it is shown, and a decline leaves nothing to say); without one the notice stays as it is, so its button
        // is the same element from the check to the read (a click that lands as it is replaced is lost)
        if (hasImportLoss(report)) show(undefined);
        if (controller.signal.aborted) throw cancelled();
        const answer = await flow.confirm(file, report);
        if (!answer) return false;
        show({ phase: 'reading', fileName: file.name, cells: 0 });
        return answer;
      },
    });
    show(undefined);
    flow.opened({ fileName: file.name, warnings, loss });
    return 'opened';
  } catch (err) {
    if (isDeclined(err)) {
      // (a host may decline a file that loses nothing: the notice would stay)
      show(undefined);
      return 'declined';
    }
    if (isCancelled(err)) {
      show({ phase: 'cancelled', fileName: file.name, cells: 0 });
      return 'cancelled';
    }
    show(undefined);
    flow.failed(err instanceof Error ? err : new Error(String(err)));
    return 'failed';
  }
}

const cancelled = (): Error => Object.assign(new Error('The import was cancelled.'), { name: 'ImportError', code: 'cancelled' });

/** The error `importWorkbookFile` throws when `confirmLoss` says no (an `ImportError` by shape, with `code` `declined`). */
function isDeclined(err: unknown): boolean {
  return err instanceof Error && err.name === 'ImportError' && (err as { code?: unknown }).code === IMPORT_DECLINED;
}

/** An `ImportError` with `code` `cancelled`: what the importer throws for an aborted signal (matched by shape, as the editor does for every `ImportError`: the class is the io package's). */
export function isCancelled(err: unknown): boolean {
  return err instanceof Error && err.name === 'ImportError' && (err as { code?: unknown }).code === 'cancelled';
}
