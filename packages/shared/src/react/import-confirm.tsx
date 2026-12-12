import React, { useCallback, useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  describeImportLoss,
  groupImportLoss,
  type ImportLossItem,
  type ImportLossReport,
} from '../export/loss';
import { csvDelimiterName } from '../export/csv/loss';
import type { CsvDelimiter } from '../export/csv/delimiter';

/**
 * What a confirmation answers: `false` cancels, `true` imports, `{ delimiter }` imports a CSV or TSV split at that delimiter
 * (offered by the dialog when the report has a `csv.delimiter` item, and accepted from a host callback).
 */
export type ImportDecision = boolean | { delimiter: CsvDelimiter };

/**
 * How an editor's "Open" reacts to a file whose import would lose something:
 * `'dialog'` (default) asks with the ImportConfirmDialog, `'never'` imports without asking,
 * or pass a function (host UI) that resolves to `true` to import or `false` to cancel (or `{ delimiter }`, for a CSV or TSV: import split at that delimiter).
 * Nothing is asked when the report is empty.
 */
export type ImportConfirmation =
  'dialog' | 'never' | ((report: ImportLossReport, file: File) => ImportDecision | Promise<ImportDecision>);

/** The id of the report item that says the file replaces the shared workbook for everyone in a room (see `withRoomNote` in the sheets core). */
export const ROOM_REPLACED_REPORT_ID = 'xlsx.package.roomReplaced';

/** Whether an Open goes ahead without asking: nothing would be lost, or the mode is `'never'` (which skips the question about what a file loses; it does not skip replacing a shared workbook for everyone). */
export function skipsConfirmation(report: ImportLossReport, mode: ImportConfirmation): boolean {
  return report.items.length === 0 || (mode === 'never' && !report.items.some((i) => i.id === ROOM_REPLACED_REPORT_ID));
}

export interface ImportConfirmDialogProps {
  fileName: string;
  report: ImportLossReport;
  onConfirm: () => void;
  /** Answers the offer of the `csv.delimiter` item (the file seems to use another delimiter): import split at it. Without it the offer is not shown. */
  onUseDelimiter?: (delimiter: CsvDelimiter) => void;
  onCancel: () => void;
}

/**
 * "This file contains things Spindle can't import" — lists the lost features and offers
 * Import anyway / Cancel (Import / Cancel when the report lists only kept items: nothing is lost). Cancel is focused first and Escape cancels, so a stray Enter keeps the open document.
 */
export function ImportConfirmDialog({
  fileName,
  report,
  onConfirm,
  onUseDelimiter,
  onCancel,
}: ImportConfirmDialogProps): React.ReactElement {
  const cancelRef = useRef<HTMLButtonElement>(null);
  const lines = describeImportLoss(report);
  // Grouping only appears once an importer sets a state; a report without states renders exactly as before.
  const grouped = report.items.some((i) => i.state !== undefined);
  // A file opened into a shared workbook replaces it for everyone: the dialog says what happens in the room's own words, then what the file itself loses
  const inRoom = report.items.some((i) => i.id === ROOM_REPLACED_REPORT_ID);
  const ownReport: ImportLossReport = inRoom ? { ...report, items: report.items.filter((i) => i.id !== ROOM_REPLACED_REPORT_ID) } : report;
  const groups = groupImportLoss(ownReport);
  const lineOf = (item: ImportLossItem) => lines[report.items.indexOf(item)];
  const list = (items: ImportLossItem[], testId: string) => (
    <ul
      data-testid={testId}
      style={{ margin: '0 0 16px', paddingLeft: 20, fontSize: 14, color: '#3c4043' }}
    >
      {items.map((item, i) => (
        <li key={`${item.id}:${i}`} style={{ margin: '4px 0' }}>
          {lineOf(item)}
        </li>
      ))}
    </ul>
  );
  // Nothing is lost or approximated (only kept items: stored unchanged and saved back): the dialog says so and the button does not say "anyway"
  const nothingLost = grouped && groups.lost.length === 0 && groups.approximated.length === 0;
  const roomEffects = [
    'The sheets, cells, comments and everything else in the shared workbook now are replaced, for every collaborator, with this file.',
    'Undo cannot bring them back: everyone’s undo history is cleared.',
    'If someone else opens a file at the same moment, only one of the two files stays; the other, and anything edited meanwhile, is replaced.',
  ];
  const offered = onUseDelimiter ? report.items.find((i) => i.id === 'csv.delimiter')?.delimiter : undefined;
  const intro = { margin: '12px 0 8px', fontSize: 14, color: '#3c4043' };

  useEffect(() => {
    cancelRef.current?.focus();
  }, []);
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onCancel();
      }
    };
    document.addEventListener('keydown', onKey, true);
    return () => document.removeEventListener('keydown', onKey, true);
  }, [onCancel]);

  const button: React.CSSProperties = {
    padding: '9px 16px',
    fontSize: 14,
    fontWeight: 500,
    borderRadius: 4,
    cursor: 'pointer',
  };
  return createPortal(
    <div
      style={{
        position: 'fixed',
        inset: 0,
        backgroundColor: 'rgba(0,0,0,0.3)',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        zIndex: 10001,
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="spindle-import-confirm-title"
        aria-describedby="spindle-import-confirm-desc"
        style={{
          background: '#fff',
          borderRadius: 8,
          boxShadow: '0 4px 24px rgba(0,0,0,0.2)',
          width: 520,
          maxWidth: '90vw',
          maxHeight: '90vh',
          overflow: 'auto',
          padding: '20px 24px 24px',
          fontFamily: 'inherit',
          color: '#202124',
        }}
      >
        <h2 id="spindle-import-confirm-title" style={{ margin: 0, fontSize: 18, fontWeight: 500 }}>
          {inRoom ? `Replace the shared workbook with “${fileName}”?` : `Import “${fileName}”?`}
        </h2>
        {grouped ? (
          <div id="spindle-import-confirm-desc">
            {inRoom ? (
              <>
                <p style={intro}>Everyone in this room will see this file instead of the shared workbook:</p>
                <ul data-testid="import-room-list" style={{ margin: '0 0 16px', paddingLeft: 20, fontSize: 14, color: '#3c4043' }}>
                  {roomEffects.map((line) => (
                    <li key={line} style={{ margin: '4px 0' }}>
                      {line}
                    </li>
                  ))}
                </ul>
                {!nothingLost && <p style={intro}>This file contains things that can’t be fully imported:</p>}
                {nothingLost && <p style={intro}>Nothing in this file is lost.</p>}
              </>
            ) : (
              <p style={intro}>
                {nothingLost
                  ? 'Nothing in this file is lost. The current content will be replaced.'
                  : 'This file contains things that can’t be fully imported. The current content will be replaced.'}
              </p>
            )}
            {groups.lost.length > 0 && (
              <>
                <p style={intro}>Will be lost:</p>
                {list(groups.lost, 'import-loss-list')}
              </>
            )}
            {groups.approximated.length > 0 && (
              <>
                <p style={intro}>Imported approximately:</p>
                {list(groups.approximated, 'import-loss-approximated-list')}
              </>
            )}
            {groups.kept.length > 0 && (
              <>
                <p style={intro}>Kept, not editable (saved back unchanged):</p>
                {list(groups.kept, 'import-loss-kept-list')}
              </>
            )}
          </div>
        ) : (
          <>
            <p id="spindle-import-confirm-desc" style={intro}>
              This file contains things that can’t be imported. The current content will be
              replaced, and the following will be lost:
            </p>
            <ul
              data-testid="import-loss-list"
              style={{ margin: '0 0 16px', paddingLeft: 20, fontSize: 14, color: '#3c4043' }}
            >
              {lines.map((line, i) => (
                <li key={report.items[i]?.id ?? i} style={{ margin: '4px 0' }}>
                  {line}
                </li>
              ))}
            </ul>
          </>
        )}
        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
          <button
            ref={cancelRef}
            type="button"
            onClick={onCancel}
            style={{
              ...button,
              color: '#5f6368',
              background: 'transparent',
              border: '1px solid #dadce0',
            }}
          >
            Cancel
          </button>
          {offered && (
            <button
              type="button"
              onClick={() => onUseDelimiter?.(offered)}
              style={{ ...button, color: '#fff', background: '#1a73e8', border: 'none' }}
            >
              Split at {csvDelimiterName(offered)}s
            </button>
          )}
          <button
            type="button"
            onClick={onConfirm}
            style={
              offered
                ? { ...button, color: '#1a73e8', background: 'transparent', border: '1px solid #dadce0' }
                : { ...button, color: '#fff', background: '#1a73e8', border: 'none' }
            }
          >
            {inRoom ? 'Replace the shared workbook' : nothingLost ? 'Import' : 'Import anyway'}
          </button>
        </div>
      </div>
    </div>,
    document.body
  );
}

/**
 * Wires an editor's Open flow to the confirmation policy. `confirm(file, report)` resolves
 * `true` immediately when nothing would be lost (or the mode is `'never'`), otherwise asks via
 * the dialog (render `dialog` somewhere in the tree) or the host callback.
 */
export function useImportConfirm(mode: ImportConfirmation = 'dialog'): {
  confirm: (file: File, report: ImportLossReport) => Promise<boolean>;
  /** Like `confirm`, but the answer may be `{ delimiter }`: a CSV or TSV to import split at that delimiter. */
  decide: (file: File, report: ImportLossReport) => Promise<ImportDecision>;
  dialog: React.ReactElement | null;
} {
  const [pending, setPending] = useState<{
    file: File;
    report: ImportLossReport;
    resolve: (decision: ImportDecision) => void;
  } | null>(null);
  const pendingRef = useRef(pending);
  useEffect(() => {
    pendingRef.current = pending;
  }, [pending]);

  // A dialog still open when the editor unmounts must not leave its Open promise hanging.
  useEffect(() => () => pendingRef.current?.resolve(false), []);

  const decide = useCallback(
    async (file: File, report: ImportLossReport): Promise<ImportDecision> => {
      if (skipsConfirmation(report, mode)) return true;
      if (typeof mode === 'function') return (await mode(report, file)) || false;
      return new Promise<ImportDecision>((resolve) => setPending({ file, report, resolve }));
    },
    [mode]
  );
  const confirm = useCallback(async (file: File, report: ImportLossReport): Promise<boolean> => Boolean(await decide(file, report)), [decide]);

  const settle = (ok: ImportDecision) => {
    pending?.resolve(ok);
    setPending(null);
  };
  const dialog = pending ? (
    <ImportConfirmDialog
      fileName={pending.file.name}
      report={pending.report}
      onConfirm={() => settle(true)}
      onUseDelimiter={(delimiter) => settle({ delimiter })}
      onCancel={() => settle(false)}
    />
  ) : null;
  return { confirm, decide, dialog };
}
