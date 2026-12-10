import { useCallback, useRef, useState } from 'react';
import type { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { MAX_NOTICE_CHARS, judgeTyped, type DvAsk, type DvOutcome } from './dvEntry';

/**
 * The data validation of a typed entry (S18) for the cell editor and the formula bar: `guard` judges an entry, and when a rule asks about it holds the question (`ask`) and the way to go on (`proceed`, to be called
 * again when the answer is to write it); the host writes the entry itself when `guard` says so. `answer` is what the dialog gives back. `notice` is what is told of rules that could not be checked (and of a paste:
 * `tell`), `dismiss` clears it.
 */
export function useDvEntry(workbook: WorkbookImpl): {
  ask: DvAsk | undefined;
  notice: string | undefined;
  /** Whether the entry may be written now: `false` when a rule asks about it (the question is up, and `go` runs if the answer is to write it). */
  guard: (sheetId: string | undefined, row: number, col: number, raw: string, go: () => void, give: () => void, keep: () => void) => boolean;
  answer: (outcome: DvOutcome) => void;
  tell: (text: string | undefined) => void;
} {
  const [ask, setAsk] = useState<DvAsk | undefined>(undefined);
  const [notice, setNotice] = useState<string | undefined>(undefined);
  const pending = useRef<{ go: () => void; give: () => void; keep: () => void } | undefined>(undefined);
  const tell = useCallback((text: string | undefined) => setNotice(text === undefined ? undefined : text.slice(0, MAX_NOTICE_CHARS)), []);
  const guard = useCallback<ReturnType<typeof useDvEntry>['guard']>(
    (sheetId, row, col, raw, go, give, keep) => {
      const decision = judgeTyped(workbook, sheetId, row, col, raw);
      if (decision.action === 'write') {
        tell(decision.told);
        return true;
      }
      pending.current = { go, give, keep };
      setAsk(decision.ask);
      return false;
    },
    [workbook, tell]
  );
  const answer = useCallback((outcome: DvOutcome) => {
    const p = pending.current;
    pending.current = undefined;
    setAsk(undefined);
    if (p === undefined) return;
    if (outcome === 'commit') p.go();
    else if (outcome === 'discard') p.give();
    else p.keep();
  }, []);
  return { ask, notice, guard, answer, tell };
}
