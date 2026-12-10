import React, { useEffect, useRef } from 'react';
import { dvChoices, dvOutcome, type DvAsk, type DvChoice, type DvOutcome } from './dvEntry';
import { nextInDialog, rememberFocus } from './dvDropdown';

// The question an entry that a data validation rule does not allow asks (S18): the rule's own title and message as text, and the buttons of its style (`dvChoices`: Stop asks to retry or cancel, a warning asks yes, no or
// cancel, information asks OK or Cancel). A modal alert dialog: the focus is on its first button when it opens, Tab stays among its buttons, Escape is Cancel, and the focus goes back to where it was when it closes.

export interface DataValidationAlertProps {
  ask: DvAsk;
  onOutcome: (outcome: DvOutcome) => void;
}

/** The title and message of an alert as the dialog shows them: text, and a title that is empty is the rule's default. */
export function DataValidationAlert({ ask, onOutcome }: DataValidationAlertProps): React.ReactElement {
  const buttons = dvChoices(ask.style);
  const first = useRef<HTMLButtonElement>(null);
  const root = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const back = rememberFocus(typeof document === 'undefined' ? undefined : (document as unknown as { activeElement: HTMLElement | null }));
    first.current?.focus();
    return back;
  }, []);
  const pick = (choice: DvChoice): void => onOutcome(dvOutcome(choice));
  const onKeyDown = (e: React.KeyboardEvent): void => {
    if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      pick('cancel');
    } else if (e.key === 'Tab') {
      // (the dialog is modal: the focus goes round its buttons)
      const go = nextInDialog(Array.from(root.current?.querySelectorAll('button') ?? []), typeof document === 'undefined' ? null : document.activeElement, e.shiftKey);
      if (go !== undefined) {
        e.preventDefault();
        go.focus();
      }
    }
  };
  return (
    <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.25)', zIndex: 50, display: 'flex', alignItems: 'center', justifyContent: 'center' }} data-testid="dv-alert-backdrop">
      <div
        ref={root}
        role="alertdialog"
        aria-modal="true"
        aria-labelledby="dv-alert-title"
        aria-describedby="dv-alert-message"
        data-testid="dv-alert"
        data-style={ask.style}
        onKeyDown={onKeyDown}
        style={{ background: '#fff', border: '1px solid #888', borderRadius: 4, padding: 16, minWidth: 280, maxWidth: 420, font: '13px sans-serif', color: '#111', boxShadow: '0 4px 16px rgba(0,0,0,0.3)' }}
      >
        <div id="dv-alert-title" style={{ fontWeight: 600, marginBottom: 8, overflowWrap: 'anywhere' }}>
          {ask.title}
        </div>
        <div id="dv-alert-message" style={{ marginBottom: 12, whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>
          {ask.message}
        </div>
        <div style={{ display: 'flex', gap: 8, justifyContent: 'flex-end' }}>
          {buttons.map((b, i) => (
            <button key={b.id} ref={i === 0 ? first : undefined} type="button" data-testid={`dv-alert-${b.id}`} onClick={() => pick(b.id)}>
              {b.label}
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}
