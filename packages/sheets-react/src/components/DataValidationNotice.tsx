import { memo, type CSSProperties } from 'react';

/** What the status element looks like with no notice: in the page (so a screen reader's live region is there before the text comes) but not seen, clipped to a pixel; `display: none` would take it out of the accessibility tree. */
const HIDDEN: CSSProperties = { position: 'absolute', width: 1, height: 1, margin: -1, padding: 0, border: 0, overflow: 'hidden', clip: 'rect(0 0 0 0)', whiteSpace: 'nowrap' };

/**
 * Tells (to the eye and, as a polite status, to a screen reader) what a data validation did that the user did not ask for: the cells of a paste that were not written, the rules that were too big to check (S18). The status
 * element is always rendered, empty and visually hidden when there is nothing to tell. The text is the editor's and the file's message: text, never markup. A button clears it.
 */
export const DataValidationNotice = memo(function DataValidationNotice({ text, onDismiss }: { text: string | undefined; onDismiss: () => void }) {
  return (
    <div
      role="status"
      aria-live="polite"
      data-testid="dv-notice"
      style={
        text === undefined
          ? HIDDEN
          : { position: 'absolute', left: 8, bottom: 140, zIndex: 20, maxWidth: 'min(480px, 70%)', padding: '4px 8px', background: '#fef3c7', color: '#92400e', border: '1px solid #f5d98b', borderRadius: 4, fontSize: 12, display: 'flex', gap: 8, alignItems: 'flex-start' }
      }
    >
      <span style={{ overflowWrap: 'anywhere' }}>{text}</span>
      {text !== undefined && (
        <button type="button" aria-label="Dismiss this message" data-testid="dv-notice-dismiss" onClick={onDismiss} style={{ border: 0, background: 'transparent', cursor: 'pointer', color: 'inherit' }}>
          <span aria-hidden="true">×</span>
        </button>
      )}
    </div>
  );
});
