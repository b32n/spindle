import { memo, type CSSProperties } from 'react';

/** What the status element looks like with no notice: in the page (so a screen reader's live region is there before the text comes) but not seen, clipped to a pixel; `display: none` would take it out of the accessibility tree. */
const HIDDEN: CSSProperties = { position: 'absolute', width: 1, height: 1, margin: -1, padding: 0, border: 0, overflow: 'hidden', clip: 'rect(0 0 0 0)', whiteSpace: 'nowrap' };

/** Tells (to the eye and, as a polite status, to a screen reader) that a filter has more rows than the editor checks. The status element is always rendered, empty and visually hidden when there is no notice, so only its text and look change when the limit is hit. */
export const FilterLimitNotice = memo(function FilterLimitNotice({ text }: { text: string | undefined }) {
  return (
    <div
      role="status"
      aria-live="polite"
      data-testid="filter-limit-notice"
      style={
        text === undefined
          ? HIDDEN
          : { position: 'absolute', left: 8, bottom: 100, zIndex: 20, maxWidth: 'min(480px, 70%)', padding: '4px 8px', background: '#fef3c7', color: '#92400e', border: '1px solid #f5d98b', borderRadius: 4, fontSize: 12 }
      }
    >
      {text}
    </div>
  );
});
