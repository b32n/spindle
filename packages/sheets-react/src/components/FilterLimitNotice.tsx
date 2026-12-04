import { memo } from 'react';

/** Tells (to the eye and, as a polite status, to a screen reader) that a filter has more rows than the editor checks. Nothing is drawn when there is no notice. */
export const FilterLimitNotice = memo(function FilterLimitNotice({ text }: { text: string | undefined }) {
  return (
    <div
      role="status"
      aria-live="polite"
      data-testid="filter-limit-notice"
      style={
        text === undefined
          ? { display: 'none' }
          : { position: 'absolute', left: 8, bottom: 100, zIndex: 20, maxWidth: 'min(480px, 70%)', padding: '4px 8px', background: '#fef3c7', color: '#92400e', border: '1px solid #f5d98b', borderRadius: 4, fontSize: 12 }
      }
    >
      {text}
    </div>
  );
});
