import { memo, useId, useRef, useState } from 'react';
import type { PreservedContent } from '@b32nio/spindle-sheets-core';
import { KEPT_IN_PLACE_TEXT, PRESERVED_INTRO, summarizePreserved } from './preservedNotice';

interface Props {
  content: PreservedContent;
  activeSheetId: string;
}

/**
 * The "preserved content" indicator (S15): a button, only when the workbook keeps content the editor neither shows nor edits (drawings, pivot tables,
 * page setup...), that opens a list of it. A real button (Tab, Enter, Space) with `aria-expanded`; the list is a labelled region, Escape closes it and
 * puts the focus back on the button (from the button or from inside the list). When some of the content did not follow rows or columns that were inserted or deleted, the list says which (the lines the export tells).
 */
export const PreservedContentNotice = memo(function PreservedContentNotice({ content, activeSheetId }: Props) {
  const [open, setOpen] = useState(false);
  const button = useRef<HTMLButtonElement | null>(null);
  const panelId = useId();
  const summary = summarizePreserved(content, activeSheetId);
  if (summary === undefined) return null;
  const close = (): void => {
    setOpen(false);
    button.current?.focus();
  };
  return (
    <div
      data-testid="preserved-content"
      // (Escape closes the list wherever the focus is in the notice: on the button that opened it, or inside the list)
      onKeyDown={(e) => {
        if (open && e.key === 'Escape') {
          e.stopPropagation();
          close();
        }
      }}
      style={{ position: 'absolute', right: 8, bottom: 62, zIndex: 20, fontSize: 12, textAlign: 'right' }}
    >
      <button type="button" data-testid="preserved-content-button" ref={button} aria-expanded={open} aria-controls={panelId} onClick={() => setOpen(!open)}>
        {summary.label}
      </button>
      {open && (
        <div
          id={panelId}
          role="region"
          aria-label="Preserved content"
          data-testid="preserved-content-panel"
          tabIndex={-1}
          style={{ marginTop: 4, maxWidth: 360, maxHeight: 240, overflow: 'auto', padding: '6px 10px', background: '#fff', border: '1px solid #dadce0', borderRadius: 4, boxShadow: '0 1px 4px rgba(0,0,0,0.2)', textAlign: 'left' }}
        >
          <p style={{ margin: '0 0 4px' }}>{PRESERVED_INTRO}</p>
          {summary.workbook.length > 0 && (
            <>
              <strong>Workbook</strong>
              <ul data-testid="preserved-workbook" style={{ margin: '2px 0 6px', paddingLeft: 18 }}>
                {summary.workbook.map((text) => (
                  <li key={text}>{text}</li>
                ))}
              </ul>
              {summary.workbookTold.length > 0 && (
                <div role="status" data-testid="preserved-workbook-told" style={{ margin: '0 0 6px', color: '#92400e' }}>
                  <p style={{ margin: 0 }}>{KEPT_IN_PLACE_TEXT}</p>
                  <ul style={{ margin: '2px 0 0', paddingLeft: 18 }}>
                    {summary.workbookTold.map((text, i) => (
                      <li key={`${i}:${text}`}>{text}</li>
                    ))}
                  </ul>
                </div>
              )}
            </>
          )}
          {summary.sheet !== undefined && (
            <>
              <strong>This sheet ({summary.sheet.name})</strong>
              <ul data-testid="preserved-sheet" style={{ margin: '2px 0 6px', paddingLeft: 18 }}>
                {summary.sheet.items.map((text) => (
                  <li key={text}>{text}</li>
                ))}
              </ul>
              {summary.sheet.keptInPlace && (
                <div role="status" data-testid="preserved-in-place" style={{ margin: '0 0 6px', color: '#92400e' }}>
                  <p style={{ margin: 0 }}>{KEPT_IN_PLACE_TEXT}</p>
                  <ul data-testid="preserved-told" style={{ margin: '2px 0 0', paddingLeft: 18 }}>
                    {summary.sheet.told.map((text, i) => (
                      <li key={`${i}:${text}`}>{text}</li>
                    ))}
                  </ul>
                </div>
              )}
            </>
          )}
          {summary.others.length > 0 && (
            <>
              <strong>Other sheets</strong>
              <ul data-testid="preserved-others" style={{ margin: '2px 0 0', paddingLeft: 18 }}>
                {summary.others.map((text) => (
                  <li key={text}>{text}</li>
                ))}
              </ul>
            </>
          )}
          <button type="button" data-testid="preserved-content-close" onClick={close} style={{ marginTop: 4 }}>
            Close
          </button>
        </div>
      )}
    </div>
  );
});
