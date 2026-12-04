import { memo } from 'react';
import type { CellHyperlink } from '@b32nio/spindle-sheets-core';
import { describeLink, followLabel } from './linkActions';

interface LinkBarProps {
  link: CellHyperlink;
  /** What followed or failed last (told to a screen reader). */
  message: string;
  /** Makes the ids of the bar's text unique on a page that holds two editors (the caller's `useId`). */
  idBase: string;
  onFollow: () => void;
}

/**
 * Where the link of the active cell goes, with its tooltip, and a button that follows it (Alt+Enter does the same from the keyboard). A real
 * button in the page: reachable with Tab, named for a screen reader, and the tooltip is text, not a hover that a keyboard cannot reach.
 */
export const LinkBar = memo(function LinkBar({ link, message, idBase, onFollow }: LinkBarProps) {
  const { target, tooltip } = describeLink(link);
  const tooltipId = `${idBase}-tooltip`;
  return (
    <div
      role="group"
      aria-label="Link of the selected cell"
      data-testid="link-bar"
      style={{
        position: 'absolute',
        left: 8,
        bottom: 62,
        zIndex: 20,
        maxWidth: 'min(480px, 70%)',
        display: 'flex',
        alignItems: 'center',
        gap: 8,
        padding: '4px 8px',
        background: '#fff',
        border: '1px solid #dadce0',
        borderRadius: 4,
        boxShadow: '0 1px 4px rgba(0,0,0,0.2)',
        fontSize: 13,
      }}
    >
      <span id={`${idBase}-target`} title={target} style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
        {target}
      </span>
      {tooltip !== undefined && (
        <span id={tooltipId} data-testid="link-bar-tooltip" style={{ color: '#5f6368' }}>
          {tooltip}
        </span>
      )}
      <button type="button" data-testid="link-bar-follow" aria-label={followLabel(link)} aria-describedby={tooltip === undefined ? undefined : tooltipId} onClick={onFollow}>
        {typeof link === 'object' && 'location' in link ? 'Go' : 'Open'}
      </button>
      <span role="status" aria-live="polite" data-testid="link-bar-message" style={{ color: '#b3261e' }}>
        {message}
      </span>
    </div>
  );
});
