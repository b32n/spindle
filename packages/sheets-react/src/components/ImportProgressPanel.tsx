import { memo, useSyncExternalStore, type CSSProperties } from 'react';
import { describeOpening, type OpeningState, type OpeningStore } from '../importProgress';

/** What the status element looks like with nothing to say: in the page (so a screen reader's live region is there before the text comes) but not seen, clipped to a pixel; `display: none` would take it out of the accessibility tree. */
const HIDDEN: CSSProperties = { position: 'absolute', width: 1, height: 1, margin: -1, padding: 0, border: 0, overflow: 'hidden', clip: 'rect(0 0 0 0)', whiteSpace: 'nowrap' };
const SHOWN: CSSProperties = {
  position: 'absolute',
  left: 8,
  bottom: 100,
  zIndex: 30,
  display: 'flex',
  alignItems: 'center',
  gap: 8,
  maxWidth: 'min(520px, 80%)',
  padding: '6px 10px',
  background: '#eff6ff',
  color: '#1e3a8a',
  border: '1px solid #bfdbfe',
  borderRadius: 4,
  fontSize: 12,
};

/** The panel for one state: the words of it as a polite status, and a button that stops the open (`Cancel`) or dismisses the notice that it was stopped (`Dismiss`). Always the same element, empty and hidden when `state` is `undefined`. */
export const OpeningView = memo(function OpeningView({ state, onCancel, onDismiss }: { state: OpeningState | undefined; onCancel: () => void; onDismiss: () => void }) {
  const cancelled = state?.phase === 'cancelled';
  return (
    <div role="status" aria-live="polite" aria-busy={state !== undefined && !cancelled} data-testid="import-progress" style={state === undefined ? HIDDEN : SHOWN}>
      {state === undefined ? null : (
        <>
          <span data-testid="import-progress-text">{describeOpening(state)}</span>
          {state.phase === 'building' ? null : (
            <button type="button" data-testid={cancelled ? 'import-progress-dismiss' : 'import-progress-cancel'} onClick={cancelled ? onDismiss : onCancel} style={{ fontSize: 12, cursor: 'pointer' }}>
              {cancelled ? 'Dismiss' : 'Cancel'}
            </button>
          )}
        </>
      )}
    </div>
  );
});

/** `OpeningView` for what `store` holds: only this panel is rendered again when the state changes, not the editor around it. */
export const ImportProgressPanel = memo(function ImportProgressPanel({ store, onCancel }: { store: OpeningStore; onCancel: () => void }) {
  const state = useSyncExternalStore(store.subscribe, store.get, store.get);
  return <OpeningView state={state} onCancel={onCancel} onDismiss={() => store.set(undefined)} />;
});
