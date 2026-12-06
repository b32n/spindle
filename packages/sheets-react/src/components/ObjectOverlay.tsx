import React from 'react';
import type { Sheet } from '@b32nio/spindle-sheets-core';
import { ImageCache } from './objectImages';
import { cropStyle, drawnAs, placeObjects, type Drawn, type Placed } from './objectLayout';

// The objects of a sheet's drawing over the canvas (S16): pictures drawn read only, everything else a labelled placeholder with the same box. A DOM overlay like the remote selections:
// it takes no pointer events and no focus, so selecting cells and moving with the keyboard are what they were; the labels are text and the alternative text is the file's. The layout is
// `objectLayout.ts` (tested as data); this only turns it into elements. A picture is an `<img>` with a data URL, never markup.

export interface ObjectOverlayProps {
  sheet: Sheet;
  /** The bytes of a kept part by hash. */
  getPart: (hash: string) => Uint8Array | undefined;
  scrollTop: number;
  scrollLeft: number;
  headerWidth: number;
  headerHeight: number;
  width: number;
  height: number;
}

const images = new ImageCache();

function element(p: Placed, drawn: Drawn): React.ReactElement {
  const box: React.CSSProperties = { position: 'absolute', left: p.x, top: p.y, width: p.w, height: p.h, boxSizing: 'border-box', overflow: 'hidden' };
  if (drawn.type === 'image') {
    return (
      <div key={p.object.id} data-testid="grid-object" data-kind="image" style={box}>
        <img alt={drawn.alt} src={drawn.src} draggable={false} style={cropStyle(drawn.crop)} />
      </div>
    );
  }
  return (
    <div
      key={p.object.id}
      data-testid="grid-object"
      data-kind={p.object.kind}
      title={drawn.title === '' ? undefined : drawn.title}
      style={{ ...box, border: '1px dashed #8a8f98', background: 'rgba(240, 242, 245, 0.85)', color: '#4b5059', font: '12px sans-serif', padding: 4 }}
    >
      {drawn.label}
    </div>
  );
}

export function ObjectOverlay({ sheet, getPart, scrollTop, scrollLeft, headerWidth, headerHeight, width, height }: ObjectOverlayProps): React.ReactElement | null {
  const resolved = sheet.getResolvedObjects();
  if (resolved.length === 0) return null;
  const view = { scrollTop, scrollLeft, width: Math.max(0, width - headerWidth), height: Math.max(0, height - headerHeight), frozenRows: sheet.getFrozenRows(), frozenCols: sheet.getFrozenCols() };
  const { placed, omitted } = placeObjects(sheet, resolved, view);
  return (
    <div
      data-testid="grid-objects"
      role="group"
      aria-label="Objects on the sheet"
      style={{ position: 'absolute', top: headerHeight, left: headerWidth, width: view.width, height: view.height, overflow: 'hidden', pointerEvents: 'none', zIndex: 4 }}
    >
      {placed.map((p) => element(p, drawnAs(p.object, getPart, images)))}
      {omitted > 0 && (
        <div role="status" data-testid="grid-objects-omitted" style={{ position: 'absolute', right: 4, bottom: 4, font: '11px sans-serif', background: '#fff', padding: '1px 4px' }}>
          {omitted} more objects in view are not drawn
        </div>
      )}
    </div>
  );
}
