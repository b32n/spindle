import React from 'react';
import { opaqueChartDrawing, opaqueLabel, type DeckImpl, type OpaqueElement } from '@b32nio/spindle-slides-core';

/** A part of the deck's opaque store (see `DeckImpl.getOpaquePart`). */
export type OpaqueStorePart = NonNullable<ReturnType<DeckImpl['getOpaquePart']>>;

/**
 * Content from an imported PPTX the editor keeps but cannot draw (chart, SmartArt, OLE object, clip, ink): a labelled
 * placeholder ("Chart: <title> (kept, not editable)") in the element's box, with the clip's poster or the object's
 * preview behind the label when the source had one. It moves, resizes and deletes like any element.
 *
 * A chart whose cached chart part is at hand (`part`) and is one the reader draws (bar, column, line, single-series pie) is
 * drawn read-only as an SVG instead; the element still reports "kept, not editable" and the part is never touched.
 */
export function OpaqueView({ el, part }: { el: OpaqueElement; part?: OpaqueStorePart }): React.ReactElement {
  const label = opaqueLabel(el);
  const chart = el.kind === 'chart' ? opaqueChartDrawing(part, el.w, el.h) : undefined;
  if (chart) {
    return (
      <div
        data-opaque-kind={el.kind}
        data-opaque-chart=""
        data-opaque-note={label}
        style={{ position: 'relative', width: '100%', height: '100%', overflow: 'hidden', userSelect: 'none' }}
      >
        <div style={{ width: '100%', height: '100%' }} dangerouslySetInnerHTML={{ __html: chart.svg }} />
        <span style={{ position: 'absolute', width: 1, height: 1, overflow: 'hidden', clip: 'rect(0 0 0 0)', whiteSpace: 'nowrap' }}>
          {el.alt ? `${label}. ${el.alt}` : label}
        </span>
      </div>
    );
  }
  return (
    <div
      role="img"
      aria-label={el.alt ? `${label}. ${el.alt}` : label}
      data-opaque-kind={el.kind}
      style={{
        position: 'relative',
        width: '100%',
        height: '100%',
        boxSizing: 'border-box',
        overflow: 'hidden',
        border: '1px dashed #9ca3af',
        background: '#f3f4f6',
        color: '#4b5563',
        font: '14px/1.3 system-ui, sans-serif',
        userSelect: 'none',
      }}
    >
      {el.poster ? <img src={el.poster} alt="" draggable={false} style={{ position: 'absolute', inset: 0, width: '100%', height: '100%', objectFit: 'contain', opacity: 0.45 }} /> : null}
      <div style={{ position: 'relative', display: 'flex', alignItems: 'center', justifyContent: 'center', width: '100%', height: '100%', padding: 8, textAlign: 'center' }}>{label}</div>
    </div>
  );
}
