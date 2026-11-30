import type { XlsxSheetProperties, XlsxSheetView } from '@b32nio/spindle-shared/export/xlsx';

// ---------------------------------------------------------------------------
// What the editor keeps of a sheet's view and properties (S7): zoom, grid lines, right-to-left and the tab colour. The file names them,
// so each is checked against what ECMA-376 and Excel allow before it is carried further; a value outside that is left out (the sheet
// is then shown at 100%, with grid lines, left to right, without a tab colour) and the caller is told what was left out.
// ---------------------------------------------------------------------------

/** Excel's zoom range, in percent (`zoomScale` is an unsigned integer; Excel shows 10 to 400). */
export const MIN_ZOOM = 10;
export const MAX_ZOOM = 400;

const RGB = /^#[0-9a-f]{6}$/i;

/** A zoom in percent as a whole number in Excel's range, or `undefined` for anything else (NaN, huge, negative, a fraction is rounded). */
export function validZoom(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined;
  const zoom = Math.round(value);
  return zoom >= MIN_ZOOM && zoom <= MAX_ZOOM ? zoom : undefined;
}

export interface SheetViewProps {
  zoom?: number;
  showGridLines?: boolean;
  rtl?: boolean;
  /** `zoomScale` was present and not usable (the value is told to the caller for its warning). */
  badZoom?: number;
}

/**
 * The properties of a sheet's first view (the one Excel opens). `zoomScale` is taken, `zoomScaleNormal` is not (it is the zoom of the
 * normal view when the sheet is shown in page-break preview). A zoom of 100 is the default and is not carried.
 */
export function sheetViewProps(views: readonly XlsxSheetView[]): SheetViewProps {
  const view = views[0];
  const out: SheetViewProps = {};
  if (view === undefined) return out;
  if (view.zoomScale !== undefined) {
    const zoom = validZoom(view.zoomScale);
    if (zoom === undefined) out.badZoom = view.zoomScale;
    else if (zoom !== 100) out.zoom = zoom;
  }
  if (view.showGridLines === false) out.showGridLines = false;
  if (view.rightToLeft === true) out.rtl = true;
  return out;
}

/** The tab colour as `#rrggbb` (lower case) when the reader resolved one, or `undefined` (no colour, `auto`, or one that cannot be read). */
export function tabColorOf(properties: XlsxSheetProperties): string | undefined {
  const resolved = properties.tabColor?.resolved;
  return resolved !== undefined && RGB.test(resolved) ? resolved.toLowerCase() : undefined;
}
