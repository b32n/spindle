// Main Canvas Renderer - Coordinates all sub-renderers

import type {
  CanvasRendererConfig,
  RenderState,
  Viewport,
  CellPosition,
  DirtyRegion,
  CanvasTheme,
  Rect,
} from './types';
import { DEFAULT_THEME } from './types';
import type { Cell, CellStyle, CellFormat } from '../types';
import type { CfPaint } from '../cf-eval';
import { cfStyleOf } from '../cf-style';
import { TextRenderer } from './text-renderer';
import { GridRenderer } from './grid-renderer';
import { CellRenderer } from './cell-renderer';
import { HeaderRenderer } from './header-renderer';
import { SelectionRenderer } from './selection-renderer';
import { HitTester } from './hit-testing';
import {
  calculateFreezeDimensions,
  type FreezeRegion,
  type FreezeDimensions
} from '../features/freeze';

/** The passes a frame paints the cells in: all backgrounds, (grid lines), all content, all borders. */
type CellPass = 'fill' | 'content' | 'borders';

/** Items a pool keeps beyond twice the largest region of a frame before it is cut back, and how many such frames in a row it takes. */
const ITEM_POOL_SLACK = 256;
const ITEM_POOL_IDLE_FRAMES = 60;
// With more merged regions than this in view the bounds come from one offset table per axis (a bounds lookup walks the sheet from its origin)
const MERGE_OFFSETS_MIN = 4;
// ... and only when the merges end within the largest sheet there is (a table is as long as the last row), else each lookup walks as before
const MERGE_OFFSETS_MAX_INDEX = 1 << 20;

/** How much of a pool the frames used lately (the pool itself is a plain array of items). */
interface PoolUse {
  /** The most items one region of this frame used. */
  peak: number;
  /** The frames in a row that used less than half of the pool, and the most they used. */
  idle: number;
  idlePeak: number;
}

/** A visible cell resolved for the passes of a frame. */
interface PaintItem {
  key: string;
  cell: Cell | undefined;
  bounds: Rect;
  style: CellStyle | undefined;
  format: CellFormat | undefined;
  editing: boolean;
  /** What the sheet's conditional formats do to the cell (S17), when anything does. */
  cf: CfPaint | undefined;
  /** The style of the cell with its conditional format laid over it, kept for the item to reuse (nothing is allocated for a frame). */
  scratch: CellStyle | undefined;
}

/** Inputs for the shared visible-range computation. */
interface VisibleRangeParams {
  scrollTop: number;
  scrollLeft: number;
  width: number;
  height: number;
  headerWidth: number;
  headerHeight: number;
  frozenWidth: number;
  frozenHeight: number;
  frozenRows: number;
  frozenCols: number;
  rowCount: number;
  colCount: number;
  rowHeights: Map<number, number>;
  colWidths: Map<number, number>;
  defaultRowHeight: number;
  defaultColWidth: number;
  hiddenRows: Set<number>;
  hiddenCols: Set<number>;
}

/**
 * Single source of truth for the visible cell range. Both the render path
 * (calculateVisibleRange) and the cell-load path (calculateVisibleRangeForDimensions)
 * delegate here so the window that is loaded exactly matches the window that is
 * drawn — divergence between the two used to leave visible cells blank because
 * one path skipped hidden/frozen rows and the other did not.
 */
export function computeVisibleRange(
  p: VisibleRangeParams
): { startRow: number; endRow: number; startCol: number; endCol: number } {
  // Visible rows (skip hidden; frozen rows don't scroll so start past them)
  let y = 0;
  let startRow = p.frozenRows;
  while (y < p.scrollTop && startRow < p.rowCount) {
    if (!p.hiddenRows.has(startRow)) y += p.rowHeights.get(startRow) ?? p.defaultRowHeight;
    startRow++;
  }
  if (startRow > p.frozenRows) startRow--; // include partially visible row

  let endRow = startRow;
  const visibleHeight = p.height - p.headerHeight - p.frozenHeight;
  while (y < p.scrollTop + visibleHeight && endRow < p.rowCount) {
    if (!p.hiddenRows.has(endRow)) y += p.rowHeights.get(endRow) ?? p.defaultRowHeight;
    endRow++;
  }
  endRow = Math.min(endRow + 1, p.rowCount); // include partially visible row

  // Visible columns (skip hidden; frozen cols don't scroll)
  let x = 0;
  let startCol = p.frozenCols;
  while (x < p.scrollLeft && startCol < p.colCount) {
    if (!p.hiddenCols.has(startCol)) x += p.colWidths.get(startCol) ?? p.defaultColWidth;
    startCol++;
  }
  if (startCol > p.frozenCols) startCol--; // include partially visible column

  let endCol = startCol;
  const visibleWidth = p.width - p.headerWidth - p.frozenWidth;
  while (x < p.scrollLeft + visibleWidth && endCol < p.colCount) {
    if (!p.hiddenCols.has(endCol)) x += p.colWidths.get(endCol) ?? p.defaultColWidth;
    endCol++;
  }
  endCol = Math.min(endCol + 1, p.colCount); // include partially visible column

  return { startRow, endRow, startCol, endCol };
}

/**
 * Main canvas renderer that coordinates all rendering operations
 */
export class CanvasRenderer {
  private canvas: HTMLCanvasElement;
  private ctx: CanvasRenderingContext2D;
  private devicePixelRatio: number;
  
  // Configuration
  private defaultRowHeight: number;
  private defaultColWidth: number;
  private headerHeight: number;
  private headerWidth: number;
  private theme: CanvasTheme;
  
  // Viewport state
  private viewport: Viewport;
  
  // Current render state
  private renderState: RenderState | null = null;
  // Cells covered by a merged region ("row:col"), rebuilt each frame. Used to
  // skip them in the cell loop — the merged-region pass draws them instead.
  private mergedCellSet: Set<string> = new Set();

  // Sub-renderers
  private textRenderer: TextRenderer;
  private gridRenderer: GridRenderer;
  private cellRenderer: CellRenderer;
  private headerRenderer: HeaderRenderer;
  private selectionRenderer: SelectionRenderer;
  
  // Hit tester
  private hitTester: HitTester;
  
  // Dirty tracking
  private isDirty: boolean = true;
  private dirtyRegions: DirtyRegion[] = [];
  
  // Animation frame handle
  private animationFrameId: number | null = null;
  
  // Freeze panes state
  private freezeDimensions: FreezeDimensions = { frozenWidth: 0, frozenHeight: 0 };
  // Visible cells and visible merged regions of the region being painted, reused from frame to frame (they grow to the largest viewport and shrink
  // when it shrinks drastically; the references to cells and styles are cleared after each region)
  private paintItems: PaintItem[] = [];
  private mergedItems: PaintItem[] = [];
  private cellUse: PoolUse = { peak: 0, idle: 0, idlePeak: 0 };
  private mergedUse: PoolUse = { peak: 0, idle: 0, idlePeak: 0 };
  private frozenRows: number = 0;
  private frozenCols: number = 0;
  // A frame is being painted (a request to paint again made inside it, by the conditional format painter that ran out of time, is kept for the end of the frame, which clears the dirty flag)
  private painting = false;
  private paintAgain = false;
  // The bounds a cell's text is drawn in when an icon is at its left (reused)
  private textBounds: Rect = { x: 0, y: 0, width: 0, height: 0 };
  
  constructor(config: CanvasRendererConfig) {
    this.canvas = config.canvas;
    const ctx = this.canvas.getContext('2d');
    if (!ctx) {
      throw new Error('Failed to get 2D context from canvas');
    }
    this.ctx = ctx;
    
    this.devicePixelRatio = config.devicePixelRatio ?? window.devicePixelRatio ?? 1;
    this.defaultRowHeight = config.defaultRowHeight;
    this.defaultColWidth = config.defaultColWidth;
    this.headerHeight = config.headerHeight;
    this.headerWidth = config.headerWidth;
    this.theme = { ...DEFAULT_THEME, ...config.theme };
    
    // Initialize viewport
    this.viewport = {
      scrollTop: 0,
      scrollLeft: 0,
      width: this.canvas.width / this.devicePixelRatio,
      height: this.canvas.height / this.devicePixelRatio,
      startRow: 0,
      endRow: 0,
      startCol: 0,
      endCol: 0,
    };
    
    // Initialize sub-renderers
    this.textRenderer = new TextRenderer(this.theme);
    this.gridRenderer = new GridRenderer(this.theme);
    this.cellRenderer = new CellRenderer(this.theme, this.textRenderer);
    this.headerRenderer = new HeaderRenderer(this.theme);
    this.selectionRenderer = new SelectionRenderer(this.theme);
    
    // Initialize hit tester
    this.hitTester = new HitTester(
      this.headerWidth,
      this.headerHeight,
      this.defaultRowHeight,
      this.defaultColWidth
    );
    
    // Set up canvas for high DPI
    this.setupCanvas();
  }
  
  /**
   * Set up canvas for high DPI displays
   */
  private setupCanvas(): void {
    const { width, height } = this.canvas.getBoundingClientRect();
    
    // Set actual size in memory (scaled for device pixel ratio)
    this.canvas.width = width * this.devicePixelRatio;
    this.canvas.height = height * this.devicePixelRatio;
    
    // Scale the context to match device pixel ratio
    this.ctx.scale(this.devicePixelRatio, this.devicePixelRatio);
    
    // Update viewport dimensions
    this.viewport.width = width;
    this.viewport.height = height;
  }
  
  /**
   * Draw at `ratio` canvas pixels per CSS pixel (default: the device's). A sheet shown at a zoom above 100% is scaled up by the page, so the
   * backing store is made that much larger to keep the text sharp. Call `resize` after it to apply it.
   */
  setPixelRatio(ratio: number): void {
    if (Number.isFinite(ratio) && ratio > 0) this.devicePixelRatio = ratio;
  }

  /**
   * Resize the canvas
   */
  resize(width: number, height: number): void {
    this.canvas.style.width = `${width}px`;
    this.canvas.style.height = `${height}px`;
    this.canvas.width = width * this.devicePixelRatio;
    this.canvas.height = height * this.devicePixelRatio;
    
    this.ctx.scale(this.devicePixelRatio, this.devicePixelRatio);
    
    this.viewport.width = width;
    this.viewport.height = height;
    
    this.invalidate();
  }
  
  /**
   * Set the viewport scroll position
   */
  setViewport(scrollTop: number, scrollLeft: number): void {
    if (this.viewport.scrollTop === scrollTop && this.viewport.scrollLeft === scrollLeft) {
      return;
    }
    
    this.viewport.scrollTop = scrollTop;
    this.viewport.scrollLeft = scrollLeft;
    
    // Update hit tester
    this.hitTester.setScroll(scrollTop, scrollLeft);
    
    // Recalculate visible range if we have render state
    if (this.renderState) {
      this.calculateVisibleRange(this.renderState);
    }
    
    this.invalidate();
  }
  
  /**
   * Calculate the visible range based on current viewport and optionally provided dimensions.
   * This can be called before setState to get an accurate viewport for cell loading.
   */
  calculateVisibleRangeForDimensions(
    rowCount: number,
    colCount: number,
    rowHeights?: Map<number, number>,
    colWidths?: Map<number, number>,
    hiddenRows?: Set<number>,
    hiddenCols?: Set<number>,
    frozenRows: number = 0,
    frozenCols: number = 0
  ): void {
    const rh = rowHeights ?? new Map<number, number>();
    const cw = colWidths ?? new Map<number, number>();
    const hr = hiddenRows ?? new Set<number>();
    const hc = hiddenCols ?? new Set<number>();
    // Freeze offsets must match the render path, otherwise the loaded window
    // shifts relative to the drawn one.
    const freeze = calculateFreezeDimensions(
      frozenRows,
      frozenCols,
      rh,
      cw,
      this.defaultRowHeight,
      this.defaultColWidth,
      hr,
      hc
    );
    const r = computeVisibleRange({
      scrollTop: this.viewport.scrollTop,
      scrollLeft: this.viewport.scrollLeft,
      width: this.viewport.width,
      height: this.viewport.height,
      headerWidth: this.headerWidth,
      headerHeight: this.headerHeight,
      frozenWidth: freeze.frozenWidth,
      frozenHeight: freeze.frozenHeight,
      frozenRows,
      frozenCols,
      rowCount,
      colCount,
      rowHeights: rh,
      colWidths: cw,
      defaultRowHeight: this.defaultRowHeight,
      defaultColWidth: this.defaultColWidth,
      hiddenRows: hr,
      hiddenCols: hc,
    });
    this.viewport.startRow = r.startRow;
    this.viewport.endRow = r.endRow;
    this.viewport.startCol = r.startCol;
    this.viewport.endCol = r.endCol;
  }
  
  /**
   * Update the render state
   */
  setState(state: RenderState): void {
    this.renderState = state;
    
    // Calculate freeze dimensions
    this.frozenRows = state.frozenRows ?? 0;
    this.frozenCols = state.frozenCols ?? 0;
    this.freezeDimensions = calculateFreezeDimensions(
      this.frozenRows,
      this.frozenCols,
      state.rowHeights,
      state.colWidths,
      this.defaultRowHeight,
      this.defaultColWidth,
      state.hiddenRows,
      state.hiddenCols
    );
    
    // Update hit tester with row/col dimensions, hidden rows/cols, and freeze config
    this.hitTester.setDimensions(
      state.rowHeights,
      state.colWidths,
      this.defaultRowHeight,
      this.defaultColWidth,
      state.rowCount,
      state.colCount,
      state.hiddenRows,
      state.hiddenCols
    );
    
    // Update hit tester with freeze config
    this.hitTester.setFreezeConfig(
      this.frozenRows,
      this.frozenCols,
      this.freezeDimensions.frozenWidth,
      this.freezeDimensions.frozenHeight
    );
    
    // Calculate visible range immediately so getViewport() returns correct values
    this.calculateVisibleRange(state);
    
    this.invalidate();
  }
  
  /**
   * Mark the canvas as needing redraw. An invalidate while a frame is painted is not lost and not painted at once: it is queued (`paintAgain`) and the frame ends with one more invalidate, so a callback that is
   * called from inside a frame (the conditional format painter's `onInvalidate`) may ask for a repaint; a caller must NOT invalidate unconditionally from such a callback (each frame would queue the next one, and the
   * canvas would paint for ever): the painter asks once for a frame, and only when cells were left out of it.
   */
  invalidate(region?: DirtyRegion): void {
    if (this.painting) {
      this.paintAgain = true;
      return;
    }
    this.isDirty = true;
    if (region) {
      this.dirtyRegions.push(region);
    } else {
      this.dirtyRegions = [{ type: 'all' }];
    }
    
    // Schedule a render on the next animation frame
    if (this.animationFrameId === null) {
      this.animationFrameId = requestAnimationFrame(() => {
        this.animationFrameId = null;
        this.render();
      });
    }
  }
  
  /**
   * Force an immediate render
   */
  renderNow(): void {
    if (this.animationFrameId !== null) {
      cancelAnimationFrame(this.animationFrameId);
      this.animationFrameId = null;
    }
    this.render();
  }
  
  /**
   * Main render method
   */
  private render(): void {
    if (!this.isDirty) {
      return;
    }

    if (!this.renderState) {
      return;
    }
    
    const state = this.renderState;
    const { frozenWidth, frozenHeight } = this.freezeDimensions;
    const hasFrozenRows = this.frozenRows > 0;
    const hasFrozenCols = this.frozenCols > 0;
    this.painting = true;
    try {
      // (a new frame for the conditional formats: their budgets are filled again)
      state.conditional?.begin();

      // Calculate visible range
      this.calculateVisibleRange(state);

      // Rebuild the covered-cell lookup for this frame, for the cells a region can show only
      // (the frozen ones and the visible range): a merge of a million rows costs what its visible part costs.
      this.mergedCellSet.clear();
      if (state.mergedRegions) {
        // [from, to) pairs: the frozen indexes, then the visible range
        const rowSpans = [0, this.frozenRows, this.viewport.startRow, this.viewport.endRow];
        const colSpans = [0, this.frozenCols, this.viewport.startCol, this.viewport.endCol];
        for (const region of state.mergedRegions) {
          for (let i = 0; i < 4; i += 2) {
            const firstRow = Math.max(region.startRow, rowSpans[i]);
            const lastRow = Math.min(region.endRow, rowSpans[i + 1] - 1);
            if (firstRow > lastRow) continue;
            for (let j = 0; j < 4; j += 2) {
              const firstCol = Math.max(region.startCol, colSpans[j]);
              const lastCol = Math.min(region.endCol, colSpans[j + 1] - 1);
              for (let r = firstRow; r <= lastRow; r++) {
                for (let c = firstCol; c <= lastCol; c++) this.mergedCellSet.add(`${r}:${c}`);
              }
            }
          }
        }
      }
    
      // Clear the canvas
      this.ctx.clearRect(0, 0, this.viewport.width, this.viewport.height);
    
      // Save context state
      this.ctx.save();
    
      // Render in order (back to front):
      // For freeze panes, we render 4 regions in order:
      // 1. Main scrollable area (scrolls both ways)
      // 2. Left frozen column area (scrolls vertically only)
      // 3. Top frozen row area (scrolls horizontally only)
      // 4. Top-left corner (never scrolls)
    
      // --- MAIN SCROLLABLE AREA ---
      this.renderRegion(state, 'main');
    
      // --- LEFT FROZEN AREA (if frozen cols exist) ---
      if (hasFrozenCols) {
        this.renderRegion(state, 'left');
      }
    
      // --- TOP FROZEN AREA (if frozen rows exist) ---
      if (hasFrozenRows) {
        this.renderRegion(state, 'top');
      }
    
      // --- TOP-LEFT FROZEN CORNER (if both frozen rows and cols exist) ---
      if (hasFrozenRows && hasFrozenCols) {
        this.renderRegion(state, 'top-left');
      }
    
      // --- FREEZE DIVIDER LINES ---
      if (hasFrozenRows || hasFrozenCols) {
        this.renderFreezeDividers(frozenWidth, frozenHeight);
      }
    
      // --- HEADERS ---
      this.renderHeaders(state);
    
      // --- CORNER CELL ---
      this.renderCornerCell();
    
      // Restore context state
      this.ctx.restore();
    
      // Reset dirty state
      this.isDirty = false;
      this.dirtyRegions = [];
      this.trimItems();
    } finally {
      this.painting = false;
    }
    if (this.paintAgain) {
      this.paintAgain = false;
      this.invalidate();
    }
  }
  
  /**
   * Render a specific freeze region (cells, grid lines, selection)
   */
  private renderRegion(state: RenderState, region: FreezeRegion): void {
    const { frozenWidth, frozenHeight } = this.freezeDimensions;
    const { scrollTop, scrollLeft, width, height } = this.viewport;
    
    // Calculate clip rect based on region
    let clipX: number, clipY: number, clipW: number, clipH: number;
    let effectiveScrollTop: number, effectiveScrollLeft: number;
    let startRow: number, endRow: number, startCol: number, endCol: number;
    
    switch (region) {
      case 'top-left':
        // Never scrolls, shows frozen rows and cols
        clipX = this.headerWidth;
        clipY = this.headerHeight;
        clipW = frozenWidth;
        clipH = frozenHeight;
        effectiveScrollTop = 0;
        effectiveScrollLeft = 0;
        startRow = 0;
        endRow = this.frozenRows;
        startCol = 0;
        endCol = this.frozenCols;
        break;
        
      case 'top':
        // Scrolls horizontally only, shows frozen rows
        clipX = this.headerWidth + frozenWidth;
        clipY = this.headerHeight;
        clipW = width - this.headerWidth - frozenWidth;
        clipH = frozenHeight;
        effectiveScrollTop = 0;
        effectiveScrollLeft = scrollLeft;
        startRow = 0;
        endRow = this.frozenRows;
        startCol = this.viewport.startCol;
        endCol = this.viewport.endCol;
        // Ensure we don't render frozen cols in this region
        if (startCol < this.frozenCols) startCol = this.frozenCols;
        break;
        
      case 'left':
        // Scrolls vertically only, shows frozen cols
        clipX = this.headerWidth;
        clipY = this.headerHeight + frozenHeight;
        clipW = frozenWidth;
        clipH = height - this.headerHeight - frozenHeight;
        effectiveScrollTop = scrollTop;
        effectiveScrollLeft = 0;
        startRow = this.viewport.startRow;
        endRow = this.viewport.endRow;
        startCol = 0;
        endCol = this.frozenCols;
        // Ensure we don't render frozen rows in this region
        if (startRow < this.frozenRows) startRow = this.frozenRows;
        break;
        
      case 'main':
      default:
        // Scrolls both ways
        clipX = this.headerWidth + frozenWidth;
        clipY = this.headerHeight + frozenHeight;
        clipW = width - this.headerWidth - frozenWidth;
        clipH = height - this.headerHeight - frozenHeight;
        effectiveScrollTop = scrollTop;
        effectiveScrollLeft = scrollLeft;
        startRow = this.viewport.startRow;
        endRow = this.viewport.endRow;
        startCol = this.viewport.startCol;
        endCol = this.viewport.endCol;
        // Ensure we don't render frozen rows/cols in main region
        if (startRow < this.frozenRows) startRow = this.frozenRows;
        if (startCol < this.frozenCols) startCol = this.frozenCols;
        break;
    }
    
    // Skip if clip region is invalid
    if (clipW <= 0 || clipH <= 0) return;
    
    // Render cells, grid lines, and selection for this region
    this.ctx.save();
    this.ctx.beginPath();
    this.ctx.rect(clipX, clipY, clipW, clipH);
    this.ctx.clip();
    
    // Passes: all backgrounds, then the grid lines, then the content, then ALL
    // borders, so that no neighbouring fill or grid line covers part of a border
    // (a thick border straddles the edge shared by two cells).
    const count = this.collectCells(state, startRow, endRow, startCol, endCol, effectiveScrollTop, effectiveScrollLeft, region);
    const merged = this.collectMerged(state, startRow, endRow, startCol, endCol);
    this.paintCells(this.paintItems, state, 'fill', count);
    
    this.renderGridLinesInRegion(
      state,
      startRow, endRow, startCol, endCol,
      effectiveScrollTop, effectiveScrollLeft,
      region
    );

    // Merged regions go on top of the grid lines (their background covers interior lines).
    this.paintCells(this.mergedItems, state, 'fill', merged);
    this.paintCells(this.paintItems, state, 'content', count);
    this.paintCells(this.mergedItems, state, 'content', merged);
    this.paintCells(this.paintItems, state, 'borders', count);
    this.paintCells(this.mergedItems, state, 'borders', merged);
    this.releaseItems(count, merged);

    // Render selection
    this.renderSelectionInRegion(
      state,
      effectiveScrollTop, effectiveScrollLeft,
      region
    );
    
    this.ctx.restore();
  }
  
  /**
   * Render freeze divider lines
   */
  private renderFreezeDividers(frozenWidth: number, frozenHeight: number): void {
    const { width, height } = this.viewport;
    
    this.ctx.save();
    this.ctx.strokeStyle = this.theme.freezeDividerColor;
    this.ctx.lineWidth = this.theme.freezeDividerWidth;
    
    // Vertical divider (after frozen columns)
    if (this.frozenCols > 0 && frozenWidth > 0) {
      const dividerX = this.headerWidth + frozenWidth;
      this.ctx.beginPath();
      this.ctx.moveTo(dividerX, this.headerHeight);
      this.ctx.lineTo(dividerX, height);
      this.ctx.stroke();
      
      // Add subtle shadow
      this.ctx.fillStyle = this.theme.freezeShadowColor;
      this.ctx.fillRect(dividerX, this.headerHeight, 4, height - this.headerHeight);
    }
    
    // Horizontal divider (after frozen rows)
    if (this.frozenRows > 0 && frozenHeight > 0) {
      const dividerY = this.headerHeight + frozenHeight;
      this.ctx.beginPath();
      this.ctx.moveTo(this.headerWidth, dividerY);
      this.ctx.lineTo(width, dividerY);
      this.ctx.stroke();
      
      // Add subtle shadow
      this.ctx.fillStyle = this.theme.freezeShadowColor;
      this.ctx.fillRect(this.headerWidth, dividerY, width - this.headerWidth, 4);
    }
    
    this.ctx.restore();
  }
  
  /**
   * Calculate which rows and columns are visible
   */
  private calculateVisibleRange(state: RenderState): void {
    const r = computeVisibleRange({
      scrollTop: this.viewport.scrollTop,
      scrollLeft: this.viewport.scrollLeft,
      width: this.viewport.width,
      height: this.viewport.height,
      headerWidth: this.headerWidth,
      headerHeight: this.headerHeight,
      frozenWidth: this.freezeDimensions.frozenWidth,
      frozenHeight: this.freezeDimensions.frozenHeight,
      frozenRows: this.frozenRows,
      frozenCols: this.frozenCols,
      rowCount: state.rowCount,
      colCount: state.colCount,
      rowHeights: state.rowHeights,
      colWidths: state.colWidths,
      defaultRowHeight: this.defaultRowHeight,
      defaultColWidth: this.defaultColWidth,
      hiddenRows: state.hiddenRows ?? new Set<number>(),
      hiddenCols: state.hiddenCols ?? new Set<number>(),
    });
    this.viewport.startRow = r.startRow;
    this.viewport.endRow = r.endRow;
    this.viewport.startCol = r.startCol;
    this.viewport.endCol = r.endCol;
  }
  
  /**
   * Resolve the visible cells of a region (position, cell, style, format) into the reused
   * `paintItems` pool, in painting order, and return how many there are. The passes of the
   * frame then walk the pool instead of resolving every cell again.
   */
  private collectCells(
    state: RenderState,
    startRow: number,
    endRow: number,
    startCol: number,
    endCol: number,
    effectiveScrollTop: number,
    effectiveScrollLeft: number,
    region: FreezeRegion
  ): number {
    let count = 0;
    const hiddenRows = state.hiddenRows ?? new Set<number>();
    const hiddenCols = state.hiddenCols ?? new Set<number>();
    const { frozenWidth, frozenHeight } = this.freezeDimensions;
    
    // Calculate starting Y position based on region
    let startY: number;
    if (region === 'top-left' || region === 'top') {
      // Frozen rows - start at header
      startY = this.headerHeight;
      for (let r = 0; r < startRow; r++) {
        if (!hiddenRows.has(r)) {
          startY += state.rowHeights.get(r) ?? this.defaultRowHeight;
        }
      }
    } else {
      // Non-frozen rows - account for frozen area and scroll
      startY = this.headerHeight + frozenHeight;
      for (let r = this.frozenRows; r < startRow; r++) {
        if (!hiddenRows.has(r)) {
          startY += state.rowHeights.get(r) ?? this.defaultRowHeight;
        }
      }
      startY -= effectiveScrollTop;
    }
    
    // Calculate starting X position based on region
    let startX: number;
    if (region === 'top-left' || region === 'left') {
      // Frozen cols - start at header
      startX = this.headerWidth;
      for (let c = 0; c < startCol; c++) {
        if (!hiddenCols.has(c)) {
          startX += state.colWidths.get(c) ?? this.defaultColWidth;
        }
      }
    } else {
      // Non-frozen cols - account for frozen area and scroll
      startX = this.headerWidth + frozenWidth;
      for (let c = this.frozenCols; c < startCol; c++) {
        if (!hiddenCols.has(c)) {
          startX += state.colWidths.get(c) ?? this.defaultColWidth;
        }
      }
      startX -= effectiveScrollLeft;
    }
    
    // Render visible cells (skip hidden and filtered rows/cols)
    let y = startY;
    for (let row = startRow; row < endRow; row++) {
      // Skip hidden rows
      if (hiddenRows.has(row)) continue;
      // Skip filtered rows (only show rows that pass all filters)
      if (state.filteredRows && !state.filteredRows.has(row)) continue;
      
      const rowHeight = state.rowHeights.get(row) ?? this.defaultRowHeight;
      let x = startX;
      
      for (let col = startCol; col < endCol; col++) {
        // Skip hidden columns
        if (hiddenCols.has(col)) continue;
        
        const colWidth = state.colWidths.get(col) ?? this.defaultColWidth;
        const cellKey = `${row}:${col}`;

        // Cells inside a merged region are drawn by the merged-region pass.
        if (this.mergedCellSet.has(cellKey)) {
          x += colWidth;
          continue;
        }

        const cell = state.cells.get(cellKey);
        // an empty cell shows the default format of its row, or else of its column (a filled one has its own style)
        const style = cell?.styleId
          ? state.styles.get(cell.styleId)
          : cell === undefined
            ? (state.rowFormats?.get(row) ?? state.colFormats?.get(col))?.style
            : undefined;
        const format = cell?.formatId ? state.formats.get(cell.formatId) : undefined;

        // The editing cell shows only an empty background (no content, no borders)
        const isEditing = state.editingCell?.row === row && state.editingCell?.col === col;
        let item = this.paintItems[count];
        if (!item) {
          item = { key: cellKey, cell, bounds: { x, y, width: colWidth, height: rowHeight }, style: undefined, format, editing: isEditing, cf: undefined, scratch: undefined };
          this.paintItems.push(item);
        } else {
          item.key = cellKey;
          item.cell = cell;
          item.bounds.x = x;
          item.bounds.y = y;
          item.bounds.width = colWidth;
          item.bounds.height = rowHeight;
          item.format = format;
          item.editing = isEditing;
        }
        item.style = isEditing ? undefined : style;
        item.cf = undefined;
        // the conditional formats of the sheet (the editing cell shows none): one undefined check when it has none
        if (state.conditional !== undefined && !isEditing) this.applyConditional(item, state.conditional.resolve(row, col, cell));
        count++;

        x += colWidth;
      }
      
      y += rowHeight;
    }
    return count;
  }

  /** Lay what the conditional formats do to a cell over the item: its style (the cell's own style under the rule's fields, in the item's own object), its number format and what it has to draw. Nothing when they do nothing. */
  private applyConditional(item: PaintItem, cf: CfPaint | undefined): void {
    if (cf === undefined) return;
    item.cf = cf;
    if (cf.style !== undefined || cf.fill !== undefined) item.style = cfStyleOf((item.scratch ??= {}), item.style, cf);
    if (cf.format !== undefined) item.format = cf.format;
  }

  /** One pass over the first `count` collected items (cells or merged regions) of the region. */
  private paintCells(items: PaintItem[], state: RenderState, pass: CellPass, count: number): void {
    for (let i = 0; i < count; i++) {
      const item = items[i];
      this.paintCell(state, pass, item.key, item.cell, item.bounds, item.style, item.format, item.editing, item.cf);
    }
  }
  
  /**
   * Resolve the merged regions that overlap the visible index range of a region (the union
   * bounds and the anchor cell's cell, style and format) into the reused `mergedItems` pool
   * and return how many there are. Merges outside the range are rejected by an index test
   * before any bounds are computed, so a sheet with thousands of merges costs only the scan.
   * They are drawn on top of the grid lines inside each freeze region's clip (a merge that
   * crosses the freeze line is resolved in each region and clipped by it).
   */
  private collectMerged(state: RenderState, startRow: number, endRow: number, startCol: number, endCol: number): number {
    const regions = state.mergedRegions;
    if (!regions || regions.length === 0) return 0;

    let visible = 0;
    let lastRow = 0;
    let lastCol = 0;
    for (const region of regions) {
      if (region.startRow >= endRow || region.endRow < startRow || region.startCol >= endCol || region.endCol < startCol) continue;
      visible++;
      if (region.endRow > lastRow) lastRow = region.endRow;
      if (region.endCol > lastCol) lastCol = region.endCol;
    }
    const offsets = visible > MERGE_OFFSETS_MIN && lastRow < MERGE_OFFSETS_MAX_INDEX && lastCol < MERGE_OFFSETS_MAX_INDEX ? this.mergeOffsets(state, lastRow, lastCol) : undefined;

    let count = 0;
    for (const region of regions) {
      if (region.startRow >= endRow || region.endRow < startRow || region.startCol >= endCol || region.endCol < startCol) continue;
      const tl = offsets ? this.offsetBounds(state, offsets, region.startRow, region.startCol) : this.getCellBounds(region.startRow, region.startCol);
      const br = offsets ? this.offsetBounds(state, offsets, region.endRow, region.endCol) : this.getCellBounds(region.endRow, region.endCol);
      if (!tl || !br) continue;

      const width = br.x + br.width - tl.x;
      const height = br.y + br.height - tl.y;
      if (width <= 0 || height <= 0) continue;

      const cellKey = `${region.startRow}:${region.startCol}`;
      const cell = state.cells.get(cellKey);
      const isEditing =
        state.editingCell?.row === region.startRow &&
        state.editingCell?.col === region.startCol;

      let item = this.mergedItems[count];
      if (!item) {
        item = { key: cellKey, cell, bounds: { x: tl.x, y: tl.y, width, height }, style: undefined, format: undefined, editing: isEditing, cf: undefined, scratch: undefined };
        this.mergedItems.push(item);
      } else {
        item.key = cellKey;
        item.cell = cell;
        item.bounds.x = tl.x;
        item.bounds.y = tl.y;
        item.bounds.width = width;
        item.bounds.height = height;
        item.editing = isEditing;
      }
      item.style = !isEditing && cell?.styleId ? state.styles.get(cell.styleId) : undefined;
      item.format = cell?.formatId ? state.formats.get(cell.formatId) : undefined;
      item.cf = undefined;
      // (a merged region has the conditional format of its anchor cell)
      if (state.conditional !== undefined && !isEditing) this.applyConditional(item, state.conditional.resolve(region.startRow, region.startCol, cell));
      count++;
    }
    return count;
  }

  /** The offset of each row and column up to `lastRow` and `lastCol` (see `axisOffsets`), for the bounds of many merged regions. */
  private mergeOffsets(state: RenderState, lastRow: number, lastCol: number): { rows: Float64Array; cols: Float64Array } {
    const { frozenWidth, frozenHeight } = this.freezeDimensions;
    return {
      rows: this.axisOffsets(lastRow, this.frozenRows, this.headerHeight, this.headerHeight + frozenHeight, state.rowHeights, this.defaultRowHeight, state.hiddenRows),
      cols: this.axisOffsets(lastCol, this.frozenCols, this.headerWidth, this.headerWidth + frozenWidth, state.colWidths, this.defaultColWidth, state.hiddenCols),
    };
  }

  /**
   * Where each index of one axis starts before the scroll is subtracted: the frozen indexes from `origin`, the others from
   * `scrolledOrigin` (summed in the order `getCellBounds` sums them, hidden ones adding nothing), so that one pass replaces a walk per lookup.
   */
  private axisOffsets(last: number, frozen: number, origin: number, scrolledOrigin: number, sizes: Map<number, number>, defaultSize: number, hidden: Set<number> | undefined): Float64Array {
    const out = new Float64Array(last + 1);
    let at = origin;
    for (let i = 0; i <= last; i++) {
      if (i === frozen) at = scrolledOrigin;
      out[i] = at;
      if (!hidden?.has(i)) at += sizes.get(i) ?? defaultSize;
    }
    return out;
  }

  /** What `getCellBounds` returns for a cell, from the offset tables of the frame. */
  private offsetBounds(state: RenderState, offsets: { rows: Float64Array; cols: Float64Array }, row: number, col: number): Rect | null {
    if (state.hiddenRows?.has(row) || state.hiddenCols?.has(col)) return null;
    const { scrollTop, scrollLeft } = this.viewport;
    return {
      x: offsets.cols[col] - (col < this.frozenCols ? 0 : scrollLeft),
      y: offsets.rows[row] - (row < this.frozenRows ? 0 : scrollTop),
      width: state.colWidths.get(col) ?? this.defaultColWidth,
      height: state.rowHeights.get(row) ?? this.defaultRowHeight,
    };
  }

  /**
   * After a region: drop the references the pools hold to cells, styles and formats of this
   * frame, and remember how many items were used so the pools can shrink at the end of the frame.
   */
  private releaseItems(count: number, merged: number): void {
    for (let i = 0; i < count; i++) {
      const item = this.paintItems[i];
      item.cell = item.style = item.format = item.cf = undefined;
    }
    for (let i = 0; i < merged; i++) {
      const item = this.mergedItems[i];
      item.cell = item.style = item.format = item.cf = undefined;
    }
    if (count > this.cellUse.peak) this.cellUse.peak = count;
    if (merged > this.mergedUse.peak) this.mergedUse.peak = merged;
  }

  /**
   * At the end of a frame: a pool that has been more than twice the largest region (plus a slack) for a
   * second's worth of frames in a row is cut back to the most those frames used. A single small frame
   * does not shrink it (it would be reallocated by the next one).
   */
  private trimItems(): void {
    this.trimPool(this.paintItems, this.cellUse);
    this.trimPool(this.mergedItems, this.mergedUse);
  }

  private trimPool(pool: PaintItem[], use: PoolUse): void {
    if (pool.length > 2 * use.peak + ITEM_POOL_SLACK) {
      use.idle++;
      if (use.peak > use.idlePeak) use.idlePeak = use.peak;
      if (use.idle >= ITEM_POOL_IDLE_FRAMES) {
        pool.length = use.idlePeak;
        use.idle = 0;
        use.idlePeak = 0;
      }
    } else {
      use.idle = 0;
      use.idlePeak = 0;
    }
    use.peak = 0;
  }

  /**
   * One pass of one cell: its background, its content or its borders (and the comment
   * marker, which sits above the borders). The editing cell has no content or borders.
   */
  private paintCell(
    state: RenderState,
    pass: CellPass,
    cellKey: string,
    cell: Cell | undefined,
    bounds: Rect,
    style: CellStyle | undefined,
    format: CellFormat | undefined,
    isEditing: boolean,
    cf?: CfPaint
  ): void {
    if (pass === 'fill') {
      this.cellRenderer.renderBackground(this.ctx, bounds, style);
      if (cf?.bar !== undefined) this.cellRenderer.renderDataBar(this.ctx, bounds, cf.bar);
    } else if (pass === 'content') {
      if (isEditing) return;
      if (cf === undefined) this.cellRenderer.renderContent(this.ctx, cell, bounds, style, format, state.dateSystem);
      else this.paintConditionalContent(state, cell, bounds, style, format, cf);
    } else {
      if (style) this.cellRenderer.renderBorders(this.ctx, bounds, style);
      if (state.commentedCells?.has(cellKey)) this.cellRenderer.renderCommentIndicator(this.ctx, bounds);
    }
  }

  /**
   * The content of a cell that has conditional formatting: its icon at the left, then its text after the icon (unless the rule hides the text), shown with the number format a rule gave. An icon is not drawn
   * in a cell that has no room for it, and then the text is not moved.
   */
  private paintConditionalContent(state: RenderState, cell: Cell | undefined, bounds: Rect, style: CellStyle | undefined, format: CellFormat | undefined, cf: CfPaint): void {
    let at = bounds;
    if (cf.icon !== undefined) {
      const room = this.cellRenderer.renderIcon(this.ctx, bounds, cf.icon);
      if (room > 0) {
        at = this.textBounds;
        at.x = bounds.x + room;
        at.y = bounds.y;
        at.width = bounds.width - room;
        at.height = bounds.height;
      }
    }
    if (cf.hideText !== true) this.cellRenderer.renderContent(this.ctx, cell, at, style, format, state.dateSystem);
  }

  /**
   * Render grid lines in a specific region
   */
  private renderGridLinesInRegion(
    state: RenderState,
    startRow: number,
    endRow: number,
    startCol: number,
    endCol: number,
    effectiveScrollTop: number,
    effectiveScrollLeft: number,
    region: FreezeRegion
  ): void {
    const { frozenWidth, frozenHeight } = this.freezeDimensions;
    
    // Create a modified viewport for this region
    const regionViewport: Viewport = {
      ...this.viewport,
      scrollTop: effectiveScrollTop,
      scrollLeft: effectiveScrollLeft,
      startRow,
      endRow,
      startCol,
      endCol,
    };
    
    // Determine header offset based on region
    let headerWidthOffset = this.headerWidth;
    let headerHeightOffset = this.headerHeight;
    
    // When the region's header offset already includes the frozen extent, the
    // grid-line accumulation must start at the frozen boundary (matching how the
    // cells are positioned) rather than at index 0.
    let firstAccumRow = 0;
    let firstAccumCol = 0;
    if (region === 'main' || region === 'top') {
      headerWidthOffset = this.headerWidth + frozenWidth;
      firstAccumCol = this.frozenCols;
    }
    if (region === 'main' || region === 'left') {
      headerHeightOffset = this.headerHeight + frozenHeight;
      firstAccumRow = this.frozenRows;
    }

    // (a sheet with its grid lines turned off: cell borders, fills and merged regions are still drawn)
    if (state.showGridLines === false) return;
    this.gridRenderer.renderGridLines(
      this.ctx,
      regionViewport,
      state.rowHeights,
      state.colWidths,
      this.defaultRowHeight,
      this.defaultColWidth,
      headerWidthOffset,
      headerHeightOffset,
      startRow,
      endRow,
      startCol,
      endCol,
      state.hiddenRows,
      state.hiddenCols,
      firstAccumRow,
      firstAccumCol
    );
  }
  
  /**
   * Render selection in a specific region
   */
  private renderSelectionInRegion(
    state: RenderState,
    effectiveScrollTop: number,
    effectiveScrollLeft: number,
    region: FreezeRegion
  ): void {
    if (!state.selection && !state.activeCell && (!state.formulaRanges || state.formulaRanges.length === 0)) {
      return;
    }
    
    const { frozenWidth, frozenHeight } = this.freezeDimensions;
    
    // Create a modified viewport for this region
    const regionViewport: Viewport = {
      ...this.viewport,
      scrollTop: effectiveScrollTop,
      scrollLeft: effectiveScrollLeft,
    };
    
    // Determine header offset based on region
    let headerWidthOffset = this.headerWidth;
    let headerHeightOffset = this.headerHeight;
    
    if (region === 'main' || region === 'top') {
      headerWidthOffset = this.headerWidth + frozenWidth;
    }
    if (region === 'main' || region === 'left') {
      headerHeightOffset = this.headerHeight + frozenHeight;
    }
    
    this.selectionRenderer.render(
      this.ctx,
      state.selection,
      state.activeCell,
      regionViewport,
      state.rowHeights,
      state.colWidths,
      this.defaultRowHeight,
      this.defaultColWidth,
      headerWidthOffset,
      headerHeightOffset,
      state.formulaRanges,
      state.hiddenRows,
      state.hiddenCols,
      this.frozenRows,
      this.frozenCols,
      region
    );
  }
  
  
  /**
   * Render row and column headers
   */
  private renderHeaders(state: RenderState): void {
    const { startRow, endRow, startCol, endCol, scrollTop, scrollLeft } = this.viewport;
    const { frozenWidth, frozenHeight } = this.freezeDimensions;
    const hasFrozenRows = this.frozenRows > 0;
    const hasFrozenCols = this.frozenCols > 0;

    // --- COLUMN HEADERS ---
    if (hasFrozenCols) {
      // Render frozen column headers (don't scroll horizontally)
      this.ctx.save();
      this.ctx.beginPath();
      this.ctx.rect(this.headerWidth, 0, frozenWidth, this.headerHeight);
      this.ctx.clip();

      this.headerRenderer.renderColumnHeaders(
        this.ctx,
        0,
        this.frozenCols,
        0, // No horizontal scroll for frozen columns
        state.colWidths,
        this.defaultColWidth,
        this.headerWidth,
        this.headerHeight,
        state.selection,
        state.activeCell,
        state.hiddenCols,
        undefined, // No skip - render from column 0
        state.filters
      );

      this.ctx.restore();
    }

    // Render scrollable column headers
    this.ctx.save();
    this.ctx.beginPath();
    const colHeaderX = this.headerWidth + frozenWidth;
    const colHeaderWidth = this.viewport.width - this.headerWidth - frozenWidth;
    this.ctx.rect(colHeaderX, 0, colHeaderWidth, this.headerHeight);
    this.ctx.clip();
    
    this.headerRenderer.renderColumnHeaders(
      this.ctx,
      hasFrozenCols ? this.frozenCols : startCol,
      endCol,
      scrollLeft,
      state.colWidths,
      this.defaultColWidth,
      this.headerWidth + frozenWidth, // Start after frozen area
      this.headerHeight,
      state.selection,
      state.activeCell,
      state.hiddenCols,
      hasFrozenCols ? this.frozenCols : undefined, // Skip accumulating frozen column widths
      state.filters
    );

    this.ctx.restore();

    // --- ROW HEADERS ---
    if (hasFrozenRows) {
      // Render frozen row headers (don't scroll vertically)
      this.ctx.save();
      this.ctx.beginPath();
      this.ctx.rect(0, this.headerHeight, this.headerWidth, frozenHeight);
      this.ctx.clip();

      this.headerRenderer.renderRowHeaders(
        this.ctx,
        0,
        this.frozenRows,
        0, // No vertical scroll for frozen rows
        state.rowHeights,
        this.defaultRowHeight,
        this.headerWidth,
        this.headerHeight,
        state.selection,
        state.activeCell,
        state.hiddenRows,
        undefined // No skip - render from row 0
      );

      this.ctx.restore();
    }

    // Render scrollable row headers
    this.ctx.save();
    this.ctx.beginPath();
    const rowHeaderY = this.headerHeight + frozenHeight;
    const rowHeaderHeight = this.viewport.height - this.headerHeight - frozenHeight;
    this.ctx.rect(0, rowHeaderY, this.headerWidth, rowHeaderHeight);
    this.ctx.clip();
    
    this.headerRenderer.renderRowHeaders(
      this.ctx,
      hasFrozenRows ? this.frozenRows : startRow,
      endRow,
      scrollTop,
      state.rowHeights,
      this.defaultRowHeight,
      this.headerWidth,
      this.headerHeight + frozenHeight, // Start after frozen area
      state.selection,
      state.activeCell,
      state.hiddenRows,
      hasFrozenRows ? this.frozenRows : undefined // Skip accumulating frozen row heights
    );

    this.ctx.restore();
  }
  
  /**
   * Render the corner cell
   */
  private renderCornerCell(): void {
    this.headerRenderer.renderCornerCell(
      this.ctx,
      this.headerWidth,
      this.headerHeight
    );
  }
  
  /**
   * Get the cell at a canvas point
   */
  getCellAtPoint(x: number, y: number): CellPosition | null {
    return this.hitTester.getCellAt(x, y);
  }
  
  /**
   * Get header at a canvas point
   */
  getHeaderAtPoint(x: number, y: number) {
    return this.hitTester.getHeaderAt(x, y);
  }
  
  /**
   * Get resize handle at a canvas point
   */
  getResizeHandleAtPoint(x: number, y: number) {
    return this.hitTester.getResizeHandleAt(x, y);
  }
  
  /**
   * Check if point is on fill handle
   */
  isFillHandleAtPoint(x: number, y: number): boolean {
    if (!this.renderState?.selection?.activeCell) {
      return false;
    }
    return this.hitTester.getFillHandleAt(
      x,
      y,
      this.renderState.selection.ranges[0]
    );
  }
  
  /**
   * Get cell bounds in canvas coordinates (accounting for freeze panes)
   */
  getCellBounds(row: number, col: number): Rect | null {
    if (!this.renderState) return null;
    
    const { scrollTop, scrollLeft } = this.viewport;
    const { frozenWidth, frozenHeight } = this.freezeDimensions;
    const state = this.renderState;
    const hiddenRows = state.hiddenRows ?? new Set<number>();
    const hiddenCols = state.hiddenCols ?? new Set<number>();
    
    // If the cell itself is hidden, return null
    if (hiddenRows.has(row) || hiddenCols.has(col)) {
      return null;
    }
    
    // Determine if cell is in frozen area
    const isRowFrozen = row < this.frozenRows;
    const isColFrozen = col < this.frozenCols;
    
    // Calculate x position (skip hidden columns)
    let x: number;
    if (isColFrozen) {
      // Cell is in frozen columns - no scroll offset
      x = this.headerWidth;
      for (let c = 0; c < col; c++) {
        if (!hiddenCols.has(c)) {
          x += state.colWidths.get(c) ?? this.defaultColWidth;
        }
      }
    } else {
      // Cell is in scrollable columns - apply scroll offset
      x = this.headerWidth + frozenWidth;
      for (let c = this.frozenCols; c < col; c++) {
        if (!hiddenCols.has(c)) {
          x += state.colWidths.get(c) ?? this.defaultColWidth;
        }
      }
      x -= scrollLeft;
    }
    
    // Calculate y position (skip hidden rows)
    let y: number;
    if (isRowFrozen) {
      // Cell is in frozen rows - no scroll offset
      y = this.headerHeight;
      for (let r = 0; r < row; r++) {
        if (!hiddenRows.has(r)) {
          y += state.rowHeights.get(r) ?? this.defaultRowHeight;
        }
      }
    } else {
      // Cell is in scrollable rows - apply scroll offset
      y = this.headerHeight + frozenHeight;
      for (let r = this.frozenRows; r < row; r++) {
        if (!hiddenRows.has(r)) {
          y += state.rowHeights.get(r) ?? this.defaultRowHeight;
        }
      }
      y -= scrollTop;
    }
    
    const width = state.colWidths.get(col) ?? this.defaultColWidth;
    const height = state.rowHeights.get(row) ?? this.defaultRowHeight;
    
    return { x, y, width, height };
  }
  
  /**
   * Get the current viewport
   */
  getViewport(): Viewport {
    return { ...this.viewport };
  }

  /** Width of the row-number column on the left (in CSS pixels). */
  getHeaderWidth(): number {
    return this.headerWidth;
  }

  /** Height of the column-letter row on top (in CSS pixels). */
  getHeaderHeight(): number {
    return this.headerHeight;
  }
  
  /**
   * Get the hit tester
   */
  getHitTester(): HitTester {
    return this.hitTester;
  }
  
  /**
   * Get the current freeze dimensions
   */
  getFreezeDimensions(): FreezeDimensions {
    return { ...this.freezeDimensions };
  }
  
  /**
   * Get frozen row/col counts
   */
  getFreezeConfig(): { frozenRows: number; frozenCols: number } {
    return { frozenRows: this.frozenRows, frozenCols: this.frozenCols };
  }
  
  /**
   * Cleanup resources
   */
  destroy(): void {
    if (this.animationFrameId !== null) {
      cancelAnimationFrame(this.animationFrameId);
      this.animationFrameId = null;
    }
    this.paintItems.length = 0;
    this.mergedItems.length = 0;
  }
}

