import { Axis } from '../engine/axis';
import { effectiveSizes, hiddenRowsOf } from '../engine/sheetMeta';
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, MAX_COLS, MAX_ROWS, type SheetMeta } from '../engine/types';

export const HEADER_W = 48;
export const HEADER_H = 24;

/** Ejes escalados por el zoom; se cachean por mapa de tamaños y zoom. */
const axisCache = new WeakMap<ReadonlyMap<number, number>, Map<string, Axis>>();

function scaledAxis(map: ReadonlyMap<number, number>, def: number, count: number, zoom: number): Axis {
  let byZoom = axisCache.get(map);
  if (!byZoom) {
    byZoom = new Map();
    axisCache.set(map, byZoom);
  }
  const key = String(zoom);
  let axis = byZoom.get(key);
  if (!axis) {
    const scaled = new Map<number, number>();
    for (const [k, v] of map) scaled.set(k, Math.round(v * zoom));
    axis = new Axis(Math.round(def * zoom), scaled, count);
    byZoom.set(key, axis);
  }
  return axis;
}

export interface Quadrant {
  /** Rectángulo de recorte en pantalla. */
  x: number;
  y: number;
  w: number;
  h: number;
  r0: number;
  r1: number;
  c0: number;
  c1: number;
  scrollX: number;
  scrollY: number;
}

export class Layout {
  readonly cols: Axis;
  readonly rows: Axis;
  readonly headerW: number;
  readonly headerH: number;
  readonly frozenW: number;
  readonly frozenH: number;
  readonly freezeRows: number;
  readonly freezeCols: number;

  constructor(
    meta: SheetMeta,
    readonly zoom: number,
    readonly viewW: number,
    readonly viewH: number,
    readonly scrollX: number,
    readonly scrollY: number,
  ) {
    this.cols = scaledAxis(effectiveSizes(meta.colWidths, meta.hiddenCols), DEFAULT_COL_WIDTH, MAX_COLS, zoom);
    this.rows = scaledAxis(effectiveSizes(meta.rowHeights, hiddenRowsOf(meta)), DEFAULT_ROW_HEIGHT, MAX_ROWS, zoom);
    const lastRow = this.rows.indexAt(scrollY + viewH) + 1;
    const digits = String(lastRow).length;
    this.headerW = Math.round(Math.max(HEADER_W, digits * 8 + 14) * Math.max(0.75, zoom));
    this.headerH = Math.round(HEADER_H * Math.max(0.75, zoom));
    this.freezeRows = meta.freeze.rows;
    this.freezeCols = meta.freeze.cols;
    this.frozenW = this.cols.offsetOf(this.freezeCols);
    this.frozenH = this.rows.offsetOf(this.freezeRows);
  }

  xOf(c: number, scrolled = c >= this.freezeCols): number {
    return this.headerW + this.cols.offsetOf(c) - (scrolled ? this.scrollX : 0);
  }

  yOf(r: number, scrolled = r >= this.freezeRows): number {
    return this.headerH + this.rows.offsetOf(r) - (scrolled ? this.scrollY : 0);
  }

  /** Columna bajo la coordenada x (puede ser -1 si está sobre los encabezados de fila). */
  colAt(x: number): number {
    if (x < this.headerW) return -1;
    const local = x - this.headerW;
    if (local < this.frozenW) return this.cols.indexAt(local);
    return this.cols.indexAt(local + this.scrollX);
  }

  rowAt(y: number): number {
    if (y < this.headerH) return -1;
    const local = y - this.headerH;
    if (local < this.frozenH) return this.rows.indexAt(local);
    return this.rows.indexAt(local + this.scrollY);
  }

  /** Celda bajo el punto, recortada a los límites (para arrastrar fuera de la vista). */
  cellAtClamped(x: number, y: number): { row: number; col: number } {
    const cx = Math.max(this.headerW, Math.min(x, this.viewW - 1));
    const cy = Math.max(this.headerH, Math.min(y, this.viewH - 1));
    return { row: Math.max(0, this.rowAt(cy)), col: Math.max(0, this.colAt(cx)) };
  }

  quadrants(): Quadrant[] {
    const out: Quadrant[] = [];
    const bodyW = this.viewW - this.headerW;
    const bodyH = this.viewH - this.headerH;
    const fw = Math.min(this.frozenW, bodyW);
    const fh = Math.min(this.frozenH, bodyH);
    const lastScrollCol = this.cols.indexAt(this.scrollX + bodyW);
    const lastScrollRow = this.rows.indexAt(this.scrollY + bodyH);
    const firstScrollCol = Math.max(this.freezeCols, this.cols.indexAt(this.frozenW + this.scrollX));
    const firstScrollRow = Math.max(this.freezeRows, this.rows.indexAt(this.frozenH + this.scrollY));
    const colBands = [
      ...(this.freezeCols > 0 ? [{ x: this.headerW, w: fw, c0: 0, c1: this.freezeCols - 1, sx: 0 }] : []),
      { x: this.headerW + fw, w: bodyW - fw, c0: firstScrollCol, c1: lastScrollCol, sx: this.scrollX },
    ];
    const rowBands = [
      ...(this.freezeRows > 0 ? [{ y: this.headerH, h: fh, r0: 0, r1: this.freezeRows - 1, sy: 0 }] : []),
      { y: this.headerH + fh, h: bodyH - fh, r0: firstScrollRow, r1: lastScrollRow, sy: this.scrollY },
    ];
    for (const rb of rowBands) {
      for (const cb of colBands) {
        if (cb.w <= 0 || rb.h <= 0) continue;
        out.push({ x: cb.x, y: rb.y, w: cb.w, h: rb.h, r0: rb.r0, r1: rb.r1, c0: cb.c0, c1: cb.c1, scrollX: cb.sx, scrollY: rb.sy });
      }
    }
    return out;
  }

  /** Posición de pantalla de una celda (o rango) según si cae en zona fija o desplazable. */
  rectOf(r1: number, c1: number, r2 = r1, c2 = c1): { x: number; y: number; w: number; h: number } {
    const sx = c1 >= this.freezeCols;
    const sy = r1 >= this.freezeRows;
    const x = this.xOf(c1, sx);
    const y = this.yOf(r1, sy);
    return { x, y, w: this.xOf(c2 + 1, sx) - x, h: this.yOf(r2 + 1, sy) - y };
  }

  /** Cuánto hay que desplazar para que la celda quede visible. */
  scrollToReveal(row: number, col: number): { x: number; y: number } {
    let { scrollX: x, scrollY: y } = this;
    const bodyW = this.viewW - this.headerW - this.frozenW;
    const bodyH = this.viewH - this.headerH - this.frozenH;
    if (col >= this.freezeCols) {
      const left = this.cols.offsetOf(col) - this.frozenW;
      const right = left + this.cols.sizeOf(col);
      if (left < x) x = left;
      else if (right > x + bodyW) x = Math.min(left, right - bodyW);
    }
    if (row >= this.freezeRows) {
      const top = this.rows.offsetOf(row) - this.frozenH;
      const bottom = top + this.rows.sizeOf(row);
      if (top < y) y = top;
      else if (bottom > y + bodyH) y = Math.min(top, bottom - bodyH);
    }
    return { x: Math.max(0, x), y: Math.max(0, y) };
  }
}
