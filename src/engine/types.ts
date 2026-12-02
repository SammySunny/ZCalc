export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;
export const DEFAULT_COL_WIDTH = 90;
export const DEFAULT_ROW_HEIGHT = 22;
export const DEFAULT_FONT = 'Calibri';
export const DEFAULT_FONT_SIZE = 11;

export interface CellPos {
  row: number;
  col: number;
}

/** Rango inclusivo y normalizado (r1<=r2, c1<=c2). */
export interface Range {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export type BorderLine = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double';

export interface BorderSide {
  style: BorderLine;
  color: string;
}

export interface CellBorders {
  top?: BorderSide;
  right?: BorderSide;
  bottom?: BorderSide;
  left?: BorderSide;
}

export type HAlign = 'left' | 'center' | 'right';
export type VAlign = 'top' | 'middle' | 'bottom';

export interface CellStyle {
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fill?: string;
  hAlign?: HAlign;
  vAlign?: VAlign;
  wrap?: boolean;
  numFmt?: string;
  border?: CellBorders;
}

export type CondOperator =
  | 'greaterThan'
  | 'lessThan'
  | 'between'
  | 'equal'
  | 'notEqual'
  | 'greaterThanOrEqual'
  | 'lessThanOrEqual';

export interface CondStyle {
  fill?: string;
  color?: string;
  bold?: boolean;
}

export type CondRule =
  | { id: string; range: Range; type: 'cellIs'; operator: CondOperator; value1: string; value2?: string; style: CondStyle }
  | { id: string; range: Range; type: 'containsText'; text: string; style: CondStyle }
  | { id: string; range: Range; type: 'colorScale'; minColor: string; maxColor: string };

export interface Freeze {
  rows: number;
  cols: number;
}

/**
 * Metadatos de una hoja. Se tratan como inmutables: cualquier cambio crea un objeto nuevo,
 * lo que permite que el historial de deshacer guarde referencias en lugar de copias.
 */
export interface SheetMeta {
  hfId: number;
  name: string;
  styles: ReadonlyMap<number, CellStyle>;
  colStyles: ReadonlyMap<number, CellStyle>;
  rowStyles: ReadonlyMap<number, CellStyle>;
  colWidths: ReadonlyMap<number, number>;
  rowHeights: ReadonlyMap<number, number>;
  merges: readonly Range[];
  freeze: Freeze;
  condFormats: readonly CondRule[];
  showGrid: boolean;
}

export interface Selection {
  /** Celda activa (donde se escribe). */
  active: CellPos;
  /** Esquina opuesta a la activa, que se mueve al extender con Mayús + flechas. */
  focus: CellPos;
  range: Range;
}

export const cellKey = (row: number, col: number): number => row * MAX_COLS + col;
export const keyRow = (key: number): number => Math.floor(key / MAX_COLS);
export const keyCol = (key: number): number => key % MAX_COLS;
