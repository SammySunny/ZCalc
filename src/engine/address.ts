import { MAX_COLS, MAX_ROWS, type CellPos, type Range } from './types';

export function colToName(col: number): string {
  let n = col + 1;
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function nameToCol(name: string): number {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export const cellName = (row: number, col: number): string => `${colToName(col)}${row + 1}`;

export function normalizeRange(a: CellPos, b: CellPos): Range {
  return {
    r1: Math.min(a.row, b.row),
    c1: Math.min(a.col, b.col),
    r2: Math.max(a.row, b.row),
    c2: Math.max(a.col, b.col),
  };
}

export const singleRange = (row: number, col: number): Range => ({ r1: row, c1: col, r2: row, c2: col });

export const isFullColumns = (r: Range): boolean => r.r1 === 0 && r.r2 === MAX_ROWS - 1;
export const isFullRows = (r: Range): boolean => r.c1 === 0 && r.c2 === MAX_COLS - 1;

export function rangeName(r: Range): string {
  if (isFullColumns(r) && !isFullRows(r)) return `${colToName(r.c1)}:${colToName(r.c2)}`;
  if (isFullRows(r) && !isFullColumns(r)) return `${r.r1 + 1}:${r.r2 + 1}`;
  if (r.r1 === r.r2 && r.c1 === r.c2) return cellName(r.r1, r.c1);
  return `${cellName(r.r1, r.c1)}:${cellName(r.r2, r.c2)}`;
}

export function absRangeName(r: Range): string {
  const a = (row: number, col: number) => `$${colToName(col)}$${row + 1}`;
  if (r.r1 === r.r2 && r.c1 === r.c2) return a(r.r1, r.c1);
  return `${a(r.r1, r.c1)}:${a(r.r2, r.c2)}`;
}

const CELL_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;

export function parseCell(text: string): CellPos | null {
  const m = CELL_RE.exec(text.trim());
  if (!m) return null;
  const col = nameToCol(m[1]);
  const row = parseInt(m[2], 10) - 1;
  if (row < 0 || row >= MAX_ROWS || col < 0 || col >= MAX_COLS) return null;
  return { row, col };
}

/** Interpreta "B3", "A1:C5", "C:D" o "3:7". Devuelve null si no es válido. */
export function parseRange(text: string): Range | null {
  const t = text.trim();
  const parts = t.split(':');
  if (parts.length === 1) {
    const c = parseCell(parts[0]);
    return c ? singleRange(c.row, c.col) : null;
  }
  if (parts.length !== 2) return null;
  const [a, b] = parts.map((p) => p.trim().replace(/\$/g, ''));
  if (/^[A-Za-z]{1,3}$/.test(a) && /^[A-Za-z]{1,3}$/.test(b)) {
    const c1 = nameToCol(a);
    const c2 = nameToCol(b);
    if (c1 >= MAX_COLS || c2 >= MAX_COLS) return null;
    return { r1: 0, r2: MAX_ROWS - 1, c1: Math.min(c1, c2), c2: Math.max(c1, c2) };
  }
  if (/^\d+$/.test(a) && /^\d+$/.test(b)) {
    const r1 = parseInt(a, 10) - 1;
    const r2 = parseInt(b, 10) - 1;
    if (r1 < 0 || r2 < 0 || r1 >= MAX_ROWS || r2 >= MAX_ROWS) return null;
    return { r1: Math.min(r1, r2), r2: Math.max(r1, r2), c1: 0, c2: MAX_COLS - 1 };
  }
  const p1 = parseCell(a);
  const p2 = parseCell(b);
  return p1 && p2 ? normalizeRange(p1, p2) : null;
}

export const rangeContains = (r: Range, row: number, col: number): boolean =>
  row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2;

export const rangesIntersect = (a: Range, b: Range): boolean =>
  a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;

export function intersect(a: Range, b: Range): Range | null {
  const r = { r1: Math.max(a.r1, b.r1), c1: Math.max(a.c1, b.c1), r2: Math.min(a.r2, b.r2), c2: Math.min(a.c2, b.c2) };
  return r.r1 <= r.r2 && r.c1 <= r.c2 ? r : null;
}

export const rangeRows = (r: Range): number => r.r2 - r.r1 + 1;
export const rangeCols = (r: Range): number => r.c2 - r.c1 + 1;
export const rangesEqual = (a: Range, b: Range): boolean =>
  a.r1 === b.r1 && a.r2 === b.r2 && a.c1 === b.c1 && a.c2 === b.c2;

/** Pone comillas a un nombre de hoja cuando lo necesita una fórmula. */
export function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}
