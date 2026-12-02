import { intersect, isFullColumns, isFullRows, rangeContains, rangesIntersect } from './address';
import {
  MAX_COLS,
  MAX_ROWS,
  DEFAULT_PRINT,
  cellKey,
  keyCol,
  keyRow,
  type CellBorders,
  type CellStyle,
  type AutoFilter,
  type CondRule,
  type FilterCriterion,
  type Range,
  type SheetMeta,
  type ValidationRule,
} from './types';

export type Axis = 'row' | 'col';

export function emptyMeta(hfId: number, name: string): SheetMeta {
  return {
    hfId,
    name,
    styles: new Map(),
    colStyles: new Map(),
    rowStyles: new Map(),
    colWidths: new Map(),
    rowHeights: new Map(),
    merges: [],
    freeze: { rows: 0, cols: 0 },
    condFormats: [],
    showGrid: true,
    hiddenRows: new Set(),
    hiddenCols: new Set(),
    filter: null,
    validations: [],
    charts: [],
    pivot: null,
    print: {...DEFAULT_PRINT},
  };
}

// ---------- Filas y columnas ocultas ----------

const hiddenRowsCache = new WeakMap<SheetMeta, ReadonlySet<number>>();

/** Filas ocultas a mano o por el filtro. */
export function hiddenRowsOf(meta: SheetMeta): ReadonlySet<number> {
  if (!meta.filter || meta.filter.hidden.size === 0) return meta.hiddenRows;
  if (meta.hiddenRows.size === 0) return meta.filter.hidden;
  let s = hiddenRowsCache.get(meta);
  if (!s) {
    s = new Set([...meta.hiddenRows, ...meta.filter.hidden]);
    hiddenRowsCache.set(meta, s);
  }
  return s;
}

export const isRowHidden = (meta: SheetMeta, r: number): boolean =>
  meta.hiddenRows.has(r) || (!!meta.filter && meta.filter.hidden.has(r));
export const isColHidden = (meta: SheetMeta, c: number): boolean => meta.hiddenCols.has(c);

const sizeCache = new WeakMap<ReadonlyMap<number, number>, WeakMap<ReadonlySet<number>, Map<number, number>>>();

/** Tamaños con las filas/columnas ocultas en 0, cacheado por identidad de los mapas. */
export function effectiveSizes(sizes: ReadonlyMap<number, number>, hidden: ReadonlySet<number>): ReadonlyMap<number, number> {
  if (hidden.size === 0) return sizes;
  let inner = sizeCache.get(sizes);
  if (!inner) {
    inner = new WeakMap();
    sizeCache.set(sizes, inner);
  }
  let m = inner.get(hidden);
  if (!m) {
    m = new Map(sizes);
    for (const h of hidden) m.set(h, 0);
    inner.set(hidden, m);
  }
  return m;
}

const EMPTY_STYLE: CellStyle = Object.freeze({}) as CellStyle;

function mergeBorders(...bs: (CellBorders | undefined)[]): CellBorders | undefined {
  let out: CellBorders | undefined;
  for (const b of bs) if (b) out = { ...out, ...b };
  return out;
}

/** Estilo efectivo: columna < fila < celda. */
export function styleAt(meta: SheetMeta, row: number, col: number): CellStyle {
  const cell = meta.styles.get(cellKey(row, col));
  if (meta.colStyles.size === 0 && meta.rowStyles.size === 0) return cell ?? EMPTY_STYLE;
  const cs = meta.colStyles.get(col);
  const rs = meta.rowStyles.get(row);
  if (!cs && !rs) return cell ?? EMPTY_STYLE;
  const merged: CellStyle = { ...cs, ...rs, ...cell };
  const border = mergeBorders(cs?.border, rs?.border, cell?.border);
  if (border) merged.border = border;
  return merged;
}

/** Elimina propiedades indefinidas; devuelve undefined si el estilo queda vacío. */
export function cleanStyle(s: CellStyle | undefined): CellStyle | undefined {
  if (!s) return undefined;
  const out: Record<string, unknown> = {};
  let any = false;
  for (const [k, v] of Object.entries(s)) {
    if (v === undefined) continue;
    if (k === 'border') {
      const b = v as CellBorders;
      const bo: CellBorders = {};
      let anyB = false;
      for (const side of ['top', 'right', 'bottom', 'left'] as const) {
        if (b[side]) {
          bo[side] = b[side];
          anyB = true;
        }
      }
      if (!anyB) continue;
      out.border = bo;
      any = true;
      continue;
    }
    out[k] = v;
    any = true;
  }
  return any ? (out as CellStyle) : undefined;
}

/** -1 en row o col indica que se está aplicando a un estilo de columna o de fila completa. */
export type StyleMutator = (s: CellStyle, row: number, col: number) => CellStyle | undefined;

function setOrDelete<K>(map: Map<K, CellStyle>, k: K, s: CellStyle | undefined) {
  const c = cleanStyle(s);
  if (c) map.set(k, c);
  else map.delete(k);
}

/** Aplica un cambio de estilo a un rango y devuelve los mapas nuevos. */
export function patchStyles(
  meta: SheetMeta,
  range: Range,
  mut: StyleMutator,
): Pick<SheetMeta, 'styles' | 'colStyles' | 'rowStyles'> {
  const styles = new Map(meta.styles);
  let colStyles = meta.colStyles;
  let rowStyles = meta.rowStyles;
  const fullCols = isFullColumns(range);
  const fullRows = isFullRows(range);

  if (fullCols || fullRows) {
    if (fullCols) {
      const cs = new Map(colStyles);
      for (let c = range.c1; c <= range.c2; c++) setOrDelete(cs, c, mut(cs.get(c) ?? {}, -1, c));
      colStyles = cs;
      for (const r of meta.rowStyles.keys()) {
        for (let c = range.c1; c <= range.c2 && !fullRows; c++) {
          setOrDelete(styles, cellKey(r, c), mut(styles.get(cellKey(r, c)) ?? {}, r, c));
        }
      }
    }
    if (fullRows) {
      const rs = new Map(rowStyles);
      for (let r = range.r1; r <= range.r2; r++) setOrDelete(rs, r, mut(rs.get(r) ?? {}, r, -1));
      rowStyles = rs;
      for (const c of meta.colStyles.keys()) {
        for (let r = range.r1; r <= range.r2 && !fullCols; r++) {
          setOrDelete(styles, cellKey(r, c), mut(styles.get(cellKey(r, c)) ?? {}, r, c));
        }
      }
    }
    for (const [k, s] of meta.styles) {
      const r = keyRow(k);
      const c = keyCol(k);
      if (rangeContains(range, r, c)) setOrDelete(styles, k, mut(s, r, c));
    }
    return { styles, colStyles, rowStyles };
  }

  for (let r = range.r1; r <= range.r2; r++) {
    for (let c = range.c1; c <= range.c2; c++) {
      const k = cellKey(r, c);
      setOrDelete(styles, k, mut(styles.get(k) ?? {}, r, c));
    }
  }
  return { styles, colStyles, rowStyles };
}

/** Borra todo el formato de un rango. */
export function clearStyles(meta: SheetMeta, range: Range): Pick<SheetMeta, 'styles' | 'colStyles' | 'rowStyles'> {
  const styles = new Map(meta.styles);
  for (const k of meta.styles.keys()) if (rangeContains(range, keyRow(k), keyCol(k))) styles.delete(k);
  let colStyles = meta.colStyles;
  let rowStyles = meta.rowStyles;
  if (isFullColumns(range)) {
    const cs = new Map(colStyles);
    for (let c = range.c1; c <= range.c2; c++) cs.delete(c);
    colStyles = cs;
  }
  if (isFullRows(range)) {
    const rs = new Map(rowStyles);
    for (let r = range.r1; r <= range.r2; r++) rs.delete(r);
    rowStyles = rs;
  }
  return { styles, colStyles, rowStyles };
}

// ---------- Inserción y eliminación de filas/columnas ----------

/** Nueva posición de un índice tras insertar `n` en `at`. */
const insIdx = (i: number, at: number, n: number) => (i >= at ? i + n : i);
/** Nueva posición tras eliminar [at, at+n); null si se eliminó. */
const delIdx = (i: number, at: number, n: number) => (i < at ? i : i >= at + n ? i - n : null);

function shiftMap<V>(m: ReadonlyMap<number, V>, f: (i: number) => number | null, limit: number): Map<number, V> {
  const out = new Map<number, V>();
  for (const [k, v] of m) {
    const nk = f(k);
    if (nk !== null && nk < limit) out.set(nk, v);
  }
  return out;
}

function shiftSet(s: ReadonlySet<number>, f: (i: number) => number | null, limit: number): ReadonlySet<number> {
  if (s.size === 0) return s;
  const out = new Set<number>();
  for (const i of s) {
    const n = f(i);
    if (n !== null && n < limit) out.add(n);
  }
  return out;
}

function shiftCriteria(c: Readonly<Record<number, FilterCriterion>>, f: (i: number) => number | null): Record<number, FilterCriterion> {
  const out: Record<number, FilterCriterion> = {};
  for (const [k, v] of Object.entries(c)) {
    const n = f(Number(k));
    if (n !== null) out[n] = v;
  }
  return out;
}

function shiftStyleKeys(m: ReadonlyMap<number, CellStyle>, axis: Axis, f: (i: number) => number | null) {
  const out = new Map<number, CellStyle>();
  for (const [k, v] of m) {
    const r = keyRow(k);
    const c = keyCol(k);
    if (axis === 'row') {
      const nr = f(r);
      if (nr !== null && nr < MAX_ROWS) out.set(cellKey(nr, c), v);
    } else {
      const nc = f(c);
      if (nc !== null && nc < MAX_COLS) out.set(cellKey(r, nc), v);
    }
  }
  return out;
}

export function shiftRangeInsert(r: Range, axis: Axis, at: number, n: number): Range {
  if (axis === 'row') {
    if (r.r2 === MAX_ROWS - 1 && r.r1 === 0) return r;
    return { ...r, r1: insIdx(r.r1, at, n), r2: r.r2 >= at ? Math.min(MAX_ROWS - 1, r.r2 + n) : r.r2 };
  }
  if (r.c2 === MAX_COLS - 1 && r.c1 === 0) return r;
  return { ...r, c1: insIdx(r.c1, at, n), c2: r.c2 >= at ? Math.min(MAX_COLS - 1, r.c2 + n) : r.c2 };
}

export function shiftRangeDelete(r: Range, axis: Axis, at: number, n: number): Range | null {
  const end = at + n - 1;
  const [a, b] = axis === 'row' ? [r.r1, r.r2] : [r.c1, r.c2];
  const full = axis === 'row' ? r.r1 === 0 && r.r2 === MAX_ROWS - 1 : r.c1 === 0 && r.c2 === MAX_COLS - 1;
  if (full) return r;
  const na = a < at ? a : a > end ? a - n : at;
  const nb = b < at ? b : b > end ? b - n : at - 1;
  if (nb < na) return null;
  return axis === 'row' ? { ...r, r1: na, r2: nb } : { ...r, c1: na, c2: nb };
}

export function insertInMeta(meta: SheetMeta, axis: Axis, at: number, n: number): SheetMeta {
  const f = (i: number) => insIdx(i, at, n);
  const limit = axis === 'row' ? MAX_ROWS : MAX_COLS;
  const merges = meta.merges.map((m) => shiftRangeInsert(m, axis, at, n));
  const condFormats = meta.condFormats.map((c) => ({ ...c, range: shiftRangeInsert(c.range, axis, at, n) }) as CondRule);
  const validations = meta.validations.map((v) => ({ ...v, range: shiftRangeInsert(v.range, axis, at, n) }));
  let filter: AutoFilter | null = meta.filter;
  if (filter) {
    filter = {
      range: shiftRangeInsert(filter.range, axis, at, n),
      criteria: axis === 'col' ? shiftCriteria(filter.criteria, f) : filter.criteria,
      hidden: axis === 'row' ? shiftSet(filter.hidden, f, limit) : filter.hidden,
    };
  }
  return {
    ...meta,
    validations,
    charts:meta.charts.map(c=>({...c,range:shiftRangeInsert(c.range,axis,at,n)})),
    print:{...meta.print,area:meta.print.area?shiftRangeInsert(meta.print.area,axis,at,n):null},
    filter,
    hiddenRows: axis === 'row' ? shiftSet(meta.hiddenRows, f, limit) : meta.hiddenRows,
    hiddenCols: axis === 'col' ? shiftSet(meta.hiddenCols, f, limit) : meta.hiddenCols,
    styles: shiftStyleKeys(meta.styles, axis, f),
    rowStyles: axis === 'row' ? shiftMap(meta.rowStyles, f, limit) : meta.rowStyles,
    colStyles: axis === 'col' ? shiftMap(meta.colStyles, f, limit) : meta.colStyles,
    rowHeights: axis === 'row' ? shiftMap(meta.rowHeights, f, limit) : meta.rowHeights,
    colWidths: axis === 'col' ? shiftMap(meta.colWidths, f, limit) : meta.colWidths,
    merges,
    condFormats,
  };
}

export function deleteInMeta(meta: SheetMeta, axis: Axis, at: number, n: number): SheetMeta {
  const f = (i: number) => delIdx(i, at, n);
  const limit = axis === 'row' ? MAX_ROWS : MAX_COLS;
  const merges = meta.merges
    .map((m) => shiftRangeDelete(m, axis, at, n))
    .filter((m): m is Range => !!m && !(m.r1 === m.r2 && m.c1 === m.c2));
  const condFormats = meta.condFormats
    .map((c) => {
      const range = shiftRangeDelete(c.range, axis, at, n);
      return range ? ({ ...c, range } as CondRule) : null;
    })
    .filter((c): c is CondRule => !!c);
  const validations = meta.validations
    .map((v) => {
      const range = shiftRangeDelete(v.range, axis, at, n);
      return range ? ({ ...v, range } as ValidationRule) : null;
    })
    .filter((v): v is ValidationRule => !!v);
  let filter: AutoFilter | null = meta.filter;
  if (filter) {
    const range = shiftRangeDelete(filter.range, axis, at, n);
    filter = range
      ? {
          range,
          criteria: axis === 'col' ? shiftCriteria(filter.criteria, f) : filter.criteria,
          hidden: axis === 'row' ? shiftSet(filter.hidden, f, limit) : filter.hidden,
        }
      : null;
    // Si se borró la fila de encabezados, el filtro deja de tener sentido.
    if (filter && axis === 'row' && meta.filter!.range.r1 >= at && meta.filter!.range.r1 < at + n) filter = null;
  }
  const freeze = { ...meta.freeze };
  if (axis === 'row' && freeze.rows > at) freeze.rows = Math.max(at, freeze.rows - n);
  if (axis === 'col' && freeze.cols > at) freeze.cols = Math.max(at, freeze.cols - n);
  return {
    ...meta,
    styles: shiftStyleKeys(meta.styles, axis, f),
    rowStyles: axis === 'row' ? shiftMap(meta.rowStyles, f, limit) : meta.rowStyles,
    colStyles: axis === 'col' ? shiftMap(meta.colStyles, f, limit) : meta.colStyles,
    rowHeights: axis === 'row' ? shiftMap(meta.rowHeights, f, limit) : meta.rowHeights,
    colWidths: axis === 'col' ? shiftMap(meta.colWidths, f, limit) : meta.colWidths,
    merges,
    condFormats,
    freeze,
    validations,
    charts:meta.charts.flatMap(c=>{
      const range=shiftRangeDelete(c.range,axis,at,n);
      return range && range.c2>range.c1 && range.r2>=range.r1+(c.header?1:0)?[{...c,range}]:[];
    }),
    print:{...meta.print,area:meta.print.area?shiftRangeDelete(meta.print.area,axis,at,n):null},
    filter,
    hiddenRows: axis === 'row' ? shiftSet(meta.hiddenRows, f, limit) : meta.hiddenRows,
    hiddenCols: axis === 'col' ? shiftSet(meta.hiddenCols, f, limit) : meta.hiddenCols,
  };
}

// ---------- Celdas combinadas ----------

export function mergeAt(meta: SheetMeta, row: number, col: number): Range | undefined {
  for (const m of meta.merges) if (rangeContains(m, row, col)) return m;
  return undefined;
}

/** Amplía un rango para que no corte celdas combinadas. */
export function expandForMerges(meta: SheetMeta, range: Range): Range {
  if (meta.merges.length === 0) return range;
  let r = { ...range };
  let changed = true;
  while (changed) {
    changed = false;
    for (const m of meta.merges) {
      if (!rangesIntersect(m, r)) continue;
      const n = { r1: Math.min(r.r1, m.r1), c1: Math.min(r.c1, m.c1), r2: Math.max(r.r2, m.r2), c2: Math.max(r.c2, m.c2) };
      if (n.r1 !== r.r1 || n.c1 !== r.c1 || n.r2 !== r.r2 || n.c2 !== r.c2) {
        r = n;
        changed = true;
      }
    }
  }
  return r;
}

export function mergesWithout(meta: SheetMeta, range: Range): Range[] {
  return meta.merges.filter((m) => !intersect(m, range));
}
