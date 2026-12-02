import {
  DetailedCellError,
  HyperFormula,
  type CellValue,
  type ConfigParams,
  type RawCellContent,
  type SimpleCellAddress,
  type SimpleCellRange,
} from 'hyperformula';
import {
  absRangeName,
  cellName,
  isFullColumns,
  isFullRows,
  normalizeRange,
  parseRange,
  quoteSheetName,
  rangeCols,
  rangeContains,
  rangeRows,
  rangesIntersect,
  singleRange,
} from './address';
import { DEFAULT_FORMATS, changeDecimals, displayValue, formatNumber, isDateFormat, type Display } from './format';
import { compareValues, currentRegion, detectHeader, matchesCriterion } from './datatools';
import { isValid, validationAt, ValidationError } from './validation';
import {chartData,pivotData,validRange} from './analytics';
import {newRuleId} from './ids';
import {
  clearStyles,
  cleanStyle,
  deleteInMeta,
  emptyMeta,
  expandForMerges,
  hiddenRowsOf,
  insertInMeta,
  isColHidden,
  isRowHidden,
  mergeAt,
  mergesWithout,
  patchStyles,
  styleAt,
  shiftRangeInsert,
  shiftRangeDelete,
  type Axis,
  type StyleMutator,
} from './sheetMeta';
import {
  MAX_COLS,
  MAX_ROWS,
  DEFAULT_PRINT,
  cellKey,
  keyCol,
  keyRow,
  type BorderSide,
  type CellPos,
  type CellStyle,
  type CondRule,
  type FilterCriterion,
  type Freeze,
  type Range,
  type Selection,
  type SheetMeta,
  type ValidationRule,
  type ChartSpec,
  type PivotSpec,
  type PrintSettings,
} from './types';

export const HF_CONFIG: Partial<ConfigParams> = {
  licenseKey: 'gpl-v3',
  maxRows: MAX_ROWS,
  maxColumns: MAX_COLS,
  undoLimit: 100_000,
  dateFormats: ['DD/MM/YYYY', 'DD/MM/YY', 'YYYY-MM-DD', 'YYYY/MM/DD'],
  timeFormats: ['hh:mm', 'hh:mm:ss.sss'],
  currencySymbol: ['$', 'USD', '€', 'EUR'],
  functionArgSeparator: ',',
  decimalSeparator: '.',
};

const HIDDEN_NAMES = new Set(['TRUE', 'FALSE']);
const UNDO_LIMIT = 500;

export interface SheetData {
  name: string;
  cells: RawCellContent[][];
  styles?: Array<[number, number, CellStyle]>;
  colStyles?: Array<[number, CellStyle]>;
  rowStyles?: Array<[number, CellStyle]>;
  colWidths?: Array<[number, number]>;
  rowHeights?: Array<[number, number]>;
  merges?: Range[];
  freeze?: Freeze;
  condFormats?: CondRule[];
  showGrid?: boolean;
  hiddenRows?: number[];
  hiddenCols?: number[];
  filter?: { range: Range; criteria: Record<number, FilterCriterion>; hidden: number[] } | null;
  validations?: ValidationRule[];
  charts?: ChartSpec[];
  pivot?: PivotSpec | null;
  print?: PrintSettings;
}

export interface NameData {
  name: string;
  expression: string;
  /** Índice de hoja si el nombre es local a una hoja. */
  scope?: number;
}

export interface WorkbookData {
  sheets: SheetData[];
  names?: NameData[];
  activeSheet?: number;
  warnings?: string[];
}

export interface EditState {
  row: number;
  col: number;
  text: string;
  caret: number;
  /** 'enter': se empezó escribiendo (las flechas confirman); 'edit': F2/doble clic (las flechas mueven el cursor). */
  mode: 'enter' | 'edit';
  origin: 'cell' | 'bar';
  /** Referencia insertada por señalamiento, para reemplazarla al seguir señalando. */
  point: { start: number; end: number } | null;
}

export interface InternalClipboard {
  hfSheet: number;
  range: Range;
  cut: boolean;
  text: string;
  values: CellValue[][];
  styles: (CellStyle | undefined)[][];
}

export interface RangeStats {
  count: number;
  numbers: number;
  sum: number;
  min: number;
  max: number;
}

interface Snapshot {
  sheets: SheetMeta[];
  active: number;
  selection: Selection;
}

interface UndoEntry {
  label: string;
  hfOps: number;
  before: Snapshot;
  after: Snapshot;
}

export type BorderPreset = 'all' | 'outline' | 'thickOutline' | 'top' | 'bottom' | 'left' | 'right' | 'inside' | 'none';
export type MoveDir = 'down' | 'up' | 'right' | 'left' | 'none';

export class WorkbookError extends Error {}

const selectionAt = (row: number, col: number): Selection => ({
  active: { row, col },
  focus: { row, col },
  range: singleRange(row, col),
});

function roundForEdit(n: number): string {
  return String(Number(n.toPrecision(15)));
}

/** Convierte ';' en ',' fuera de textos y matrices, para quien escribe fórmulas al estilo Excel en castellano. */
export function normalizeSeparators(formula: string): string {
  if (!formula.startsWith('=') || !formula.includes(';')) return formula;
  let out = '';
  let inStr = false;
  let inSheet = false;
  let braces = 0;
  for (const ch of formula) {
    if (ch === '"' && !inSheet) inStr = !inStr;
    else if (ch === "'" && !inStr) inSheet = !inSheet;
    else if (!inStr && !inSheet && ch === '{') braces++;
    else if (!inStr && !inSheet && ch === '}') braces--;
    out += ch === ';' && !inStr && !inSheet && braces === 0 ? ',' : ch;
  }
  return out;
}

function parseTsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let i = 0;
  let quoted = false;
  const t = text.replace(/\r\n?/g, '\n').replace(/\n$/, '');
  while (i < t.length) {
    const ch = t[i];
    if (quoted) {
      if (ch === '"' && t[i + 1] === '"') {
        cell += '"';
        i += 2;
        continue;
      }
      if (ch === '"') {
        quoted = false;
        i++;
        continue;
      }
      cell += ch;
      i++;
      continue;
    }
    if (ch === '"' && cell === '') {
      quoted = true;
      i++;
      continue;
    }
    if (ch === '\t') {
      row.push(cell);
      cell = '';
    } else if (ch === '\n') {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = '';
    } else cell += ch;
    i++;
  }
  row.push(cell);
  rows.push(row);
  return rows;
}

const escapeHtml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

export class Workbook {
  sheets: SheetMeta[];
  active = 0;
  edit: EditState | null = null;
  clipboard: InternalClipboard | null = null;
  /** Aumenta con cualquier cambio visible (para redibujar). */
  version = 0;
  /** Aumenta al cambiar el documento; permite detectar cambios posteriores al último guardado. */
  docVersion = 0;
  private selections = new Map<number, Selection>();
  private tabAnchor: number | null = null;
  private undoStack: UndoEntry[] = [];
  private redoStack: UndoEntry[] = [];
  private hfOps = 0;
  private inTx = false;
  private listeners = new Set<() => void>();

  private constructor(
    readonly hf: HyperFormula,
    sheets: SheetMeta[],
  ) {
    this.sheets = sheets;
  }

  // ---------- Construcción y serialización ----------

  static empty(): Workbook {
    return Workbook.fromData({ sheets: [{ name: 'Hoja1', cells: [] }] });
  }

  static fromData(data: WorkbookData): Workbook {
    const sheetsData = data.sheets.length ? data.sheets : [{ name: 'Hoja1', cells: [] }];
    const used = new Set<string>();
    const names = sheetsData.map((s, i) => {
      let base = (s.name || `Hoja${i + 1}`).trim().slice(0, 31) || `Hoja${i + 1}`;
      let n = base;
      let k = 2;
      while (used.has(n.toLowerCase())) n = `${base.slice(0, 28)} (${k++})`;
      used.add(n.toLowerCase());
      return n;
    });
    const hf = HyperFormula.buildEmpty(HF_CONFIG);
    for (const n of HIDDEN_NAMES) hf.addNamedExpression(n, `=${n}()`);
    const ids = names.map((n) => hf.getSheetId(hf.addSheet(n))!);
    for (const nm of data.names ?? []) {
      if (HIDDEN_NAMES.has(nm.name.toUpperCase())) continue;
      const scope = nm.scope !== undefined ? ids[nm.scope] : undefined;
      try {
        if (hf.isItPossibleToAddNamedExpression(nm.name, nm.expression, scope)) {
          hf.addNamedExpression(nm.name, nm.expression, scope);
        }
      } catch {
        /* nombre inválido: se descarta */
      }
    }
    hf.suspendEvaluation();
    sheetsData.forEach((s, i) => {
      if (s.cells.length) hf.setSheetContent(ids[i], s.cells);
    });
    hf.resumeEvaluation();
    hf.clearUndoStack();
    hf.clearRedoStack();

    const metas: SheetMeta[] = sheetsData.map((s, i) => ({
      ...emptyMeta(ids[i], names[i]),
      styles: new Map((s.styles ?? []).map(([r, c, st]) => [cellKey(r, c), st] as const)),
      colStyles: new Map(s.colStyles ?? []),
      rowStyles: new Map(s.rowStyles ?? []),
      colWidths: new Map(s.colWidths ?? []),
      rowHeights: new Map(s.rowHeights ?? []),
      merges: s.merges ?? [],
      freeze: s.freeze ?? { rows: 0, cols: 0 },
      condFormats: s.condFormats ?? [],
      showGrid: s.showGrid ?? true,
      hiddenRows: new Set(s.hiddenRows ?? []),
      hiddenCols: new Set(s.hiddenCols ?? []),
      filter: s.filter ? { range: s.filter.range, criteria: s.filter.criteria ?? {}, hidden: new Set(s.filter.hidden ?? []) } : null,
      validations: s.validations ?? [],
      charts:s.charts ?? [],
      pivot:s.pivot ?? null,
      print:s.print ?? {...DEFAULT_PRINT},
    }));
    const wb = new Workbook(hf, metas);
    wb.active = Math.min(Math.max(0, data.activeSheet ?? 0), metas.length - 1);
    return wb;
  }

  toData(): WorkbookData {
    const indexById = new Map(this.sheets.map((s, i) => [s.hfId, i]));
    return {
      activeSheet: this.active,
      names: this.hf
        .getAllNamedExpressionsSerialized()
        .filter((n) => !HIDDEN_NAMES.has(n.name.toUpperCase()))
        .map((n) => ({
          name: n.name,
          expression: String(n.expression ?? ''),
          scope: n.scope !== undefined ? indexById.get(n.scope) : undefined,
        })),
      sheets: this.sheets.map((m) => ({
        name: m.name,
        cells: this.hf.getSheetSerialized(m.hfId),
        styles: [...m.styles].map(([k, s]) => [keyRow(k), keyCol(k), s] as [number, number, CellStyle]),
        colStyles: [...m.colStyles],
        rowStyles: [...m.rowStyles],
        colWidths: [...m.colWidths],
        rowHeights: [...m.rowHeights],
        merges: [...m.merges],
        freeze: m.freeze,
        condFormats: [...m.condFormats],
        showGrid: m.showGrid,
        hiddenRows: [...m.hiddenRows],
        hiddenCols: [...m.hiddenCols],
        filter: m.filter ? { range: m.filter.range, criteria: { ...m.filter.criteria }, hidden: [...m.filter.hidden] } : null,
        validations: [...m.validations],
        charts:[...m.charts],
        pivot:m.pivot,
        print:m.print,
      })),
    };
  }

  destroy() {
    this.listeners.clear();
    this.hf.destroy();
  }

  // ---------- Suscripción ----------

  subscribe = (fn: () => void): (() => void) => {
    this.listeners.add(fn);
    return () => this.listeners.delete(fn);
  };

  getVersion = (): number => this.version;

  private emit(content = false) {
    this.version++;
    if (content) this.docVersion++;
    for (const l of this.listeners) l();
  }

  // ---------- Transacciones y deshacer ----------

  private snapshot(): Snapshot {
    return { sheets: this.sheets, active: this.active, selection: this.selection };
  }

  private restore(s: Snapshot) {
    this.sheets = s.sheets;
    this.active = Math.min(s.active, this.sheets.length - 1);
    this.selections.set(this.meta.hfId, s.selection);
  }

  private hfCall<T>(fn: () => T): T {
    const r = fn();
    this.hfOps++;
    return r;
  }

  /** Ejecuta un cambio como una sola entrada del historial. */
  transact(label: string, fn: () => void): void {
    if (this.inTx) {
      fn();
      return;
    }
    const before = this.snapshot();
    this.hfOps = 0;
    this.inTx = true;
    try {
      fn();
    } catch (e) {
      for (let i = 0; i < this.hfOps; i++) this.hf.undo();
      this.restore(before);
      this.inTx = false;
      this.emit();
      throw e;
    }
    this.inTx = false;
    const after = this.snapshot();
    if (this.hfOps === 0 && before.sheets === after.sheets && before.active === after.active) {
      this.emit();
      return;
    }
    this.undoStack.push({ label, hfOps: this.hfOps, before, after });
    if (this.undoStack.length > UNDO_LIMIT) this.undoStack.shift();
    this.redoStack = [];
    this.emit(true);
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0;
  }
  get canRedo(): boolean {
    return this.redoStack.length > 0;
  }
  get undoLabel(): string | undefined {
    return this.undoStack[this.undoStack.length - 1]?.label;
  }
  get redoLabel(): string | undefined {
    return this.redoStack[this.redoStack.length - 1]?.label;
  }

  undo() {
    this.edit = null;
    const e = this.undoStack.pop();
    if (!e) return;
    for (let i = 0; i < e.hfOps; i++) this.hf.undo();
    this.restore(e.before);
    this.redoStack.push(e);
    this.emit(true);
  }

  redo() {
    this.edit = null;
    const e = this.redoStack.pop();
    if (!e) return;
    for (let i = 0; i < e.hfOps; i++) this.hf.redo();
    this.restore(e.after);
    this.undoStack.push(e);
    this.emit(true);
  }

  private updateMeta(index: number, patch: Partial<SheetMeta>) {
    this.sheets = this.sheets.map((s, i) => (i === index ? { ...s, ...patch } : s));
  }

  // ---------- Acceso a celdas ----------

  get meta(): SheetMeta {
    return this.sheets[this.active];
  }

  addr(row: number, col: number, sheetIndex = this.active): SimpleCellAddress {
    return { sheet: this.sheets[sheetIndex].hfId, row, col };
  }

  hfRange(r: Range, sheetIndex = this.active): SimpleCellRange {
    const sheet = this.sheets[sheetIndex].hfId;
    return { start: { sheet, row: r.r1, col: r.c1 }, end: { sheet, row: r.r2, col: r.c2 } };
  }

  getValue(row: number, col: number, sheetIndex = this.active): CellValue {
    return this.hf.getCellValue(this.addr(row, col, sheetIndex));
  }

  isEmpty(row: number, col: number, sheetIndex = this.active): boolean {
    return this.hf.isCellEmpty(this.addr(row, col, sheetIndex));
  }

  styleAt(row: number, col: number, sheetIndex = this.active): CellStyle {
    return styleAt(this.sheets[sheetIndex], row, col);
  }

  getDisplay(row: number, col: number, sheetIndex = this.active): Display {
    const value = this.getValue(row, col, sheetIndex);
    if (value === null) return { text: '', kind: 'empty' };
    const numFmt = this.styleAt(row, col, sheetIndex).numFmt;
    let detailed: string | undefined;
    if (typeof value === 'number' && (!numFmt || numFmt === 'General')) {
      detailed = this.hf.getCellValueDetailedType(this.addr(row, col, sheetIndex));
    }
    return displayValue(value, numFmt, detailed);
  }

  /** Texto que se muestra al editar una celda. */
  getEditText(row: number, col: number, sheetIndex = this.active): string {
    const raw = this.hf.getCellSerialized(this.addr(row, col, sheetIndex));
    if (raw === null || raw === undefined) return '';
    if (typeof raw === 'string') return raw;
    if (typeof raw === 'boolean') return raw ? 'TRUE' : 'FALSE';
    if (typeof raw === 'number') {
      const fmt = this.styleAt(row, col, sheetIndex).numFmt;
      if (fmt && isDateFormat(fmt)) {
        const hasTime = Math.abs(raw % 1) > 1e-9;
        const hasDate = Math.abs(raw) >= 1;
        const f = hasDate ? (hasTime ? 'dd/mm/yyyy hh:mm:ss' : 'dd/mm/yyyy') : 'hh:mm:ss';
        return formatNumber(raw, f);
      }
      if (fmt && /%/.test(fmt.replace(/"[^"]*"/g, ''))) return `${roundForEdit(raw * 100)}%`;
      return roundForEdit(raw);
    }
    return String(raw);
  }

  /** Tamaño ocupado por datos (filas, columnas). */
  usedSize(sheetIndex = this.active): { rows: number; cols: number } {
    const d = this.hf.getSheetDimensions(this.sheets[sheetIndex].hfId);
    let rows = d.height;
    let cols = d.width;
    for (const m of this.sheets[sheetIndex].merges) {
      rows = Math.max(rows, m.r2 + 1);
      cols = Math.max(cols, m.c2 + 1);
    }
    return { rows, cols };
  }

  // ---------- Selección ----------

  get selection(): Selection {
    return this.selections.get(this.meta.hfId) ?? selectionAt(0, 0);
  }

  setSelection(sel: Selection) {
    this.tabAnchor = null;
    // Como en Excel, columnas o filas completas no se amplían por celdas combinadas.
    const full = isFullColumns(sel.range) || isFullRows(sel.range);
    const range = full ? sel.range : expandForMerges(this.meta, sel.range);
    this.selections.set(this.meta.hfId, { ...sel, range });
    this.emit();
  }

  selectCell(row: number, col: number, extend = false) {
    row = Math.max(0, Math.min(MAX_ROWS - 1, row));
    col = Math.max(0, Math.min(MAX_COLS - 1, col));
    if (extend) {
      const a = this.selection.active;
      this.setSelection({ active: a, focus: { row, col }, range: normalizeRange(a, { row, col }) });
      return;
    }
    const m = mergeAt(this.meta, row, col);
    if (m) {
      this.setSelection({ active: { row: m.r1, col: m.c1 }, focus: { row: m.r1, col: m.c1 }, range: m });
      return;
    }
    this.setSelection(selectionAt(row, col));
  }

  selectRange(range: Range, active?: CellPos) {
    const a = active ?? { row: range.r1, col: range.c1 };
    this.setSelection({ active: a, focus: { row: range.r2, col: range.c2 }, range });
  }

  selectAll() {
    this.selectRange({ r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }, this.selection.active);
  }

  /** Siguiente fila/columna visible en la dirección `step`; si no hay, devuelve `fallback`. */
  private visibleIndex(axis: 'row' | 'col', i: number, step: number, fallback: number): number {
    const meta = this.meta;
    const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
    const hidden = axis === 'row' ? (x: number) => isRowHidden(meta, x) : (x: number) => isColHidden(meta, x);
    if (step === 0) return i;
    while (i >= 0 && i < max && hidden(i)) i += step;
    return i < 0 || i >= max ? fallback : i;
  }

  /** Mueve la celda activa (o el extremo de la selección con extend), saltando filas y columnas ocultas. */
  move(dRow: number, dCol: number, extend = false) {
    const sel = this.selection;
    let { row, col } = extend ? sel.focus : sel.active;
    if (!extend) {
      const m = mergeAt(this.meta, row, col);
      if (m) {
        if (dRow > 0) row = m.r2;
        if (dCol > 0) col = m.c2;
      }
    }
    const tr = Math.max(0, Math.min(MAX_ROWS - 1, row + dRow));
    const tc = Math.max(0, Math.min(MAX_COLS - 1, col + dCol));
    const nr = this.visibleIndex('row', tr, Math.sign(dRow), row);
    const nc = this.visibleIndex('col', tc, Math.sign(dCol), col);
    this.selectCell(nr, nc, extend);
  }

  /** Ctrl + flecha: salta al borde del bloque de datos (ignorando lo oculto). */
  jump(dRow: number, dCol: number, extend = false) {
    const sel = this.selection;
    const start = extend ? sel.focus : sel.active;
    const used = this.usedSize();
    let { row, col } = start;
    const inBounds = (r: number, c: number) => r >= 0 && c >= 0 && r < MAX_ROWS && c < MAX_COLS;
    const filled = (r: number, c: number) => r < used.rows && c < used.cols && !this.isEmpty(r, c);
    const step = (r: number, c: number): [number, number] => [
      dRow ? this.visibleIndex('row', r + dRow, dRow, -1) : r,
      dCol ? this.visibleIndex('col', c + dCol, dCol, -1) : c,
    ];
    let [nr, nc] = step(row, col);
    if (!inBounds(nr, nc)) return;
    if (filled(row, col) && filled(nr, nc)) {
      while (inBounds(nr, nc) && filled(nr, nc)) {
        row = nr;
        col = nc;
        [nr, nc] = step(row, col);
      }
    } else {
      row = nr;
      col = nc;
      while (!filled(row, col)) {
        const beyond = (dRow > 0 && row >= used.rows) || (dCol > 0 && col >= used.cols);
        [nr, nc] = step(row, col);
        if (beyond || !inBounds(nr, nc)) {
          if (beyond) {
            row = dRow > 0 ? this.visibleIndex('row', MAX_ROWS - 1, -1, row) : row;
            col = dCol > 0 ? this.visibleIndex('col', MAX_COLS - 1, -1, col) : col;
          }
          break;
        }
        row = nr;
        col = nc;
      }
    }
    this.selectCell(row, col, extend);
  }

  /** Enter/Tab dentro de una selección de varias celdas recorre la selección. */
  moveWithinSelection(dir: MoveDir) {
    const sel = this.selection;
    const r = sel.range;
    const multi = r.r1 !== r.r2 || r.c1 !== r.c2;
    const merged = mergeAt(this.meta, sel.active.row, sel.active.col);
    if (!multi || (merged && merged.r1 === r.r1 && merged.r2 === r.r2 && merged.c1 === r.c1 && merged.c2 === r.c2)) {
      const anchor = this.tabAnchor;
      if (dir === 'down' && anchor !== null) {
        const next = (merged ? merged.r2 : sel.active.row) + 1;
        this.selectCell(this.visibleIndex('row', Math.min(MAX_ROWS - 1, next), 1, sel.active.row), anchor);
        return;
      }
      const d = { down: [1, 0], up: [-1, 0], right: [0, 1], left: [0, -1], none: [0, 0] }[dir];
      this.move(d[0], d[1]);
      // Excel: después de Tab… Enter vuelve a la columna donde empezó la carga de la fila.
      if (dir === 'right') this.tabAnchor = anchor ?? sel.active.col;
      return;
    }
    let { row, col } = sel.active;
    const h = rangeRows(r);
    const w = rangeCols(r);
    let idx = dir === 'down' || dir === 'up' ? (col - r.c1) * h + (row - r.r1) : (row - r.r1) * w + (col - r.c1);
    const total = h * w;
    const meta = this.meta;
    for (let tries = 0; tries < Math.min(total, 100_000); tries++) {
      idx = (idx + (dir === 'up' || dir === 'left' ? -1 : 1) + total) % total;
      if (dir === 'down' || dir === 'up') {
        col = r.c1 + Math.floor(idx / h);
        row = r.r1 + (idx % h);
      } else {
        row = r.r1 + Math.floor(idx / w);
        col = r.c1 + (idx % w);
      }
      if (!isRowHidden(meta, row) && !isColHidden(meta, col)) break;
    }
    this.selections.set(this.meta.hfId, { ...sel, active: { row, col } });
    this.emit();
  }

  setActiveSheet(index: number) {
    if (index < 0 || index >= this.sheets.length || index === this.active) return;
    this.edit = null;
    this.active = index;
    this.emit();
  }

  // ---------- Edición ----------

  beginEdit(opts: { text?: string; mode?: 'enter' | 'edit'; origin?: 'cell' | 'bar'; caret?: number } = {}) {
    const { row, col } = this.selection.active;
    const text = opts.text ?? this.getEditText(row, col);
    this.edit = {
      row,
      col,
      text,
      caret: opts.caret ?? text.length,
      mode: opts.mode ?? (opts.text !== undefined ? 'enter' : 'edit'),
      origin: opts.origin ?? 'cell',
      point: null,
    };
    this.emit();
  }

  updateEdit(patch: Partial<EditState>) {
    if (!this.edit) return;
    this.edit = { ...this.edit, ...patch };
    this.emit();
  }

  cancelEdit() {
    if (!this.edit) return;
    this.edit = null;
    this.emit();
  }

  /**
   * Confirma la edición; con fillSelection escribe en toda la selección (Ctrl+Enter).
   * Si la celda tiene validación y el valor no la cumple, se revierte y se lanza ValidationError
   * (la edición queda abierta); con force se acepta igual (respuesta "Sí" a una advertencia).
   */
  commitEdit(dir: MoveDir = 'down', fillSelection = false, force = false) {
    const e = this.edit;
    if (!e) return;
    this.edit = null;
    const original = this.getEditText(e.row, e.col);
    const before = this.docVersion;
    if (fillSelection) this.setRangeInput(this.selection.range, e.text);
    else if (e.text !== original) this.setCellInput(e.row, e.col, e.text);
    const changed = this.docVersion !== before;
    if (changed && !force) {
      const target = fillSelection ? this.clampToUsed(this.selection.range, true) : singleRange(e.row,e.col);
      let invalid: ValidationRule | undefined;
      outer: for (let row = target.r1; row <= target.r2; row++) {
        for (let col = target.c1; col <= target.c2; col++) {
          const rule = validationAt(this, row, col);
          if (rule && !isValid(this, rule, row, col)) { invalid = rule; break outer; }
        }
      }
      if (invalid) {
        this.undo();
        this.redoStack.pop();
        this.edit = e;
        this.emit();
        throw new ValidationError(invalid, dir, fillSelection);
      }
    }
    if (dir !== 'none') this.moveWithinSelection(dir);
    else this.emit();
  }

  private contentFor(text: string, row: number, col: number): RawCellContent {
    if (text === '') return null;
    const fmt = this.styleAt(row, col).numFmt;
    if (fmt === '@' && !text.startsWith("'")) return `'${text}`;
    if (text.startsWith('=')) return normalizeSeparators(text);
    return text;
  }

  /** Después de escribir un dato, aplica el formato que corresponde (fecha, %, moneda) como hace Excel. */
  private autoFormat(cells: CellPos[]) {
    const meta = this.meta;
    const changes: Array<[number, string]> = [];
    for (const { row, col } of cells) {
      const st = styleAt(meta, row, col);
      if (st.numFmt && st.numFmt !== 'General') continue;
      const a = this.addr(row, col);
      if (this.hf.doesCellHaveFormula(a)) continue;
      const v = this.hf.getCellValue(a);
      if (typeof v !== 'number') continue;
      const t = this.hf.getCellValueDetailedType(a);
      let fmt = DEFAULT_FORMATS[t];
      if (!fmt) continue;
      if (t === 'NUMBER_PERCENT') fmt = Number.isInteger(Math.round(v * 1e6) / 1e4) ? '0%' : '0.00%';
      changes.push([cellKey(row, col), fmt]);
    }
    if (!changes.length) return;
    const styles = new Map(meta.styles);
    for (const [k, fmt] of changes) styles.set(k, { ...styles.get(k), numFmt: fmt });
    this.updateMeta(this.active, { styles });
  }

  setCellInput(row: number, col: number, text: string) {
    this.transact('Escribir', () => {
      this.hfCall(() => this.hf.setCellContents(this.addr(row, col), [[this.contentFor(text, row, col)]]));
      this.autoFormat([{ row, col }]);
    });
  }

  /** Ctrl+Enter: escribe el mismo dato en todo el rango; las fórmulas ajustan sus referencias relativas. */
  setRangeInput(range: Range, text: string) {
    const r = this.clampToUsed(range, true);
    const { row, col } = this.selection.active;
    this.transact('Escribir', () => {
      this.hfCall(() => this.hf.setCellContents(this.addr(row, col), [[this.contentFor(text, row, col)]]));
      if (rangeRows(r) * rangeCols(r) > 1) {
        const data = this.hf.getFillRangeData(this.hfRange(singleRange(row, col)), this.hfRange(r));
        this.hfCall(() => this.hf.setCellContents(this.addr(r.r1, r.c1), data));
      }
      const cells: CellPos[] = [];
      for (let rr = r.r1; rr <= r.r2; rr++) for (let cc = r.c1; cc <= r.c2; cc++) cells.push({ row: rr, col: cc });
      this.autoFormat(cells);
    });
  }

  /** Recorta selecciones de columnas/filas completas al área usada. */
  clampToUsed(range: Range, keepActive = false): Range {
    const used = this.usedSize();
    const r = { ...range };
    if (isFullColumns(range)) r.r2 = Math.max(0, used.rows - 1);
    if (isFullRows(range)) r.c2 = Math.max(0, used.cols - 1);
    if (keepActive) {
      const a = this.selection.active;
      r.r2 = Math.max(r.r2, a.row);
      r.c2 = Math.max(r.c2, a.col);
    }
    return r;
  }

  clearContents(range = this.selection.range) {
    const r = this.clampToUsed(range);
    const used = this.usedSize();
    if (r.r1 >= used.rows || r.c1 >= used.cols) return;
    const h = Math.min(r.r2, used.rows - 1) - r.r1 + 1;
    const w = Math.min(r.c2, used.cols - 1) - r.c1 + 1;
    if (h <= 0 || w <= 0) return;
    const filtered = this.meta.filter?.hidden ?? new Set<number>();
    const segments: Array<[number, number]> = [];
    for (let row = r.r1; row < r.r1 + h; row++) {
      if (filtered.has(row)) continue;
      const last = segments[segments.length - 1];
      if (last && last[1] === row - 1) last[1] = row;
      else segments.push([row, row]);
    }
    this.transact('Borrar contenido', () => {
      for (const [a, b] of segments) {
        const empty: RawCellContent[][] = Array.from({ length: b - a + 1 }, () => Array<RawCellContent>(w).fill(null));
        this.hfCall(() => this.hf.setCellContents(this.addr(a, r.c1), empty));
      }
    });
  }

  clearFormats(range = this.selection.range) {
    this.transact('Borrar formato', () => this.updateMeta(this.active, clearStyles(this.meta, range)));
  }

  clearAll(range = this.selection.range) {
    this.transact('Borrar todo', () => {
      this.clearContents(range);
      this.clearFormats(range);
    });
  }

  // ---------- Formato ----------

  applyStyle(label: string, mut: StyleMutator, range = this.selection.range) {
    this.transact(label, () => this.updateMeta(this.active, patchStyles(this.meta, range, mut)));
  }

  setStyleProp<K extends keyof CellStyle>(key: K, value: CellStyle[K], label = 'Formato') {
    this.applyStyle(label, (s) => ({ ...s, [key]: value }));
  }

  toggleStyle(key: 'bold' | 'italic' | 'underline' | 'strike' | 'wrap') {
    const { row, col } = this.selection.active;
    const next = !this.styleAt(row, col)[key];
    const labels = { bold: 'Negrita', italic: 'Cursiva', underline: 'Subrayado', strike: 'Tachado', wrap: 'Ajustar texto' };
    this.setStyleProp(key, next, labels[key]);
  }

  setNumFmt(fmt: string) {
    this.setStyleProp('numFmt', fmt === 'General' ? undefined : fmt, 'Formato de número');
  }

  changeDecimals(delta: number) {
    const { row, col } = this.selection.active;
    const v = this.getValue(row, col);
    const fmt = changeDecimals(this.styleAt(row, col).numFmt, delta, typeof v === 'number' ? v : 0);
    this.setStyleProp('numFmt', fmt, delta > 0 ? 'Aumentar decimales' : 'Disminuir decimales');
  }

  applyBorders(preset: BorderPreset, color = '#000000') {
    const range = this.selection.range;
    const thin: BorderSide = { style: 'thin', color };
    const thick: BorderSide = { style: 'medium', color };
    this.applyStyle('Bordes', (s, r, c) => {
      const b = { ...s.border };
      const top = r === -1 ? false : r === range.r1;
      const bottom = r === -1 ? false : r === range.r2;
      const left = c === -1 ? false : c === range.c1;
      const right = c === -1 ? false : c === range.c2;
      switch (preset) {
        case 'none':
          return { ...s, border: undefined };
        case 'all':
          return { ...s, border: { top: thin, bottom: thin, left: thin, right: thin } };
        case 'inside':
          if (!top) b.top = thin;
          if (!bottom) b.bottom = thin;
          if (!left) b.left = thin;
          if (!right) b.right = thin;
          break;
        case 'outline':
        case 'thickOutline': {
          const side = preset === 'outline' ? thin : thick;
          if (top) b.top = side;
          if (bottom) b.bottom = side;
          if (left) b.left = side;
          if (right) b.right = side;
          break;
        }
        case 'top':
          if (top) b.top = thin;
          break;
        case 'bottom':
          if (bottom) b.bottom = thin;
          break;
        case 'left':
          if (left) b.left = thin;
          break;
        case 'right':
          if (right) b.right = thin;
          break;
      }
      return { ...s, border: b };
    });
  }

  // ---------- Combinar celdas ----------

  canUnmerge(range = this.selection.range): boolean {
    return this.meta.merges.some((m) => m.r1 >= range.r1 && m.r2 <= range.r2 && m.c1 >= range.c1 && m.c2 <= range.c2);
  }

  /** ¿Hay datos fuera de la celda superior izquierda que se perderían al combinar? */
  mergeLosesData(range = this.selection.range): boolean {
    const r = this.clampToUsed(range);
    const used = this.usedSize();
    for (let row = r.r1; row <= Math.min(r.r2, used.rows - 1); row++) {
      for (let col = r.c1; col <= Math.min(r.c2, used.cols - 1); col++) {
        if ((row !== r.r1 || col !== r.c1) && !this.isEmpty(row, col)) return true;
      }
    }
    return false;
  }

  mergeCells(range = this.selection.range, center = true) {
    if (rangeRows(range) * rangeCols(range) <= 1 || isFullColumns(range) || isFullRows(range)) return;
    this.transact('Combinar celdas', () => {
      if (this.mergeLosesData(range)) {
        const r = this.clampToUsed(range);
        const h = rangeRows(r);
        const w = rangeCols(r);
        const data: RawCellContent[][] = Array.from({ length: h }, (_, i) =>
          Array.from({ length: w }, (_, j) => (i === 0 && j === 0 ? this.hf.getCellSerialized(this.addr(r.r1, r.c1)) : null)),
        );
        this.hfCall(() => this.hf.setCellContents(this.addr(r.r1, r.c1), data));
      }
      this.updateMeta(this.active, { merges: [...mergesWithout(this.meta, range), range] });
      if (center) this.updateMeta(this.active, patchStyles(this.meta, singleRange(range.r1, range.c1), (s) => ({ ...s, hAlign: 'center' })));
    });
    this.selectRange(range);
  }

  unmergeCells(range = this.selection.range) {
    this.transact('Separar celdas', () => this.updateMeta(this.active, { merges: mergesWithout(this.meta, range) }));
  }

  // ---------- Filas y columnas ----------

  insert(axis: Axis, at: number, n: number) {
    this.transact(axis === 'row' ? 'Insertar filas' : 'Insertar columnas', () => {
      const id = this.meta.hfId;
      this.hfCall(() => (axis === 'row' ? this.hf.addRows(id, [at, n]) : this.hf.addColumns(id, [at, n])));
      this.sheets = this.sheets.map((s, i) => (i === this.active ? insertInMeta(s, axis, at, n) : s));
      this.shiftPivotSources(axis,at,n,false);
    });
  }

  remove(axis: Axis, at: number, n: number) {
    this.transact(axis === 'row' ? 'Eliminar filas' : 'Eliminar columnas', () => {
      const id = this.meta.hfId;
      const dims = this.hf.getSheetDimensions(id);
      const limit = axis === 'row' ? dims.height : dims.width;
      const count = Math.min(n, Math.max(0, limit - at));
      if (count > 0) {
        this.hfCall(() => (axis === 'row' ? this.hf.removeRows(id, [at, count]) : this.hf.removeColumns(id, [at, count])));
      }
      this.sheets = this.sheets.map((s, i) => (i === this.active ? deleteInMeta(s, axis, at, n) : s));
      this.shiftPivotSources(axis,at,n,true);
    });
    const sel = this.selection;
    this.selectCell(Math.min(sel.active.row, MAX_ROWS - 1), Math.min(sel.active.col, MAX_COLS - 1));
  }

  setSizes(axis: Axis, indexes: number[], size: number | null) {
    const meta = this.meta;
    const map = new Map(axis === 'col' ? meta.colWidths : meta.rowHeights);
    for (const i of indexes) {
      if (size === null) map.delete(i);
      else map.set(i, Math.max(axis === 'col' ? 8 : 6, Math.round(size)));
    }
    this.transact(axis === 'col' ? 'Ancho de columna' : 'Alto de fila', () =>
      this.updateMeta(this.active, axis === 'col' ? { colWidths: map } : { rowHeights: map }),
    );
  }

  setFreeze(rows: number, cols: number) {
    this.transact('Inmovilizar', () => this.updateMeta(this.active, { freeze: { rows, cols } }));
  }

  private shiftPivotSources(axis:Axis,at:number,n:number,remove:boolean) {
    const name=this.meta.name;
    this.sheets=this.sheets.map(sheet=>{
      const p=sheet.pivot;
      if(!p || p.sourceSheet!==name) return sheet;
      const range=remove?shiftRangeDelete(p.range,axis,at,n):shiftRangeInsert(p.range,axis,at,n);
      const field=(c:number)=>axis!=='col'?c:remove?(c>=at+n?c-n:c):c>=at?c+n:c;
      const used=[...p.rowFields,p.valueField,...(p.columnField===null?[]:[p.columnField]),...(p.filter?[p.filter.col]:[])];
      const invalid=p.invalid || !range || (remove && (axis==='col'?used.some(c=>c>=at && c<at+n):p.range.r1>=at && p.range.r1<at+n));
      return {...sheet,pivot:{...p,range:range ?? p.range,invalid:!!invalid,rowFields:p.rowFields.map(field),
        valueField:field(p.valueField),columnField:p.columnField===null?null:field(p.columnField),
        filter:p.filter?{...p.filter,col:field(p.filter.col)}:undefined}};
    });
  }

  saveChart(chart:Omit<ChartSpec,'id'> & {id?:string}) {
    if(chart.id && !this.meta.charts.some(c=>c.id===chart.id)) throw new WorkbookError('Ese gráfico ya no existe.');
    if(!chart.id && this.meta.charts.length>=20) throw new WorkbookError('Cada hoja admite hasta 20 gráficos.');
    const item:ChartSpec={...chart,id:chart.id ?? newRuleId()};
    chartData(this,item);
    this.transact(chart.id?'Editar gráfico':'Insertar gráfico',()=>{
      this.updateMeta(this.active,{charts:chart.id
        ? this.meta.charts.map(c=>c.id===chart.id?item:c) : [...this.meta.charts,item]});
    });
    return item.id;
  }

  removeChart(id:string) {
    this.transact('Eliminar gráfico',()=>this.updateMeta(this.active,{charts:this.meta.charts.filter(c=>c.id!==id)}));
  }

  setPrintSettings(settings:PrintSettings) {
    if(settings.area && !validRange(settings.area)) throw new WorkbookError('Área de impresión inválida.');
    this.transact('Configurar impresión',()=>this.updateMeta(this.active,{print:settings}));
  }

  /** Una tabla dinámica posee su propia hoja; no se sobrescriben celdas de otra hoja. */
  createPivot(spec:PivotSpec) {
    const result=pivotData(this,spec);
    this.transact('Crear tabla dinámica',()=>{
      this.addSheet(this.uniqueSheetName('Resumen'));
      this.hfCall(()=>this.hf.setSheetContent(this.meta.hfId,result.cells));
      this.stylePivot(spec,result.cells);
    });
    return result.sourceRows;
  }

  refreshPivot(spec=this.meta.pivot) {
    if(!spec) throw new WorkbookError('Esta hoja no es una tabla dinámica de ZCalc.');
    if(spec.sourceSheet===this.meta.name) throw new WorkbookError('El origen no puede ser la propia tabla dinámica.');
    const result=pivotData(this,spec);
    this.transact('Actualizar tabla dinámica',()=>{
      this.hfCall(()=>this.hf.setSheetContent(this.meta.hfId,result.cells));
      this.stylePivot(spec,result.cells);
    });
    return result.sourceRows;
  }

  private stylePivot(spec:PivotSpec,cells:(string|number|null)[][]) {
    const styles=new Map<number,CellStyle>();
    const last=cells.length-1,width=cells[0].length;
    for(const row of [0,last]) for(let c=0;c<width;c++) styles.set(cellKey(row,c),{
      bold:true,fill:row===0?'#1E6B45':'#E3F1E9',color:row===0?'#FFFFFF':'#163D2A',
    });
    const colStyles=new Map<number,CellStyle>();
    for(let c=spec.rowFields.length;c<width;c++) colStyles.set(c,{numFmt:spec.aggregate==='count'?'0':'#,##0.00'});
    this.updateMeta(this.active,{pivot:spec,styles,colStyles,rowStyles:new Map(),merges:[],
      validations:[],condFormats:[],filter:null,hiddenRows:new Set(),hiddenCols:new Set(),
      rowHeights:new Map(),colWidths:new Map(Array.from({length:width},(_,c)=>[c,c<spec.rowFields.length?150:125])),
      freeze:{rows:1,cols:spec.rowFields.length}});
    this.selections.set(this.meta.hfId,selectionAt(0,0));
  }

  toggleGrid() {
    this.transact('Líneas de cuadrícula', () => this.updateMeta(this.active, { showGrid: !this.meta.showGrid }));
  }

  // ---------- Hojas ----------

  private uniqueSheetName(base: string): string {
    const taken = new Set(this.sheets.map((s) => s.name.toLowerCase()));
    if (!taken.has(base.toLowerCase())) return base;
    let i = 2;
    const m = /^(.*?)(\d+)$/.exec(base);
    const stem = m ? m[1] : `${base} `;
    if (m) i = parseInt(m[2], 10) + 1;
    while (taken.has(`${stem}${i}`.toLowerCase())) i++;
    return `${stem}${i}`;
  }

  addSheet(name?: string, at = this.active + 1): number {
    const n = this.uniqueSheetName(name ?? `Hoja${this.sheets.length + 1}`);
    this.transact('Insertar hoja', () => {
      const created = this.hfCall(() => this.hf.addSheet(n));
      const id = this.hf.getSheetId(created)!;
      const sheets = [...this.sheets];
      sheets.splice(at, 0, emptyMeta(id, created));
      this.sheets = sheets;
      this.active = at;
    });
    return at;
  }

  duplicateSheet(index = this.active) {
    const src = this.sheets[index];
    const name = this.uniqueSheetName(`${src.name} (2)`.slice(0, 31));
    this.transact('Duplicar hoja', () => {
      const created = this.hfCall(() => this.hf.addSheet(name));
      const id = this.hf.getSheetId(created)!;
      this.hfCall(() => this.hf.setSheetContent(id, this.hf.getSheetSerialized(src.hfId)));
      const sheets = [...this.sheets];
      sheets.splice(index + 1, 0, { ...src, hfId: id, name: created });
      this.sheets = sheets;
      this.active = index + 1;
    });
  }

  removeSheet(index = this.active) {
    if (this.sheets.length <= 1) throw new WorkbookError('El libro debe tener al menos una hoja.');
    const meta = this.sheets[index];
    this.transact('Eliminar hoja', () => {
      this.hfCall(() => this.hf.removeSheet(meta.hfId));
      this.sheets = this.sheets.filter((_, i) => i !== index);
      this.sheets=this.sheets.map(s=>s.pivot?.sourceSheet===meta.name?{...s,pivot:{...s.pivot,invalid:true}}:s);
      this.active = Math.max(0, Math.min(this.active >= index ? this.active - 1 : this.active, this.sheets.length - 1));
    });
  }

  renameSheet(index: number, name: string) {
    const n = name.trim();
    const meta = this.sheets[index];
    if (!n || n === meta.name) return;
    if (/[\\/?*[\]:]/.test(n) || n.length > 31) {
      throw new WorkbookError('El nombre no puede superar 31 caracteres ni contener \\ / ? * [ ] :');
    }
    if (!this.hf.isItPossibleToRenameSheet(meta.hfId, n)) throw new WorkbookError(`Ya existe una hoja llamada "${n}".`);
    this.transact('Cambiar nombre de hoja', () => {
      this.hfCall(() => this.hf.renameSheet(meta.hfId, n));
      this.updateMeta(index, { name: n });
      this.sheets=this.sheets.map(s=>s.pivot?.sourceSheet===meta.name?{...s,pivot:{...s.pivot,sourceSheet:n}}:s);
    });
  }

  moveSheet(from: number, to: number) {
    if (to < 0 || to >= this.sheets.length || from === to) return;
    const activeId = this.meta.hfId;
    this.transact('Mover hoja', () => {
      const sheets = [...this.sheets];
      const [s] = sheets.splice(from, 1);
      sheets.splice(to, 0, s);
      this.sheets = sheets;
      this.active = sheets.findIndex((x) => x.hfId === activeId);
    });
  }

  // ---------- Nombres definidos ----------

  listNames(): Array<{ name: string; expression: string }> {
    return this.hf
      .getAllNamedExpressionsSerialized()
      .filter((n) => !HIDDEN_NAMES.has(n.name.toUpperCase()) && n.scope === undefined)
      .map((n) => ({ name: n.name, expression: String(n.expression ?? '') }));
  }

  defineName(name: string, rangeText?: string) {
    const n = name.trim();
    if (!/^[A-Za-z_\u00C0-\u024F][A-Za-z0-9_.\u00C0-\u024F]*$/.test(n) || /^[A-Za-z]{1,3}\d+$/.test(n)) {
      throw new WorkbookError('Nombre inválido: debe empezar con una letra y no puede parecerse a una referencia de celda.');
    }
    let expression: string;
    if (rangeText) {
      const parsed = this.parseRefWithSheet(rangeText);
      if (!parsed) throw new WorkbookError('Referencia inválida.');
      expression = `=${quoteSheetName(this.sheets[parsed.sheet].name)}!${absRangeName(parsed.range)}`;
    } else {
      expression = `=${quoteSheetName(this.meta.name)}!${absRangeName(this.selection.range)}`;
    }
    if (this.hf.getNamedExpression(n)) {
      this.transact('Modificar nombre', () => this.hfCall(() => this.hf.changeNamedExpression(n, expression)));
      return;
    }
    if (!this.hf.isItPossibleToAddNamedExpression(n, expression)) throw new WorkbookError('No se puede definir ese nombre.');
    this.transact('Definir nombre', () => this.hfCall(() => this.hf.addNamedExpression(n, expression)));
  }

  removeName(name: string) {
    this.transact('Eliminar nombre', () => this.hfCall(() => this.hf.removeNamedExpression(name)));
  }

  /** Interpreta "Hoja2!A1:B3" o "A1:B3" (hoja activa), o un nombre definido. */
  parseRefWithSheet(text: string): { sheet: number; range: Range } | null {
    const t = text.trim();
    const bang = t.lastIndexOf('!');
    if (bang > 0) {
      const sheetName = t.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
      const idx = this.sheets.findIndex((s) => s.name.toLowerCase() === sheetName.toLowerCase());
      const range = parseRange(t.slice(bang + 1));
      return idx >= 0 && range ? { sheet: idx, range } : null;
    }
    const range = parseRange(t);
    if (range) return { sheet: this.active, range };
    const named = this.hf.getNamedExpressionFormula(t);
    if (named) return this.parseRefWithSheet(named.replace(/^=/, ''));
    return null;
  }

  // ---------- Formato condicional ----------

  setCondFormats(rules: CondRule[]) {
    this.transact('Formato condicional', () => this.updateMeta(this.active, { condFormats: rules }));
  }

  // ---------- Portapapeles ----------

  /** Copia la selección; devuelve texto TSV y HTML para el portapapeles del sistema. */
  copy(cut = false): { text: string; html: string } {
    const range = this.clampToUsed(this.selection.range, true);
    const hidden = this.hiddenIn(range);
    if (hidden.rows.size || hidden.cols.size) {
      if (cut) throw new WorkbookError('No se puede cortar una selección con celdas ocultas. Copiá las visibles o quitá el filtro antes de moverlas.');
      return this.copyVisible(range, hidden);
    }
    const hfRange = this.hfRange(range);
    const values = cut ? this.hf.cut(hfRange) : this.hf.copy(hfRange);
    const rows: string[] = [];
    const htmlRows: string[] = [];
    const styles: (CellStyle | undefined)[][] = [];
    for (let r = range.r1; r <= range.r2; r++) {
      const cells: string[] = [];
      const htmlCells: string[] = [];
      const st: (CellStyle | undefined)[] = [];
      for (let c = range.c1; c <= range.c2; c++) {
        const d = this.getDisplay(r, c);
        const s = this.styleAt(r, c);
        st.push(cleanStyle(s));
        cells.push(/[\t\n"]/.test(d.text) ? `"${d.text.replace(/"/g, '""')}"` : d.text);
        const css: string[] = [];
        if (s.bold) css.push('font-weight:bold');
        if (s.italic) css.push('font-style:italic');
        if (s.color) css.push(`color:${s.color}`);
        if (s.fill) css.push(`background:${s.fill}`);
        if (s.hAlign) css.push(`text-align:${s.hAlign}`);
        htmlCells.push(`<td${css.length ? ` style="${css.join(';')}"` : ''}>${escapeHtml(d.text)}</td>`);
      }
      rows.push(cells.join('\t'));
      htmlRows.push(`<tr>${htmlCells.join('')}</tr>`);
      styles.push(st);
    }
    const text = rows.join('\n');
    this.clipboard = { hfSheet: this.meta.hfId, range, cut, text, values, styles };
    this.emit();
    return { text, html: `<table>${htmlRows.join('')}</table>` };
  }

  /** Filas y columnas ocultas dentro de un rango. */
  hiddenIn(range: Range): { rows: Set<number>; cols: Set<number> } {
    const rows = new Set<number>();
    const cols = new Set<number>();
    for (const r of hiddenRowsOf(this.meta)) if (r >= range.r1 && r <= range.r2) rows.add(r);
    for (const c of this.meta.hiddenCols) if (c >= range.c1 && c <= range.c2) cols.add(c);
    return { rows, cols };
  }

  /** Como en Excel con filtros: se copian solo las celdas visibles (como valores). */
  private copyVisible(range: Range, hidden: { rows: Set<number>; cols: Set<number> }): { text: string; html: string } {
    const lines: string[] = [];
    const htmlRows: string[] = [];
    for (let r = range.r1; r <= range.r2; r++) {
      if (hidden.rows.has(r)) continue;
      const cells: string[] = [];
      for (let c = range.c1; c <= range.c2; c++) {
        if (hidden.cols.has(c)) continue;
        const t = this.getDisplay(r, c).text;
        cells.push(/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);
      }
      lines.push(cells.join('\t'));
      htmlRows.push(`<tr>${cells.map((t) => `<td>${escapeHtml(t)}</td>`).join('')}</tr>`);
    }
    this.clipboard = null;
    this.hf.clearClipboard();
    this.emit();
    return { text: lines.join('\n'), html: `<table>${htmlRows.join('')}</table>` };
  }

  clearClipboardMark() {
    if (!this.clipboard) return;
    this.clipboard = null;
    this.hf.clearClipboard();
    this.emit();
  }

  /** Pega texto del portapapeles. Si coincide con la última copia interna, pega fórmulas y formato. */
  paste(text: string, valuesOnly = false) {
    const cb = this.clipboard;
    const normalize = (s: string) => s.replace(/\r\n?/g, '\n').replace(/\n$/, '');
    if (cb && normalize(cb.text) === normalize(text) && (valuesOnly || !this.hf.isClipboardEmpty())) {
      this.pasteInternal(cb, valuesOnly);
      return;
    }
    const data = parseTsv(text);
    const h = data.length;
    const w = Math.max(...data.map((r) => r.length));
    const sel = this.selection.range;
    const target = this.tileTarget(sel, h, w);
    this.transact('Pegar', () => {
      const tiles: CellPos[] = [];
      for (let r = target.r1; r <= target.r2; r += h) for (let c = target.c1; c <= target.c2; c += w) tiles.push({ row: r, col: c });
      for (const t of tiles) {
        const contents = data.map((row, i) =>
          Array.from({ length: w }, (_, j) => this.contentFor(row[j] ?? '', t.row + i, t.col + j)),
        );
        this.hfCall(() => this.hf.setCellContents(this.addr(t.row, t.col), contents));
      }
      const cells: CellPos[] = [];
      for (let r = target.r1; r <= target.r2; r++) for (let c = target.c1; c <= target.c2; c++) cells.push({ row: r, col: c });
      if (cells.length <= 50_000) this.autoFormat(cells);
    });
    this.selectRange(target);
  }

  /** Si la selección es múltiplo exacto del bloque copiado, se repite el bloque. */
  private tileTarget(sel: Range, h: number, w: number): Range {
    const sh = rangeRows(sel);
    const sw = rangeCols(sel);
    if (!isFullColumns(sel) && !isFullRows(sel) && sh % h === 0 && sw % w === 0 && (sh > h || sw > w)) return sel;
    return { r1: sel.r1, c1: sel.c1, r2: Math.min(MAX_ROWS - 1, sel.r1 + h - 1), c2: Math.min(MAX_COLS - 1, sel.c1 + w - 1) };
  }

  private pasteInternal(cb: InternalClipboard, valuesOnly: boolean) {
    const h = rangeRows(cb.range);
    const w = rangeCols(cb.range);
    const target = cb.cut ? this.tileTarget(singleRange(this.selection.range.r1, this.selection.range.c1), h, w) : this.tileTarget(this.selection.range, h, w);
    const srcIndex = this.sheets.findIndex((s) => s.hfId === cb.hfSheet);
    this.transact(cb.cut ? 'Mover' : 'Pegar', () => {
      for (let r = target.r1; r <= target.r2; r += h) {
        for (let c = target.c1; c <= target.c2; c += w) {
          if (valuesOnly) {
            const vals: RawCellContent[][] = cb.values.map((row) =>
              row.map((v) => (v instanceof DetailedCellError ? v.value : typeof v === 'string' && /^[=']/.test(v) ? `'${v}` : v)),
            );
            this.hfCall(() => this.hf.setCellContents(this.addr(r, c), vals));
          } else if (!this.hf.isClipboardEmpty()) {
            this.hfCall(() => this.hf.paste(this.addr(r, c)));
          }
        }
      }
      if (!valuesOnly) {
        let srcMeta = srcIndex >= 0 ? this.sheets[srcIndex] : undefined;
        if (cb.cut && srcMeta) {
          const cleared = clearStyles(srcMeta, cb.range);
          this.updateMeta(srcIndex, cleared);
          srcMeta = this.sheets[srcIndex];
        }
        const styles = new Map(this.meta.styles);
        for (let r = target.r1; r <= target.r2; r++) {
          for (let c = target.c1; c <= target.c2; c++) {
            const s = cb.styles[(r - target.r1) % h][(c - target.c1) % w];
            if (s) styles.set(cellKey(r, c), s);
            else styles.delete(cellKey(r, c));
          }
        }
        this.updateMeta(this.active, { styles });
      }
    });
    if (cb.cut) this.clipboard = null;
    this.selectRange(target);
  }

  // ---------- Rellenar ----------

  /** Rellena `target` (que contiene a `source`) como el controlador de relleno de Excel. */
  fill(source: Range, target: Range, series = true) {
    if (target.r1 === source.r1 && target.r2 === source.r2 && target.c1 === source.c1 && target.c2 === source.c2) return;
    let ext: Range;
    let dir: 'down' | 'up' | 'right' | 'left';
    if (target.r2 > source.r2) {
      ext = { ...source, r1: source.r2 + 1, r2: target.r2 };
      dir = 'down';
    } else if (target.r1 < source.r1) {
      ext = { ...source, r1: target.r1, r2: source.r1 - 1 };
      dir = 'up';
    } else if (target.c2 > source.c2) {
      ext = { ...source, c1: source.c2 + 1, c2: target.c2 };
      dir = 'right';
    } else {
      ext = { ...source, c1: target.c1, c2: source.c1 - 1 };
      dir = 'left';
    }
    const data = this.hf.getFillRangeData(this.hfRange(source), this.hfRange(ext), dir === 'up' || dir === 'left');
    if (series) this.applySeries(source, ext, dir, data);
    const h = rangeRows(source);
    const w = rangeCols(source);
    this.transact('Rellenar', () => {
      this.hfCall(() => this.hf.setCellContents(this.addr(ext.r1, ext.c1), data));
      const styles = new Map(this.meta.styles);
      for (let r = ext.r1; r <= ext.r2; r++) {
        for (let c = ext.c1; c <= ext.c2; c++) {
          const sr = source.r1 + ((((r - source.r1) % h) + h) % h);
          const sc = source.c1 + ((((c - source.c1) % w) + w) % w);
          const s = this.meta.styles.get(cellKey(sr, sc));
          if (s) styles.set(cellKey(r, c), s);
          else styles.delete(cellKey(r, c));
        }
      }
      this.updateMeta(this.active, { styles });
    });
    this.selectRange(target, this.selection.active);
  }

  /** Detecta series (1,2,3…, fechas, "Item 1") y sobrescribe los datos de relleno. */
  private applySeries(source: Range, ext: Range, dir: 'down' | 'up' | 'right' | 'left', data: RawCellContent[][]) {
    const vertical = dir === 'down' || dir === 'up';
    const lines = vertical ? rangeCols(source) : rangeRows(source);
    const len = vertical ? rangeRows(source) : rangeCols(source);
    const extLen = vertical ? rangeRows(ext) : rangeCols(ext);
    const backwards = dir === 'up' || dir === 'left';
    for (let l = 0; l < lines; l++) {
      const raws: RawCellContent[] = [];
      for (let i = 0; i < len; i++) {
        const r = vertical ? source.r1 + i : source.r1 + l;
        const c = vertical ? source.c1 + l : source.c1 + i;
        const a = this.addr(r, c);
        if (this.hf.doesCellHaveFormula(a)) raws.push(this.hf.getCellFormula(a) ?? null);
        else {
          const v = this.hf.getCellValue(a);
          raws.push(v instanceof DetailedCellError ? null : v);
        }
      }
      let gen: ((k: number) => RawCellContent) | null = null;
      if (raws.every((v) => typeof v === 'number')) {
        const nums = raws as number[];
        const r0 = vertical ? source.r1 : source.r1 + l;
        const c0 = vertical ? source.c1 + l : source.c1;
        const isDate = isDateFormat(this.styleAt(r0, c0).numFmt);
        if (nums.length >= 2) {
          const step = (nums[nums.length - 1] - nums[0]) / (nums.length - 1);
          gen = (k) => (backwards ? nums[0] - step * k : nums[nums.length - 1] + step * k);
        } else if (isDate) {
          gen = (k) => (backwards ? nums[0] - k : nums[0] + k);
        }
      } else if (raws.every((v) => typeof v === 'string' && !v.startsWith('=') && /\d+$/.test(v))) {
        const parts = (raws as string[]).map((v) => /^(.*?)(\d+)$/.exec(v)!);
        if (parts.every((p) => p[1] === parts[0][1])) {
          const nums = parts.map((p) => parseInt(p[2], 10));
          const step = nums.length >= 2 ? (nums[nums.length - 1] - nums[0]) / (nums.length - 1) : 1;
          if (Number.isInteger(step)) {
            const prefix = parts[0][1];
            gen = (k) => `${prefix}${Math.max(0, backwards ? nums[0] - step * k : nums[nums.length - 1] + step * k)}`;
          }
        }
      }
      if (!gen) continue;
      for (let k = 1; k <= extLen; k++) {
        const idx = backwards ? extLen - k : k - 1;
        if (vertical) data[idx][l] = gen(k);
        else data[l][idx] = gen(k);
      }
    }
  }

  fillDown() {
    const r = this.clampToUsed(this.selection.range, true);
    if (r.r1 === r.r2) {
      if (r.r1 === 0) return;
      this.fill({ ...r, r1: r.r1 - 1, r2: r.r1 - 1 }, { ...r, r1: r.r1 - 1 }, false);
      this.selectRange(r);
      return;
    }
    this.fill({ ...r, r2: r.r1 }, r, false);
  }

  fillRight() {
    const r = this.clampToUsed(this.selection.range, true);
    if (r.c1 === r.c2) {
      if (r.c1 === 0) return;
      this.fill({ ...r, c1: r.c1 - 1, c2: r.c1 - 1 }, { ...r, c1: r.c1 - 1 }, false);
      this.selectRange(r);
      return;
    }
    this.fill({ ...r, c2: r.c1 }, r, false);
  }

  // ---------- Ocultar y mostrar ----------

  setHidden(axis: Axis, a: number, b: number, hide: boolean) {
    const meta = this.meta;
    const set = new Set(axis === 'row' ? meta.hiddenRows : meta.hiddenCols);
    if (hide) {
      if (b - a > 100_000) throw new WorkbookError('Seleccioná menos filas o columnas para ocultar.');
      for (let i = a; i <= b; i++) set.add(i);
    } else {
      for (const i of [...set]) if (i >= a && i <= b) set.delete(i);
    }
    let filter = meta.filter;
    if (!hide && axis === 'row' && filter && [...filter.hidden].some((r) => r >= a && r <= b)) {
      filter = { ...filter, hidden: new Set([...filter.hidden].filter((r) => r < a || r > b)) };
    }
    const label = `${hide ? 'Ocultar' : 'Mostrar'} ${axis === 'row' ? 'filas' : 'columnas'}`;
    this.transact(label, () => this.updateMeta(this.active, axis === 'row' ? { hiddenRows: set, filter } : { hiddenCols: set }));
  }

  // ---------- Ordenar y quitar duplicados ----------

  /** Rango de datos para ordenar/filtrar: la selección (si es de varias celdas) o la región actual. */
  dataRange(): Range {
    const sel = this.selection;
    const r = sel.range;
    const f = this.meta.filter;
    if (f && rangeContains(f.range, sel.active.row, sel.active.col) && r.r1 === r.r2 && r.c1 === r.c2) return f.range;
    if ((r.r1 !== r.r2 || r.c1 !== r.c2) && !(isFullColumns(r) && isFullRows(r))) return this.clampToUsed(r);
    return currentRegion(this, sel.active.row, sel.active.col);
  }

  detectHeader(range: Range): boolean {
    const f = this.meta.filter;
    if (f && f.range.r1 === range.r1 && f.range.c1 <= range.c1 && f.range.c2 >= range.c2) return true;
    return detectHeader(this, range);
  }

  /** Reescribe las filas de `area`: la fila destino i toma la fila origen src[i] (null = vacía). */
  private permuteRows(area: Range, src: Array<number | null>, label: string) {
    const w = rangeCols(area);
    const h = rangeRows(area);
    const serialized = this.hf.getRangeSerialized(this.hfRange(area));
    const formulaRow = serialized.map((row) => row.some((v) => typeof v === 'string' && v.startsWith('=')));
    const out: RawCellContent[][] = [];
    for (let i = 0; i < h; i++) {
      const s = src[i];
      const t = area.r1 + i;
      if (s === null || s === undefined) out.push(Array<RawCellContent>(w).fill(null));
      else if (s === t || !formulaRow[s - area.r1]) out.push(serialized[s - area.r1]);
      else {
        const from = this.hfRange({ r1: s, r2: s, c1: area.c1, c2: area.c2 });
        const to = this.hfRange({ r1: t, r2: t, c1: area.c1, c2: area.c2 });
        out.push(this.hf.getFillRangeData(from, to)[0]);
      }
    }
    const orig = this.meta.styles;
    const styles = new Map(orig);
    for (let i = 0; i < h; i++) {
      const s = src[i];
      const t = area.r1 + i;
      for (let c = area.c1; c <= area.c2; c++) {
        const st = s === null || s === undefined ? undefined : orig.get(cellKey(s, c));
        if (st) styles.set(cellKey(t, c), st);
        else styles.delete(cellKey(t, c));
      }
    }
    this.transact(label, () => {
      this.hfCall(() => this.hf.setCellContents(this.addr(area.r1, area.c1), out));
      this.updateMeta(this.active, { styles });
    });
  }

  /** Ordena las filas del rango según una o más columnas (estable, vacías al final). */
  sort(range: Range, keys: Array<{ col: number; desc: boolean }>, hasHeader: boolean) {
    const r = this.clampToUsed(range);
    const area = { ...r, r1: hasHeader ? r.r1 + 1 : r.r1 };
    if (area.r1 > area.r2 || keys.length === 0) return;
    if (this.meta.merges.some((m) => rangesIntersect(m, area))) {
      throw new WorkbookError('No se puede ordenar un rango que contiene celdas combinadas.');
    }
    const n = rangeRows(area);
    const vals = keys.map((k) => Array.from({ length: n }, (_, i) => this.getValue(area.r1 + i, k.col)));
    const order = Array.from({ length: n }, (_, i) => i).sort((a, b) => {
      for (let k = 0; k < keys.length; k++) {
        const c = compareValues(vals[k][a], vals[k][b], keys[k].desc);
        if (c) return c;
      }
      return a - b;
    });
    if (order.every((v, i) => v === i)) return;
    this.transact('Ordenar', () => {
      this.permuteRows(area, order.map((i) => area.r1 + i), 'Ordenar');
      const f = this.meta.filter;
      if (f && rangesIntersect(f.range, area)) this.reapplyFilter();
    });
  }

  /** Quita filas repetidas según las columnas indicadas; devuelve cuántas se quitaron. */
  removeDuplicates(range: Range, cols: number[], hasHeader: boolean): number {
    const r = this.clampToUsed(range);
    const area = { ...r, r1: hasHeader ? r.r1 + 1 : r.r1 };
    if (area.r1 > area.r2 || cols.length === 0) return 0;
    if (this.meta.merges.some((m) => rangesIntersect(m, area))) {
      throw new WorkbookError('No se pueden quitar duplicados de un rango con celdas combinadas.');
    }
    const seen = new Set<string>();
    const keep: number[] = [];
    for (let row = area.r1; row <= area.r2; row++) {
      const key = JSON.stringify(
        cols.map((c) => {
          const v = this.getValue(row, c);
          return typeof v === 'string' ? v.toLowerCase() : v instanceof DetailedCellError ? v.value : v;
        }),
      );
      if (seen.has(key)) continue;
      seen.add(key);
      keep.push(row);
    }
    const removed = rangeRows(area) - keep.length;
    if (removed > 0) {
      const src: Array<number | null> = Array.from({ length: rangeRows(area) }, (_, i) => keep[i] ?? null);
      this.permuteRows(area, src, 'Quitar duplicados');
    }
    return removed;
  }

  // ---------- Filtros ----------

  toggleFilter() {
    if (this.meta.filter) {
      this.transact('Quitar filtro', () => this.updateMeta(this.active, { filter: null }));
      return;
    }
    const range = this.dataRange();
    if (rangeRows(range) * rangeCols(range) === 1 && this.isEmpty(range.r1, range.c1)) {
      throw new WorkbookError('Seleccioná una celda dentro de los datos que querés filtrar.');
    }
    this.transact('Filtro', () => this.updateMeta(this.active, { filter: { range, criteria: {}, hidden: new Set() } }));
  }

  /** Extiende el rango del filtro hacia abajo si se agregaron datos debajo. */
  private extendedFilterRange(range: Range): Range {
    const used = this.usedSize();
    let r2 = range.r2;
    const rowFilled = (row: number) => {
      for (let c = range.c1; c <= range.c2; c++) if (!this.isEmpty(row, c)) return true;
      return false;
    };
    while (r2 + 1 < used.rows && rowFilled(r2 + 1)) r2++;
    return { ...range, r2 };
  }

  private computeFilterHidden(range: Range, criteria: Readonly<Record<number, FilterCriterion>>, skipCol?: number): Set<number> {
    const hidden = new Set<number>();
    const entries = Object.entries(criteria)
      .map(([k, v]) => [Number(k), v] as const)
      .filter(([c]) => c !== skipCol && c >= range.c1 && c <= range.c2);
    if (!entries.length) return hidden;
    for (let row = range.r1 + 1; row <= range.r2; row++) {
      for (const [c, crit] of entries) {
        if (!matchesCriterion(this, crit, row, c)) {
          hidden.add(row);
          break;
        }
      }
    }
    return hidden;
  }

  setFilterCriterion(col: number, crit: FilterCriterion | null) {
    const f = this.meta.filter;
    if (!f) return;
    const range = this.extendedFilterRange(f.range);
    const criteria = { ...f.criteria };
    if (crit && (crit.values || crit.condition)) criteria[col] = crit;
    else delete criteria[col];
    const hidden = this.computeFilterHidden(range, criteria);
    this.transact('Filtrar', () => this.updateMeta(this.active, { filter: { range, criteria, hidden } }));
  }

  reapplyFilter() {
    const f = this.meta.filter;
    if (!f) return;
    const range = this.extendedFilterRange(f.range);
    const hidden = this.computeFilterHidden(range, f.criteria);
    this.transact('Volver a aplicar filtro', () => this.updateMeta(this.active, { filter: { range, criteria: f.criteria, hidden } }));
  }

  clearFilterCriteria() {
    const f = this.meta.filter;
    if (!f) return;
    this.transact('Borrar filtros', () => this.updateMeta(this.active, { filter: { ...f, criteria: {}, hidden: new Set() } }));
  }

  /** Valores distintos (texto visible) de una columna del filtro, considerando los demás filtros. */
  filterValues(col: number): { values: string[]; hasBlank: boolean } {
    const f = this.meta.filter;
    if (!f) return { values: [], hasBlank: false };
    const range = this.extendedFilterRange(f.range);
    const others = this.computeFilterHidden(range, f.criteria, col);
    const map = new Map<string, CellValue>();
    let hasBlank = false;
    for (let row = range.r1 + 1; row <= range.r2; row++) {
      if (others.has(row) || this.meta.hiddenRows.has(row)) continue;
      const v = this.getValue(row, col);
      if (v === null || v === '') {
        hasBlank = true;
        continue;
      }
      const t = this.getDisplay(row, col).text;
      if (!map.has(t)) map.set(t, v);
      if (map.size >= 10_000) break;
    }
    const values = [...map.entries()].sort((a, b) => compareValues(a[1], b[1], false) || a[0].localeCompare(b[0])).map(([t]) => t);
    return { values, hasBlank };
  }

  // ---------- Validación de datos ----------

  validationAt(row: number, col: number): ValidationRule | undefined {
    return validationAt(this, row, col);
  }

  /** Agrega una regla; reemplaza las que queden completamente dentro de su rango. */
  setValidation(rule: ValidationRule) {
    const rest = this.meta.validations.filter(
      (v) => !(v.range.r1 >= rule.range.r1 && v.range.r2 <= rule.range.r2 && v.range.c1 >= rule.range.c1 && v.range.c2 <= rule.range.c2),
    );
    this.transact('Validación de datos', () => this.updateMeta(this.active, { validations: [...rest, rule] }));
  }

  clearValidations(range: Range) {
    const rest = this.meta.validations.filter((v) => !rangesIntersect(v.range, range));
    if (rest.length === this.meta.validations.length) return;
    this.transact('Borrar validación', () => this.updateMeta(this.active, { validations: rest }));
  }

  // ---------- Autosuma y estadísticas ----------

  /** Devuelve la fórmula de autosuma para la celda activa, o null si se insertaron sumas en la selección. */
  autoSum(): string | null {
    const sel = this.selection;
    const r = sel.range;
    if (r.r1 !== r.r2 && !isFullColumns(r) && !isFullRows(r)) {
      const target = r.r2 + 1;
      if (target >= MAX_ROWS) return null;
      this.transact('Autosuma', () => {
        for (let c = r.c1; c <= r.c2; c++) {
          this.hfCall(() => this.hf.setCellContents(this.addr(target, c), [[`=SUM(${cellName(r.r1, c)}:${cellName(r.r2, c)})`]]));
        }
      });
      return null;
    }
    const { row, col } = sel.active;
    const isNum = (rr: number, cc: number) => typeof this.getValue(rr, cc) === 'number';
    let r1 = row - 1;
    while (r1 >= 0 && isNum(r1, col)) r1--;
    if (r1 < row - 1) return `=SUM(${cellName(r1 + 1, col)}:${cellName(row - 1, col)})`;
    let c1 = col - 1;
    while (c1 >= 0 && isNum(row, c1)) c1--;
    if (c1 < col - 1) return `=SUM(${cellName(row, c1 + 1)}:${cellName(row, col - 1)})`;
    return '=SUM()';
  }

  stats(range = this.selection.range, limit = 500_000): RangeStats | null {
    const used = this.usedSize();
    const r2 = Math.min(range.r2, used.rows - 1);
    const c2 = Math.min(range.c2, used.cols - 1);
    if (r2 < range.r1 || c2 < range.c1) return { count: 0, numbers: 0, sum: 0, min: 0, max: 0 };
    if ((r2 - range.r1 + 1) * (c2 - range.c1 + 1) > limit) return null;
    const s: RangeStats = { count: 0, numbers: 0, sum: 0, min: Infinity, max: -Infinity };
    const meta = this.meta;
    for (let r = range.r1; r <= r2; r++) {
      if (isRowHidden(meta, r)) continue;
      for (let c = range.c1; c <= c2; c++) {
        if (meta.hiddenCols.has(c)) continue;
        const v = this.getValue(r, c);
        if (v === null) continue;
        s.count++;
        if (typeof v === 'number') {
          s.numbers++;
          s.sum += v;
          s.min = Math.min(s.min, v);
          s.max = Math.max(s.max, v);
        }
      }
    }
    return s;
  }

  /** Busca la primera celda (en orden de filas) cuyo texto visible contiene `query`, después de `from`. */
  find(query: string, from: CellPos): CellPos | null {
    const q = query.toLowerCase();
    if (!q) return null;
    const used = this.usedSize();
    const total = used.rows * used.cols;
    let idx = from.row * used.cols + from.col;
    for (let i = 0; i < total; i++) {
      idx = (idx + 1) % total;
      const r = Math.floor(idx / used.cols);
      const c = idx % used.cols;
      if (this.isEmpty(r, c)) continue;
      if (this.getDisplay(r, c).text.toLowerCase().includes(q) || this.getEditText(r, c).toLowerCase().includes(q)) {
        return { row: r, col: c };
      }
    }
    return null;
  }

  isInRange(range: Range, row: number, col: number) {
    return rangeContains(range, row, col);
  }
}
