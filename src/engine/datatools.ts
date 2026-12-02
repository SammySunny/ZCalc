import { DetailedCellError, type CellValue } from 'hyperformula';
import type { FilterCriterion, FilterOp, Range } from './types';
import type { Workbook } from './workbook';
import { isDateFormat } from './format';

export const FILTER_OPS: Record<FilterOp, string> = {
  equal: 'Es igual a',
  notEqual: 'No es igual a',
  greaterThan: 'Mayor que',
  greaterThanOrEqual: 'Mayor o igual que',
  lessThan: 'Menor que',
  lessThanOrEqual: 'Menor o igual que',
  between: 'Entre',
  contains: 'Contiene',
  notContains: 'No contiene',
  beginsWith: 'Comienza con',
  endsWith: 'Termina con',
};

const collator = new Intl.Collator('es', { sensitivity: 'base' });

/** Rango de orden de Excel: números < texto < lógicos < errores; las vacías siempre al final. */
function typeRank(v: CellValue): number {
  if (v === null || v === '') return 4;
  if (typeof v === 'number') return 0;
  if (typeof v === 'string') return 1;
  if (typeof v === 'boolean') return 2;
  return 3;
}

export function compareValues(a: CellValue, b: CellValue, desc: boolean): number {
  const ra = typeRank(a);
  const rb = typeRank(b);
  if (ra === 4 || rb === 4) return ra === rb ? 0 : ra === 4 ? 1 : -1;
  let c: number;
  if (ra !== rb) c = ra - rb;
  else if (ra === 0) c = (a as number) - (b as number);
  else if (ra === 1) c = collator.compare(a as string, b as string);
  else if (ra === 2) c = Number(a) - Number(b);
  else c = collator.compare(String((a as DetailedCellError).value), String((b as DetailedCellError).value));
  return desc ? -c : c;
}

/** Región actual (como Ctrl+* en Excel): el bloque de datos contiguo alrededor de la celda. */
export function currentRegion(wb: Workbook, row: number, col: number): Range {
  const used = wb.usedSize();
  const r: Range = { r1: row, c1: col, r2: row, c2: col };
  if (used.rows === 0) return r;
  const filledRow = (rr: number, c1: number, c2: number) => {
    if (rr < 0 || rr >= used.rows) return false;
    for (let c = Math.max(0, c1); c <= Math.min(c2, used.cols - 1); c++) if (!wb.isEmpty(rr, c)) return true;
    return false;
  };
  const filledCol = (cc: number, r1: number, r2: number) => {
    if (cc < 0 || cc >= used.cols) return false;
    for (let rr = Math.max(0, r1); rr <= Math.min(r2, used.rows - 1); rr++) if (!wb.isEmpty(rr, cc)) return true;
    return false;
  };
  let changed = true;
  while (changed) {
    changed = false;
    if (filledRow(r.r1 - 1, r.c1 - 1, r.c2 + 1)) {
      r.r1--;
      changed = true;
    }
    if (filledRow(r.r2 + 1, r.c1 - 1, r.c2 + 1)) {
      r.r2++;
      changed = true;
    }
    if (filledCol(r.c1 - 1, r.r1 - 1, r.r2 + 1)) {
      r.c1--;
      changed = true;
    }
    if (filledCol(r.c2 + 1, r.r1 - 1, r.r2 + 1)) {
      r.c2++;
      changed = true;
    }
  }
  return r;
}

/** ¿La primera fila parece de encabezados? Texto sobre datos de otro tipo, o con formato distinto. */
export function detectHeader(wb: Workbook, range: Range): boolean {
  if (range.r2 <= range.r1) return false;
  let anyText = false;
  let differs = false;
  for (let c = range.c1; c <= range.c2; c++) {
    const top = wb.getValue(range.r1, c);
    const next = wb.getValue(range.r1 + 1, c);
    if (top === null) continue;
    if (typeof top !== 'string') return false;
    anyText = true;
    if (next !== null && typeof next !== 'string') differs = true;
    const s1 = wb.styleAt(range.r1, c);
    const s2 = wb.styleAt(range.r1 + 1, c);
    if (!!s1.bold !== !!s2.bold || s1.fill !== s2.fill) differs = true;
  }
  return anyText && differs;
}

/** ¿La celda cumple el criterio de filtro? */
export function matchesCriterion(wb: Workbook, crit: FilterCriterion, row: number, col: number): boolean {
  const text = wb.getDisplay(row, col).text;
  if (crit.values && !crit.values.includes(text)) return false;
  const cond = crit.condition;
  if (!cond) return true;
  const v = wb.getValue(row, col);
  const lower = text.toLowerCase();
  const a = cond.value1.toLowerCase();
  switch (cond.op) {
    case 'contains':
      return lower.includes(a);
    case 'notContains':
      return !lower.includes(a);
    case 'beginsWith':
      return lower.startsWith(a);
    case 'endsWith':
      return lower.endsWith(a);
  }
  const numericOperand = (text: string | undefined): number => {
    if (!text?.trim()) return NaN;
    const n=Number(text);
    if (!Number.isNaN(n)) return n;
    if (typeof v==='number' && isDateFormat(wb.styleAt(row,col).numFmt)) {
      try {
        const result=wb.hf.calculateFormula(`=DATEVALUE("${text.replace(/"/g,'')}")`,wb.meta.hfId);
        if (typeof result==='number') return result;
      } catch { /* fecha no válida */ }
    }
    return NaN;
  };
  const num1 = numericOperand(cond.value1);
  const num2 = numericOperand(cond.value2);
  const numeric = typeof v === 'number' && !Number.isNaN(num1);
  const cmp = (x: number | string, y: number | string) =>
    typeof x === 'number' && typeof y === 'number' ? x - y : collator.compare(String(x), String(y));
  const left: number | string = numeric ? (v as number) : lower;
  const right: number | string = numeric ? num1 : a;
  switch (cond.op) {
    case 'equal':
      return numeric ? v === num1 : lower === a;
    case 'notEqual':
      return numeric ? v !== num1 : lower !== a;
    case 'greaterThan':
      return v !== null && cmp(left, right) > 0;
    case 'greaterThanOrEqual':
      return v !== null && cmp(left, right) >= 0;
    case 'lessThan':
      return v !== null && cmp(left, right) < 0;
    case 'lessThanOrEqual':
      return v !== null && cmp(left, right) <= 0;
    case 'between': {
      if (typeof v !== 'number' || Number.isNaN(num1) || Number.isNaN(num2)) return false;
      return v >= Math.min(num1, num2) && v <= Math.max(num1, num2);
    }
  }
  return true;
}
