import { DetailedCellError, type CellValue } from 'hyperformula';
import { rangeContains } from './address';
import type { ValidationOperator, ValidationRule } from './types';
import type { Workbook } from './workbook';

export const VALIDATION_TYPES: Record<ValidationRule['type'], string> = {
  list: 'Lista',
  whole: 'Número entero',
  decimal: 'Decimal',
  date: 'Fecha',
  textLength: 'Longitud del texto',
};

export const VALIDATION_OPERATORS: Record<ValidationOperator, string> = {
  between: 'entre',
  notBetween: 'no está entre',
  equal: 'igual a',
  notEqual: 'distinto de',
  greaterThan: 'mayor que',
  lessThan: 'menor que',
  greaterThanOrEqual: 'mayor o igual que',
  lessThanOrEqual: 'menor o igual que',
};

export class ValidationError extends Error {
  constructor(
    readonly rule: ValidationRule,
    readonly dir: 'down' | 'up' | 'right' | 'left' | 'none',
    readonly fill: boolean,
  ) {
    super(rule.errorMessage || defaultErrorMessage(rule));
  }
}

export function defaultErrorMessage(rule: ValidationRule): string {
  if (rule.type === 'list') return 'El valor no coincide con ninguno de la lista.';
  const what = { whole: 'un número entero', decimal: 'un número', date: 'una fecha', textLength: 'un texto cuya longitud sea' }[rule.type];
  const op = rule.operator ? VALIDATION_OPERATORS[rule.operator] : '';
  const vals = rule.operator === 'between' || rule.operator === 'notBetween' ? `${rule.value1} y ${rule.value2}` : (rule.value1 ?? '');
  return `Debe ingresar ${what} ${op} ${vals}.`;
}

/** Regla que aplica a una celda (la última definida tiene prioridad). */
export function validationAt(wb: Workbook, row: number, col: number, sheetIndex = wb.active): ValidationRule | undefined {
  const rules = wb.sheets[sheetIndex].validations;
  for (let i = rules.length - 1; i >= 0; i--) if (rangeContains(rules[i].range, row, col)) return rules[i];
  return undefined;
}

function flatten(v: CellValue | CellValue[][]): CellValue[] {
  return Array.isArray(v) ? v.flat() : [v];
}

/** Opciones de una lista: literales separados por coma o punto y coma, o una referencia/fórmula. */
export function listOptions(wb: Workbook, rule: ValidationRule, sheetIndex = wb.active): string[] {
  const src = (rule.list ?? '').trim();
  if (!src) return [];
  if (src.startsWith('=')) {
    try {
      const v = wb.hf.calculateFormula(src, wb.sheets[sheetIndex].hfId);
      const out: string[] = [];
      for (const x of flatten(v)) {
        if (x === null || x === '' || x instanceof DetailedCellError) continue;
        const s = typeof x === 'boolean' ? (x ? 'TRUE' : 'FALSE') : String(x);
        if (!out.includes(s)) out.push(s);
      }
      return out;
    } catch {
      return [];
    }
  }
  return src
    .replace(/^"|"$/g, '')
    .split(/[,;]/)
    .map((s) => s.trim())
    .filter(Boolean);
}

/** Valor numérico de un operando: número, fecha dd/mm/aaaa o fórmula. */
function operand(wb: Workbook, text: string | undefined, type: ValidationRule['type'], sheetIndex: number): number | null {
  if (text === undefined || text.trim() === '') return null;
  const t = text.trim();
  if (!t.startsWith('=') && !Number.isNaN(Number(t))) return Number(t);
  try {
    const hfId = wb.sheets[sheetIndex].hfId;
    const formula = t.startsWith('=') ? t : type === 'date' ? `=DATEVALUE("${t.replace(/"/g, '')}")` : `=VALUE("${t.replace(/"/g, '')}")`;
    const v = wb.hf.calculateFormula(formula, hfId);
    const x = Array.isArray(v) ? v[0]?.[0] : v;
    return typeof x === 'number' ? x : null;
  } catch {
    return null;
  }
}

function compare(op: ValidationOperator, x: number, a: number | null, b: number | null): boolean {
  if (a === null) return false;
  switch (op) {
    case 'between':
      return b !== null && x >= Math.min(a, b) && x <= Math.max(a, b);
    case 'notBetween':
      return b !== null && (x < Math.min(a, b) || x > Math.max(a, b));
    case 'equal':
      return x === a;
    case 'notEqual':
      return x !== a;
    case 'greaterThan':
      return x > a;
    case 'lessThan':
      return x < a;
    case 'greaterThanOrEqual':
      return x >= a;
    case 'lessThanOrEqual':
      return x <= a;
  }
}

/** ¿El valor actual de la celda cumple la regla? */
export function isValid(wb: Workbook, rule: ValidationRule, row: number, col: number, sheetIndex = wb.active): boolean {
  const v = wb.getValue(row, col, sheetIndex);
  if (v === null || v === '') return rule.allowBlank;
  if (v instanceof DetailedCellError) return false;
  if (rule.type === 'list') {
    const opts = listOptions(wb, rule, sheetIndex);
    const shown = wb.getDisplay(row, col, sheetIndex).text.toLowerCase();
    const raw = typeof v === 'boolean' ? (v ? 'true' : 'false') : String(v).toLowerCase();
    return opts.some((o) => {
      const lo = o.toLowerCase();
      if (lo === raw || lo === shown) return true;
      return typeof v === 'number' && o.trim() !== '' && Number(o) === v;
    });
  }
  const op = rule.operator ?? 'between';
  const a = operand(wb, rule.value1, rule.type, sheetIndex);
  const b = operand(wb, rule.value2, rule.type, sheetIndex);
  if (rule.type === 'textLength') {
    const len = (typeof v === 'string' ? v : wb.getDisplay(row, col, sheetIndex).text).length;
    return compare(op, len, a, b);
  }
  if (typeof v !== 'number') return false;
  if (rule.type === 'whole' && !Number.isInteger(v)) return false;
  return compare(op, v, a, b);
}
