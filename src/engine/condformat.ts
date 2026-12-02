import { DetailedCellError, type CellValue } from 'hyperformula';
import { rangeContains } from './address';
import type { CondRule, CondStyle } from './types';
import type { Workbook } from './workbook';

function mix(a: string, b: string, t: number): string {
  const pa = parseInt(a.slice(1), 16);
  const pb = parseInt(b.slice(1), 16);
  const ch = (shift: number) => Math.round(((pa >> shift) & 255) * (1 - t) + ((pb >> shift) & 255) * t);
  return `#${[16, 8, 0].map((s) => ch(s).toString(16).padStart(2, '0')).join('')}`;
}

export const COND_OPERATORS: Record<string, string> = {
  greaterThan: 'Mayor que',
  lessThan: 'Menor que',
  between: 'Entre',
  equal: 'Igual a',
  notEqual: 'Distinto de',
  greaterThanOrEqual: 'Mayor o igual que',
  lessThanOrEqual: 'Menor o igual que',
};

/** Evalúa reglas de formato condicional con caché por versión del documento. */
export class CondEvaluator {
  private version = -1;
  private scaleCache = new Map<string, { min: number; max: number }>();
  private operandCache = new Map<string, CellValue>();

  constructor(private readonly wb: Workbook) {}

  private sync() {
    if (this.version !== this.wb.docVersion) {
      this.version = this.wb.docVersion;
      this.scaleCache.clear();
      this.operandCache.clear();
    }
  }

  private operand(text: string | undefined, sheetIndex: number): CellValue {
    if (text === undefined) return null;
    const t = text.trim();
    if (t.startsWith('=')) {
      const key = `${sheetIndex}|${t}`;
      if (!this.operandCache.has(key)) {
        let v: CellValue = null;
        try {
          const r = this.wb.hf.calculateFormula(t, this.wb.sheets[sheetIndex].hfId);
          v = Array.isArray(r) ? (r[0]?.[0] ?? null) : r;
        } catch {
          v = null;
        }
        this.operandCache.set(key, v);
      }
      return this.operandCache.get(key) ?? null;
    }
    if (t !== '' && !Number.isNaN(Number(t))) return Number(t);
    return t.replace(/^"|"$/g, '');
  }

  private scale(rule: CondRule & { type: 'colorScale' }, sheetIndex: number) {
    const key = `${sheetIndex}|${rule.id}`;
    let s = this.scaleCache.get(key);
    if (!s) {
      const used = this.wb.usedSize(sheetIndex);
      let min = Infinity;
      let max = -Infinity;
      const r2 = Math.min(rule.range.r2, used.rows - 1);
      const c2 = Math.min(rule.range.c2, used.cols - 1);
      for (let r = rule.range.r1; r <= r2; r++) {
        for (let c = rule.range.c1; c <= c2; c++) {
          const v = this.wb.getValue(r, c, sheetIndex);
          if (typeof v === 'number') {
            min = Math.min(min, v);
            max = Math.max(max, v);
          }
        }
      }
      s = { min, max };
      this.scaleCache.set(key, s);
    }
    return s;
  }

  styleFor(sheetIndex: number, row: number, col: number, value: CellValue, displayText: string): CondStyle | null {
    const rules = this.wb.sheets[sheetIndex].condFormats;
    if (rules.length === 0) return null;
    this.sync();
    let out: CondStyle | null = null;
    const add = (s: CondStyle) => {
      out = { fill: out?.fill ?? s.fill, color: out?.color ?? s.color, bold: out?.bold ?? s.bold };
    };
    for (const rule of rules) {
      if (!rangeContains(rule.range, row, col)) continue;
      if (value === null || value instanceof DetailedCellError) continue;
      if (rule.type === 'colorScale') {
        if (typeof value !== 'number') continue;
        const { min, max } = this.scale(rule, sheetIndex);
        const t = max > min ? (value - min) / (max - min) : 0.5;
        add({ fill: mix(rule.minColor, rule.maxColor, Math.max(0, Math.min(1, t))) });
      } else if (rule.type === 'containsText') {
        if (rule.text && displayText.toLowerCase().includes(rule.text.toLowerCase())) add(rule.style);
      } else {
        const a = this.operand(rule.value1, sheetIndex);
        const b = this.operand(rule.value2, sheetIndex);
        if (matches(rule.operator, value, a, b)) add(rule.style);
      }
    }
    return out;
  }
}

function cmp(x: CellValue, y: CellValue): number | null {
  if (typeof x === 'number' && typeof y === 'number') return x - y;
  if (typeof x === 'string' && typeof y === 'string') return x.toLowerCase().localeCompare(y.toLowerCase());
  if (typeof x === 'boolean' && typeof y === 'boolean') return Number(x) - Number(y);
  return null;
}

function matches(op: string, v: CellValue, a: CellValue, b: CellValue): boolean {
  const c = cmp(v, a);
  switch (op) {
    case 'equal':
      return c === 0;
    case 'notEqual':
      return c !== 0;
    case 'greaterThan':
      return c !== null && c > 0;
    case 'lessThan':
      return c !== null && c < 0;
    case 'greaterThanOrEqual':
      return c !== null && c >= 0;
    case 'lessThanOrEqual':
      return c !== null && c <= 0;
    case 'between': {
      const d = cmp(v, b);
      if (c === null || d === null) return false;
      return (c >= 0 && d <= 0) || (c <= 0 && d >= 0);
    }
  }
  return false;
}
