import { parseRange } from './address';
import type { Range } from './types';

export interface FormulaRef {
  start: number;
  end: number;
  text: string;
  sheet?: string;
  range: Range;
}

const REF_RE =
  /(?:('(?:[^']|'')+'|[A-Za-z0-9_.\u00C0-\u024F]+)!)?(\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})/g;

/** Reemplaza el contenido de los literales de texto por espacios para no detectar referencias dentro. */
function maskStrings(formula: string): string {
  return formula.replace(/"(?:[^"]|"")*"/g, (m) => ' '.repeat(m.length));
}

export function findReferences(formula: string): FormulaRef[] {
  if (!formula.startsWith('=')) return [];
  const masked = maskStrings(formula);
  const refs: FormulaRef[] = [];
  REF_RE.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = REF_RE.exec(masked))) {
    const start = m.index;
    const end = start + m[0].length;
    const prev = masked[start - 1];
    const next = masked[end];
    if (prev && /[A-Za-z0-9_.$]/.test(prev)) continue;
    if (next && /[A-Za-z0-9_(]/.test(next)) continue;
    const range = parseRange(m[2]);
    if (!range) continue;
    const sheet = m[1] ? m[1].replace(/^'|'$/g, '').replace(/''/g, "'") : undefined;
    refs.push({ start, end, text: formula.slice(start, end), sheet, range });
  }
  return refs;
}

/** ¿El cursor está en un lugar donde hacer clic en una celda debe insertar una referencia? */
export function canInsertReference(text: string, caret: number): boolean {
  if (!text.startsWith('=')) return false;
  const before = maskStrings(text.slice(0, caret)).trimEnd();
  if (before.length === 0) return false;
  const last = before[before.length - 1];
  return '=(,;+-*/^&<>:%'.includes(last);
}

/** Si el cursor está terminando de escribir un nombre de función, devuelve el prefijo y su posición. */
export function functionPrefixAt(text: string, caret: number): { prefix: string; start: number } | null {
  if (!text.startsWith('=')) return null;
  const before = text.slice(0, caret);
  const quotes = (before.match(/"/g) ?? []).length;
  if (quotes % 2 === 1) return null;
  const m = /([A-Za-z][A-Za-z0-9._]*)$/.exec(before);
  if (!m) return null;
  const start = caret - m[1].length;
  const prev = before.slice(0, start).trimEnd();
  const lastChar = prev[prev.length - 1];
  if (lastChar && !'=(,;+-*/^&<>:%'.includes(lastChar)) return null;
  return { prefix: m[1].toUpperCase(), start };
}

/** Funciones que Excel guarda con el prefijo _xlfn. en los archivos .xlsx. */
const FUTURE_FUNCTIONS = [
  'XLOOKUP', 'XMATCH', 'CONCAT', 'TEXTJOIN', 'IFS', 'SWITCH', 'MAXIFS', 'MINIFS', 'IFNA', 'FILTER', 'SORT',
  'SORTBY', 'UNIQUE', 'SEQUENCE', 'RANDARRAY', 'LET', 'XOR', 'DAYS', 'ISOWEEKNUM', 'CEILING.MATH',
  'FLOOR.MATH', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'NORM.DIST', 'NORM.INV', 'NORM.S.DIST', 'NORM.S.INV',
  'MODE.SNGL', 'PERCENTILE.INC', 'PERCENTILE.EXC', 'QUARTILE.INC', 'QUARTILE.EXC', 'RANK.EQ', 'RANK.AVG',
  'COVARIANCE.P', 'COVARIANCE.S', 'BITAND', 'BITOR', 'BITXOR', 'BITLSHIFT', 'BITRSHIFT', 'CHISQ.DIST',
  'CHISQ.INV', 'T.DIST', 'T.INV', 'F.DIST', 'F.INV', 'EXPON.DIST', 'GAMMA.DIST', 'GAMMA.INV', 'LOGNORM.DIST',
  'LOGNORM.INV', 'WEIBULL.DIST', 'BINOM.DIST', 'POISSON.DIST', 'HYPGEOM.DIST', 'NEGBINOM.DIST', 'BETA.DIST',
  'BETA.INV', 'CONFIDENCE.NORM', 'CONFIDENCE.T', 'ARABIC', 'BASE', 'DECIMAL', 'SEC', 'SECH', 'CSC', 'CSCH',
  'COT', 'COTH', 'ACOT', 'ACOTH', 'UNICHAR', 'UNICODE', 'IMCOSH', 'IMSINH', 'ERF.PRECISE', 'ERFC.PRECISE',
  'GAMMALN.PRECISE', 'NETWORKDAYS.INTL', 'WORKDAY.INTL', 'FORECAST.LINEAR', 'STDEV', 'COMBINA', 'PERMUTATIONA',
  'PHI', 'GAUSS', 'SKEW.P', 'PDURATION', 'RRI', 'SHEET', 'SHEETS', 'FORMULATEXT', 'ISFORMULA', 'NUMBERVALUE',
  'DAYS360', 'HSTACK', 'VSTACK', 'TAKE', 'DROP', 'CHOOSECOLS', 'CHOOSEROWS', 'TEXTBEFORE', 'TEXTAFTER',
].filter((f) => f !== 'STDEV' && f !== 'DAYS360');

const FUTURE_RE = new RegExp(`(^|[^A-Za-z0-9_.])(${FUTURE_FUNCTIONS.map((f) => f.replace(/\./g, '\\.')).join('|')})\\(`, 'gi');

/** Convierte una fórmula leída de .xlsx (sin '=') al formato del motor. */
export function formulaFromXlsx(f: string): string {
  return '=' + f.replace(/_xlfn\._xlws\.|_xlfn\.|_xlws\./gi, '');
}

/** Convierte una fórmula del motor (con '=') al formato de .xlsx (sin '='). */
export function formulaToXlsx(f: string): string {
  const body = f.startsWith('=') ? f.slice(1) : f;
  const parts = body.split(/("(?:[^"]|"")*")/);
  return parts
    .map((part, i) => (i % 2 === 1 ? part : part.replace(FUTURE_RE, (_m, pre: string, fn: string) => `${pre}_xlfn.${fn.toUpperCase()}(`)))
    .join('');
}
