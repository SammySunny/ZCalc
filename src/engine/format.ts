import { SSF } from 'xlsx';
import { DetailedCellError, type CellValue } from 'hyperformula';

export type ValueKind = 'empty' | 'number' | 'text' | 'bool' | 'error';

export interface Display {
  text: string;
  kind: ValueKind;
}

export const DEFAULT_FORMATS: Record<string, string> = {
  NUMBER_DATE: 'dd/mm/yyyy',
  NUMBER_TIME: 'hh:mm:ss',
  NUMBER_DATETIME: 'dd/mm/yyyy hh:mm',
  NUMBER_CURRENCY: '"$"#,##0.00',
  NUMBER_PERCENT: '0%',
};

export interface NumberFormatOption {
  label: string;
  code: string;
  example?: string;
}

export const NUMBER_FORMATS: NumberFormatOption[] = [
  { label: 'General', code: 'General' },
  { label: 'Número', code: '#,##0.00', example: '1,234.56' },
  { label: 'Entero', code: '0', example: '1235' },
  { label: 'Moneda', code: '"$"#,##0.00', example: '$1,234.56' },
  { label: 'Contabilidad', code: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)', example: '$ 1,234.56' },
  { label: 'Porcentaje', code: '0.00%', example: '12.34%' },
  { label: 'Científico', code: '0.00E+00', example: '1.23E+03' },
  { label: 'Fecha', code: 'dd/mm/yyyy', example: '31/12/2026' },
  { label: 'Fecha larga', code: 'dddd, d "de" mmmm "de" yyyy', example: 'jueves, 31 de diciembre de 2026' },
  { label: 'Hora', code: 'hh:mm:ss', example: '13:45:00' },
  { label: 'Fecha y hora', code: 'dd/mm/yyyy hh:mm', example: '31/12/2026 13:45' },
  { label: 'Fracción', code: '# ?/?', example: '1 1/4' },
  { label: 'Texto', code: '@' },
];

const DAY_NAMES = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
const MONTH_NAMES = [
  'enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
  'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre',
];

/** SSF genera nombres de días y meses en inglés; se traducen al castellano. */
function translateDateNames(text: string, fmt: string): string {
  if (!/d{3,}|m{3,}/i.test(fmt)) return text;
  const en = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  const enShort = en.map((d) => d.slice(0, 3));
  const months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const monthsShort = months.map((m) => m.slice(0, 3));
  let out = text;
  en.forEach((d, i) => (out = out.replace(new RegExp(`\\b${d}\\b`, 'g'), DAY_NAMES[i])));
  months.forEach((m, i) => (out = out.replace(new RegExp(`\\b${m}\\b`, 'g'), MONTH_NAMES[i])));
  enShort.forEach((d, i) => (out = out.replace(new RegExp(`\\b${d}\\b`, 'g'), DAY_NAMES[i].slice(0, 3))));
  monthsShort.forEach((m, i) => (out = out.replace(new RegExp(`\\b${m}\\b`, 'g'), MONTH_NAMES[i].slice(0, 3))));
  return out;
}

function safeFormat(fmt: string, value: number): string {
  try {
    return translateDateNames(SSF.format(fmt, value), fmt);
  } catch {
    return SSF.format('General', value);
  }
}

export function formatNumber(value: number, numFmt: string | undefined, detailedType?: string): string {
  let fmt = numFmt;
  if (!fmt || fmt === 'General') {
    fmt = detailedType ? DEFAULT_FORMATS[detailedType] : undefined;
    if (detailedType === 'NUMBER_PERCENT') return `${SSF.format('General', value * 100)}%`;
  }
  if (!fmt || fmt === 'General') return SSF.format('General', value);
  if (fmt === '@') return String(value);
  return safeFormat(fmt, value);
}

export function displayValue(value: CellValue, numFmt?: string, detailedType?: string): Display {
  if (value === null || value === undefined) return { text: '', kind: 'empty' };
  if (value instanceof DetailedCellError) return { text: value.value, kind: 'error' };
  if (typeof value === 'number') return { text: formatNumber(value, numFmt, detailedType), kind: 'number' };
  if (typeof value === 'boolean') return { text: value ? 'TRUE' : 'FALSE', kind: 'bool' };
  if (numFmt && numFmt !== 'General' && numFmt !== '@' && numFmt.includes('@')) {
    try {
      return { text: SSF.format(numFmt, value), kind: 'text' };
    } catch {
      /* formato inválido: se muestra el texto tal cual */
    }
  }
  return { text: String(value), kind: 'text' };
}

/** Cantidad de decimales visibles de un código de formato, para los botones +/- decimales. */
export function changeDecimals(fmt: string | undefined, delta: number, sample: number): string {
  let base = !fmt || fmt === 'General' ? null : fmt;
  if (!base) {
    const s = String(sample);
    const dec = s.includes('.') ? s.split('.')[1].length : 0;
    base = dec > 0 ? `0.${'0'.repeat(dec)}` : '0';
  }
  const sections = base.split(';').map((sec) => {
    const m = /0(\.0+)?/.exec(sec);
    if (!m) return sec;
    const current = m[1] ? m[1].length - 1 : 0;
    const next = Math.max(0, Math.min(15, current + delta));
    const repl = next > 0 ? `0.${'0'.repeat(next)}` : '0';
    return sec.slice(0, m.index) + repl + sec.slice(m.index + m[0].length);
  });
  return sections.join(';');
}

export function isDateFormat(fmt: string | undefined): boolean {
  if (!fmt) return false;
  const stripped = fmt.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '');
  return /[dy]/i.test(stripped) || /h|s/i.test(stripped);
}
