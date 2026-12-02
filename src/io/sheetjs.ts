import * as XLSX from 'xlsx';
import { DetailedCellError, type RawCellContent } from 'hyperformula';
import { formulaFromXlsx, formulaToXlsx } from '../engine/formula';
import { styleAt } from '../engine/sheetMeta';
import type { CellStyle, Range } from '../engine/types';
import type { SheetData, Workbook, WorkbookData } from '../engine/workbook';
import { protectText } from './text';

/** Lee .ods, .xls, .xlsb, .numbers y otros formatos que soporta SheetJS. */
export function importWithSheetJS(buffer: ArrayBuffer): WorkbookData {
  const book = XLSX.read(new Uint8Array(buffer), { type: 'array', cellFormula: true, cellNF: true, cellStyles: true, cellDates: false });
  const sheets: SheetData[] = book.SheetNames.map((name) => {
    const ws = book.Sheets[name];
    const cells: RawCellContent[][] = [];
    const styles: Array<[number, number, CellStyle]> = [];
    const ref = ws['!ref'];
    if (ref) {
      const range = XLSX.utils.decode_range(ref);
      for (let r = range.s.r; r <= range.e.r; r++) {
        for (let c = range.s.c; c <= range.e.c; c++) {
          const cell = ws[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined;
          if (!cell) continue;
          let content: RawCellContent = null;
          if (cell.f) content = formulaFromXlsx(cell.f);
          else if (cell.t === 'n') content = cell.v as number;
          else if (cell.t === 'b') content = cell.v as boolean;
          else if (cell.t === 's') content = protectText(String(cell.v ?? ''));
          else if (cell.t === 'e') content = `'${cell.w ?? '#N/A'}`;
          else if (cell.t === 'd' && cell.v instanceof Date) content = cell.v.getTime() / 86_400_000 + 25569;
          if (content !== null && content !== '') {
            while (cells.length <= r) cells.push([]);
            const line = cells[r];
            while (line.length < c) line.push(null);
            line[c] = content;
          }
          const z = typeof cell.z === 'string' ? cell.z : undefined;
          if (z && z !== 'General') styles.push([r, c, { numFmt: z }]);
        }
      }
    }
    const merges: Range[] = (ws['!merges'] ?? []).map((m) => ({ r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c }));
    const colWidths: Array<[number, number]> = [];
    (ws['!cols'] ?? []).forEach((col, i) => {
      if (!col) return;
      const px = col.wpx ?? (col.wch ? Math.round(col.wch * 7 + 5) : undefined);
      if (px) colWidths.push([i, Math.round(px)]);
    });
    const rowHeights: Array<[number, number]> = [];
    (ws['!rows'] ?? []).forEach((row, i) => {
      if (!row) return;
      const px = row.hpx ?? (row.hpt ? (row.hpt * 4) / 3 : undefined);
      if (px && Math.abs(px - 20) > 1) rowHeights.push([i, Math.round(px)]);
    });
    return { name, cells, styles, colWidths, rowHeights, merges };
  });
  const names: WorkbookData['names'] = [];
  for (const n of book.Workbook?.Names ?? []) {
    if (n.Sheet !== undefined || !n.Ref || n.Name.startsWith('_xlnm')) continue;
    names.push({ name: n.Name, expression: `=${n.Ref}` });
  }
  return { sheets, names };
}

/** Exporta a .ods: datos, fórmulas, formatos de número, combinaciones y tamaños. */
export function exportOds(wb: Workbook): ArrayBuffer {
  const book = XLSX.utils.book_new();
  wb.sheets.forEach((meta, index) => {
    const ws: XLSX.WorkSheet = {};
    const { rows, cols } = wb.usedSize(index);
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        const addr = { sheet: meta.hfId, row: r, col: c };
        const raw = wb.hf.getCellSerialized(addr);
        if (raw === null || raw === undefined) continue;
        const value = wb.hf.getCellValue(addr);
        const cell: XLSX.CellObject = { t: 'z' };
        if (value instanceof DetailedCellError) {
          cell.t = 'e';
          cell.v = 0;
          cell.w = value.value;
        } else if (typeof value === 'number') {
          cell.t = 'n';
          cell.v = value;
        } else if (typeof value === 'boolean') {
          cell.t = 'b';
          cell.v = value;
        } else if (value !== null) {
          cell.t = 's';
          cell.v = String(value);
        }
        if (typeof raw === 'string' && raw.startsWith('=')) cell.f = formulaToXlsx(raw);
        const fmt = styleAt(meta, r, c).numFmt;
        if (fmt) cell.z = fmt;
        ws[XLSX.utils.encode_cell({ r, c })] = cell;
      }
    }
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, rows - 1), c: Math.max(0, cols - 1) } });
    if (meta.merges.length) {
      ws['!merges'] = meta.merges.map((m) => ({ s: { r: m.r1, c: m.c1 }, e: { r: m.r2, c: m.c2 } }));
      for (const m of meta.merges) {
        const a = XLSX.utils.encode_cell({ r: m.r1, c: m.c1 });
        if (!ws[a]) ws[a] = { t: 's', v: '' };
      }
    }
    if (meta.colWidths.size) {
      const colsInfo: XLSX.ColInfo[] = [];
      for (const [c, px] of meta.colWidths) colsInfo[c] = { wpx: px };
      ws['!cols'] = colsInfo;
    }
    if (meta.rowHeights.size) {
      const rowsInfo: XLSX.RowInfo[] = [];
      for (const [r, px] of meta.rowHeights) rowsInfo[r] = { hpx: px };
      ws['!rows'] = rowsInfo;
    }
    XLSX.utils.book_append_sheet(book, ws, meta.name);
  });
  const names = wb.listNames().map((n) => ({ Name: n.name, Ref: n.expression.replace(/^=/, '') }));
  if (names.length) book.Workbook = { ...(book.Workbook ?? {}), Names: names };
  return XLSX.write(book, { bookType: 'ods', type: 'array' }) as ArrayBuffer;
}

// ---------- CSV ----------

export function decodeText(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes).replace(/^\uFEFF/, '');
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

export function detectDelimiter(text: string): string {
  const sample = text.split(/\r?\n/).slice(0, 20).join('\n');
  const candidates = [',', ';', '\t', '|'];
  let best = ',';
  let bestScore = -1;
  for (const d of candidates) {
    const counts = sample
      .split('\n')
      .filter((l) => l.length)
      .map((l) => l.split(d).length - 1);
    if (!counts.length) continue;
    const min = Math.min(...counts);
    const score = min > 0 ? min * 10 + counts.length : 0;
    if (score > bestScore) {
      best = d;
      bestScore = score;
    }
  }
  return best;
}

export function parseCsv(text: string, delimiter: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          cell += '"';
          i++;
        } else quoted = false;
      } else cell += ch;
      continue;
    }
    if (ch === '"' && cell === '') quoted = true;
    else if (ch === delimiter) {
      row.push(cell);
      cell = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cell);
      rows.push(row);
      row = [];
      cell = '';
    } else cell += ch;
  }
  if (cell !== '' || row.length) {
    row.push(cell);
    rows.push(row);
  }
  return rows;
}

const COMMA_DECIMAL = /^-?(\d{1,3}(\.\d{3})+|\d+),\d+$|^-?\d{1,3}(\.\d{3})+$/;

export function importCsv(buffer: ArrayBuffer, name = 'Hoja1'): WorkbookData {
  const text = decodeText(buffer);
  const delimiter = detectDelimiter(text);
  const rows = parseCsv(text, delimiter);
  const commaDecimal = delimiter === ';';
  const cells: RawCellContent[][] = rows.map((r) =>
    r.map((v) => {
      if (v === '') return null;
      if (v.startsWith('=')) return `'${v}`;
      if (commaDecimal && COMMA_DECIMAL.test(v.trim())) return Number(v.trim().replace(/\./g, '').replace(',', '.'));
      return v;
    }),
  );
  return { sheets: [{ name: name.replace(/\.[^.]+$/, '').slice(0, 31) || 'Hoja1', cells }] };
}

/** CSV de la hoja activa, en UTF-8 con BOM para que Excel reconozca los acentos. */
export function exportCsv(wb: Workbook, delimiter = ','): ArrayBuffer {
  const { height: rows, width: cols } = wb.hf.getSheetDimensions(wb.meta.hfId);
  const lines: string[] = [];
  for (let r = 0; r < rows; r++) {
    const line: string[] = [];
    for (let c = 0; c < cols; c++) {
      const v = wb.getValue(r, c);
      const fmt = wb.styleAt(r, c).numFmt;
      let t: string;
      if (typeof v === 'number' && (!fmt || fmt === 'General')) t = String(v);
      else t = wb.getDisplay(r, c).text;
      if (t.includes(delimiter) || /["\r\n]/.test(t)) t = `"${t.replace(/"/g, '""')}"`;
      line.push(t);
    }
    lines.push(line.join(delimiter));
  }
  const body = '\uFEFF' + lines.join('\r\n') + '\r\n';
  return new TextEncoder().encode(body).buffer as ArrayBuffer;
}
