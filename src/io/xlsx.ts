import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { readFilterCriteria, worksheetPaths, writeFilterCriteria } from './filterXml';
import { readValidations, stripValidations, writeValidations } from './validationXml';
import {exportAnalysis,importAnalysis} from './analysisXml';
import { DetailedCellError, type RawCellContent } from 'hyperformula';
import { cellName, parseRange, rangeName } from '../engine/address';
import { formatNumber, isDateFormat } from '../engine/format';
import { formulaFromXlsx, formulaToXlsx } from '../engine/formula';
import { newRuleId } from '../engine/ids';
import { hiddenRowsOf, styleAt } from '../engine/sheetMeta';
import {
  DEFAULT_FONT,
  DEFAULT_FONT_SIZE,
  DEFAULT_PRINT,
  type BorderLine,
  type CellBorders,
  type CellStyle,
  type CondOperator,
  type CondRule,
  type Range,
} from '../engine/types';
import type { SheetData, Workbook, WorkbookData } from '../engine/workbook';
import { fromXlColor, toArgb, type XlColor } from './colors';
import { protectText } from './text';

export { protectText };

const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
export const dateToSerial = (d: Date): number => (d.getTime() - EXCEL_EPOCH_MS) / 86_400_000;

export const colWidthToPx = (w: number): number => Math.round(w * 7 + 5);
export const pxToColWidth = (px: number): number => Math.max(0, Math.round(((px - 5) / 7) * 100) / 100);

// ---------- Estilos ----------

const BORDER_MAP: Record<string, BorderLine> = {
  thin: 'thin',
  hair: 'thin',
  medium: 'medium',
  thick: 'thick',
  dashed: 'dashed',
  mediumDashed: 'dashed',
  dashDot: 'dashed',
  mediumDashDot: 'dashed',
  dashDotDot: 'dashed',
  mediumDashDotDot: 'dashed',
  slantDashDot: 'dashed',
  dotted: 'dotted',
  double: 'double',
};

function fromExcelStyle(st: Partial<ExcelJS.Style> | undefined): CellStyle | undefined {
  if (!st) return undefined;
  const s: CellStyle = {};
  const f = st.font;
  if (f) {
    if (f.name && f.name !== DEFAULT_FONT) s.fontFamily = f.name;
    if (f.size && f.size !== DEFAULT_FONT_SIZE) s.fontSize = f.size;
    if (f.bold) s.bold = true;
    if (f.italic) s.italic = true;
    if (f.underline && f.underline !== 'none') s.underline = true;
    if (f.strike) s.strike = true;
    const color = fromXlColor(f.color as XlColor | undefined);
    if (color && color !== '#000000') s.color = color;
  }
  const fill = st.fill;
  if (fill && fill.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
    const c = fromXlColor((fill.fgColor ?? fill.bgColor) as XlColor | undefined);
    if (c) s.fill = c;
  } else if (fill && fill.type === 'gradient' && fill.stops?.length) {
    const c = fromXlColor(fill.stops[0].color as XlColor);
    if (c) s.fill = c;
  }
  const a = st.alignment;
  if (a) {
    if (a.horizontal === 'left' || a.horizontal === 'right') s.hAlign = a.horizontal;
    else if (a.horizontal === 'center' || a.horizontal === 'centerContinuous') s.hAlign = 'center';
    if (a.vertical === 'top' || a.vertical === 'middle') s.vAlign = a.vertical;
    if (a.wrapText) s.wrap = true;
  }
  const b = st.border;
  if (b) {
    const border: CellBorders = {};
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const bs = b[side];
      if (bs?.style && BORDER_MAP[bs.style]) {
        border[side] = { style: BORDER_MAP[bs.style], color: fromXlColor(bs.color as XlColor | undefined) ?? '#000000' };
      }
    }
    if (Object.keys(border).length) s.border = border;
  }
  if (st.numFmt && st.numFmt !== 'General') s.numFmt = st.numFmt;
  return Object.keys(s).length ? s : undefined;
}

const BORDER_OUT: Record<BorderLine, ExcelJS.BorderStyle> = {
  thin: 'thin',
  medium: 'medium',
  thick: 'thick',
  dashed: 'dashed',
  dotted: 'dotted',
  double: 'double',
};

function toExcelStyle(s: CellStyle): Partial<ExcelJS.Style> {
  const out: Partial<ExcelJS.Style> = {};
  out.font = {
    name: s.fontFamily ?? DEFAULT_FONT,
    size: s.fontSize ?? DEFAULT_FONT_SIZE,
    ...(s.bold ? { bold: true } : {}),
    ...(s.italic ? { italic: true } : {}),
    ...(s.underline ? { underline: true } : {}),
    ...(s.strike ? { strike: true } : {}),
    ...(s.color ? { color: { argb: toArgb(s.color) } } : {}),
  };
  if (s.fill) out.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: toArgb(s.fill) } };
  if (s.hAlign || s.vAlign || s.wrap) {
    out.alignment = {
      ...(s.hAlign ? { horizontal: s.hAlign } : {}),
      ...(s.vAlign ? { vertical: s.vAlign } : {}),
      ...(s.wrap ? { wrapText: true } : {}),
    };
  }
  if (s.border) {
    const b: Partial<ExcelJS.Borders> = {};
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const bs = s.border[side];
      if (bs) b[side] = { style: BORDER_OUT[bs.style], color: { argb: toArgb(bs.color) } };
    }
    out.border = b;
  }
  if (s.numFmt) out.numFmt = s.numFmt;
  return out;
}

// ---------- Importar ----------

/** ExcelJS tiene `style` en las filas, pero no figura en sus tipos. */
interface RowWithStyle {
  style?: Partial<ExcelJS.Style>;
}

function cellContent(cell: ExcelJS.Cell): RawCellContent {
  const v = cell.value;
  if (v === null || v === undefined) return null;
  if (cell.type === ExcelJS.ValueType.Merge) return null;
  if (cell.type === ExcelJS.ValueType.Formula || (typeof v === 'object' && v !== null && ('formula' in v || 'sharedFormula' in v))) {
    const f = cell.formula;
    if (f) return formulaFromXlsx(f);
    const result = (v as ExcelJS.CellFormulaValue).result;
    if (result instanceof Date) return dateToSerial(result);
    return typeof result === 'object' ? null : (result ?? null);
  }
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  if (typeof v === 'string') return protectText(v);
  if (v instanceof Date) return dateToSerial(v);
  if (typeof v === 'object') {
    if ('richText' in v) return protectText(v.richText.map((t) => t.text).join(''));
    if ('hyperlink' in v) {
      const text = (v as ExcelJS.CellHyperlinkValue).text as unknown;
      if (typeof text === 'string') return protectText(text);
      if (text && typeof text === 'object' && 'richText' in text) {
        return protectText((text as ExcelJS.CellRichTextValue).richText.map((t) => t.text).join(''));
      }
      return null;
    }
    if ('error' in v) return v.error === '#N/A' ? '=NA()' : `'${v.error}`;
  }
  return null;
}

function parseRefList(ref: string): Range[] {
  return ref
    .split(/\s+/)
    .map((p) => parseRange(p))
    .filter((r): r is Range => !!r);
}

const CELLIS_OPS: Record<string, CondOperator> = {
  greaterThan: 'greaterThan',
  lessThan: 'lessThan',
  between: 'between',
  equal: 'equal',
  notEqual: 'notEqual',
  greaterThanOrEqual: 'greaterThanOrEqual',
  lessThanOrEqual: 'lessThanOrEqual',
};


function importCondFormats(ws: ExcelJS.Worksheet): CondRule[] {
  const out: CondRule[] = [];
  const cfs = (ws as unknown as { conditionalFormattings?: ExcelJS.ConditionalFormattingOptions[] }).conditionalFormattings ?? [];
  for (const cf of cfs) {
    for (const range of parseRefList(cf.ref)) {
      for (const rule of cf.rules) {
        const st = rule.style;
        const style = {
          fill: fromXlColor((st?.fill as ExcelJS.FillPattern | undefined)?.bgColor as XlColor) ??
            fromXlColor((st?.fill as ExcelJS.FillPattern | undefined)?.fgColor as XlColor),
          color: fromXlColor(st?.font?.color as XlColor),
          bold: st?.font?.bold || undefined,
        };
        if (rule.type === 'cellIs' && rule.operator && CELLIS_OPS[rule.operator]) {
          const [v1, v2] = (rule.formulae ?? []).map((f) => String(f));
          out.push({ id: newRuleId(), range, type: 'cellIs', operator: CELLIS_OPS[rule.operator], value1: v1 ?? '', value2: v2, style });
        } else if (rule.type === 'containsText' && rule.text) {
          out.push({ id: newRuleId(), range, type: 'containsText', text: rule.text, style });
        } else if (rule.type === 'colorScale' && rule.color && rule.color.length >= 2) {
          const min = fromXlColor(rule.color[0] as XlColor);
          const max = fromXlColor(rule.color[rule.color.length - 1] as XlColor);
          if (min && max) out.push({ id: newRuleId(), range, type: 'colorScale', minColor: min, maxColor: max });
        }
      }
    }
  }
  return out;
}

const a1 = (r: Range) => `${cellName(r.r1, r.c1)}:${cellName(r.r2, r.c2)}`;

function parseAutoFilter(af: unknown): Range | null {
  if (!af) return null;
  if (typeof af === 'string') return parseRange(af);
  const o = af as { from?: unknown; to?: unknown };
  const toA1 = (p: unknown) => (typeof p === 'string' ? p : p && typeof p === 'object' ? cellName((p as { row: number }).row - 1, (p as { column: number }).column - 1) : '');
  return o.from && o.to ? parseRange(`${toA1(o.from)}:${toA1(o.to)}`) : null;
}

export async function importXlsx(buffer: ArrayBuffer): Promise<WorkbookData> {
  const xl = new ExcelJS.Workbook();
  const archive = await JSZip.loadAsync(buffer);
  const paths = await worksheetPaths(archive);
  const sheetXml = new Map<string,string>();
  let stripped = false;
  for (const [name,path] of paths) {
    const xml = await archive.file(path)?.async('string');
    if (xml) {
      sheetXml.set(name,xml);
      const clean = stripValidations(xml);
      if (clean !== xml) { archive.file(path,clean); stripped = true; }
    }
  }
  await xl.xlsx.load(stripped ? await archive.generateAsync({type:'arraybuffer'}) : buffer);
  const sheets: SheetData[] = [];
  xl.eachSheet((ws) => {
    const cells: RawCellContent[][] = [];
    const styles: Array<[number, number, CellStyle]> = [];
    const rowHeights: Array<[number, number]> = [];
    const rowStyles: Array<[number, CellStyle]> = [];
    const hiddenRows: number[] = [];
    ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      const r = rowNumber - 1;
      if (row.hidden) hiddenRows.push(r);
      if (row.height && Math.abs(row.height - 15) > 0.01) rowHeights.push([r, Math.round((row.height * 4) / 3)]);
      const rowStyle = (row as unknown as RowWithStyle).style;
      const rs = fromExcelStyle(rowStyle);
      if (rs && Object.keys(rowStyle ?? {}).length) rowStyles.push([r, rs]);
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const c = colNumber - 1;
        const content = cellContent(cell);
        if (content !== null) {
          while (cells.length <= r) cells.push([]);
          const line = cells[r];
          while (line.length < c) line.push(null);
          line[c] = content;
        }
        const st = fromExcelStyle(cell.style as Partial<ExcelJS.Style>);
        if (st) styles.push([r, c, st]);
      });
    });
    const colWidths: Array<[number, number]> = [];
    const colStyles: Array<[number, CellStyle]> = [];
    const hiddenCols: number[] = [];
    (ws.columns ?? []).forEach((col, i) => {
      if (col.hidden) hiddenCols.push(i);
      if (col.width && col.isCustomWidth) colWidths.push([i, colWidthToPx(col.width)]);
      const cs = fromExcelStyle(col.style as Partial<ExcelJS.Style>);
      if (cs) colStyles.push([i, cs]);
    });
    const view = ws.views?.[0] as Partial<ExcelJS.WorksheetViewFrozen & { showGridLines: boolean }> | undefined;
    const freeze = view?.state === 'frozen' ? { rows: view.ySplit ?? 0, cols: view.xSplit ?? 0 } : { rows: 0, cols: 0 };
    const merges = ((ws.model as unknown as { merges?: string[] }).merges ?? [])
      .map((m) => parseRange(m))
      .filter((m): m is Range => !!m);
    sheets.push({
      name: ws.name,
      cells,
      styles,
      colStyles,
      rowStyles,
      colWidths,
      rowHeights,
      merges,
      freeze,
      condFormats: importCondFormats(ws),
      showGrid: view?.showGridLines !== false,
      ...(() => {
        // Las filas ocultas dentro del autofiltro se consideran ocultas por el filtro.
        const fr = parseAutoFilter(ws.autoFilter);
        const inFilter = (r: number) => !!fr && r > fr.r1 && r <= fr.r2;
        return {
          hiddenRows: hiddenRows.filter((r) => !inFilter(r)),
          hiddenCols,
          filter: fr ? { range: fr, criteria: readFilterCriteria(sheetXml.get(ws.name) ?? '', fr.c1, (c,raw) => {
            for (let row=fr.r1+1; row<=fr.r2; row++) {
              const cell=ws.getCell(row+1,c+1);
              const v=cell.type===ExcelJS.ValueType.Formula ? cell.result : cell.value;
              if (typeof v==='number' && String(v)===raw) return formatNumber(v,cell.numFmt);
              if (v instanceof Date && String(dateToSerial(v))===raw) return formatNumber(dateToSerial(v),cell.numFmt);
            }
            return raw;
          }), hidden: hiddenRows.filter(inFilter) } : null,
        };
      })(),
      validations: readValidations(sheetXml.get(ws.name) ?? ''),
      print:{...DEFAULT_PRINT,
        paper:Number(ws.pageSetup.paperSize)===1?'Letter':'A4',
        orientation:ws.pageSetup.orientation==='landscape'?'landscape':'portrait',
        fitWidth:ws.pageSetup.fitToPage!==false,grid:!!ws.pageSetup.showGridLines,
        repeatHeader:!!ws.pageSetup.printTitlesRow,
        area:typeof ws.pageSetup.printArea==='string'?parseRange(ws.pageSetup.printArea.split('&&')[0]):null},
    });
  });
  const names: WorkbookData['names'] = [];
  for (const dn of xl.definedNames.model ?? []) {
    if (!dn.name || dn.name.startsWith('_xlnm') || dn.ranges.length !== 1) continue;
    names.push({ name: dn.name, expression: `=${dn.ranges[0]}` });
  }
  const data:WorkbookData={sheets,names};
  await importAnalysis(archive,data);
  if(!archive.file('customXml/zcalc-analysis.xml') &&
    Object.keys(archive.files).some(name=>/^xl\/(?:charts|pivotTables)\/.*\.xml$/.test(name))) {
    data.warnings=['Este archivo contiene gráficos o tablas dinámicas externos. Se importaron sus celdas, pero ZCalc no interpreta todas sus configuraciones. Conservá el original: al guardar podrían perderse esos objetos.'];
  }
  return data;
}

// ---------- Exportar ----------

function quoteForExcel(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

export async function exportXlsx(wb: Workbook): Promise<ArrayBuffer> {
  const xl = new ExcelJS.Workbook();
  xl.creator = 'ZCalc';
  xl.created = new Date();
  xl.calcProperties.fullCalcOnLoad = true;
  const hf = wb.hf;

  wb.sheets.forEach((meta, index) => {
    const ws = xl.addWorksheet(meta.name, {
      views: [
        meta.freeze.rows || meta.freeze.cols
          ? { state: 'frozen', xSplit: meta.freeze.cols, ySplit: meta.freeze.rows, showGridLines: meta.showGrid }
          : { showGridLines: meta.showGrid },
      ],
    });
    ws.pageSetup={
      paperSize:(meta.print.paper==='Letter'?1:9) as ExcelJS.PaperSize,orientation:meta.print.orientation,
      fitToPage:meta.print.fitWidth,fitToWidth:1,fitToHeight:0,
      showGridLines:meta.print.grid,margins:{left:12/25.4,right:12/25.4,top:12/25.4,bottom:12/25.4,header:0.2,footer:0.2},
      ...(meta.print.area?{printArea:a1(meta.print.area)}:{}),
      ...(meta.print.repeatHeader?{printTitlesRow:`${(meta.print.area?.r1 ?? 0)+1}:${(meta.print.area?.r1 ?? 0)+1}`} : {}),
    };
    for (const [c, s] of meta.colStyles) ws.getColumn(c + 1).style = toExcelStyle(s);
    for (const [c, px] of meta.colWidths) ws.getColumn(c + 1).width = pxToColWidth(px);
    for (const [r, s] of meta.rowStyles) (ws.getRow(r + 1) as unknown as RowWithStyle).style = toExcelStyle(s);
    for (const [r, px] of meta.rowHeights) ws.getRow(r + 1).height = Math.round(px * 0.75 * 100) / 100;

    const { rows, cols } = wb.usedSize(index);
    const touched = new Set<number>();
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        const addr = { sheet: meta.hfId, row: r, col: c };
        const raw = hf.getCellSerialized(addr);
        if (raw === null || raw === undefined) continue;
        const cell = ws.getCell(r + 1, c + 1);
        touched.add(r * 16384 + c);
        if (typeof raw === 'string' && raw.startsWith('=')) {
          const v = hf.getCellValue(addr);
          const result =
            v instanceof DetailedCellError ? { error: v.value as ExcelJS.CellErrorValue['error'] } : (v ?? undefined);
          cell.value = { formula: formulaToXlsx(raw), result } as ExcelJS.CellFormulaValue;
        } else {
          const v = hf.getCellValue(addr);
          cell.value = v instanceof DetailedCellError ? { error: v.value as ExcelJS.CellErrorValue['error'] } : v;
        }
      }
    }
    for (const k of meta.styles.keys()) touched.add(Math.floor(k / 16384) * 16384 + (k % 16384));
    const hasLineStyles = meta.colStyles.size > 0 || meta.rowStyles.size > 0;
    for (const k of touched) {
      const r = Math.floor(k / 16384);
      const c = k % 16384;
      const st = styleAt(meta, r, c);
      if (Object.keys(st).length || hasLineStyles) ws.getCell(r + 1, c + 1).style = toExcelStyle(st);
    }

    for (const m of meta.merges) ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1);
    for (const r of hiddenRowsOf(meta)) {
      const row = ws.getRow(r + 1);
      row.hidden = true;
      // ExcelJS omite filas vacías sin altura, aunque tengan hidden=true.
      row.height ??= 16.5;
    }
    for (const c of meta.hiddenCols) ws.getColumn(c + 1).hidden = true;
    if (meta.filter) ws.autoFilter = a1(meta.filter.range);

    let priority = 1;
    for (const rule of meta.condFormats) {
      const ref = rangeName(rule.range);
      const style: Partial<ExcelJS.Style> = {};
      if (rule.type !== 'colorScale') {
        if (rule.style.fill) style.fill = { type: 'pattern', pattern: 'solid', bgColor: { argb: toArgb(rule.style.fill) } };
        if (rule.style.color || rule.style.bold) {
          style.font = {
            ...(rule.style.color ? { color: { argb: toArgb(rule.style.color) } } : {}),
            ...(rule.style.bold ? { bold: true } : {}),
          };
        }
      }
      let xr: ExcelJS.ConditionalFormattingRule;
      if (rule.type === 'cellIs') {
        const quote = (v: string) => (v.startsWith('=') ? v.slice(1) : /^-?\d+(\.\d+)?$/.test(v) ? v : `"${v.replace(/"/g, '""')}"`);
        xr = {
          type: 'cellIs',
          priority: priority++,
          operator: rule.operator as ExcelJS.CellIsOperators,
          formulae: rule.operator === 'between' ? [quote(rule.value1), quote(rule.value2 ?? '')] : [quote(rule.value1)],
          style,
        };
      } else if (rule.type === 'containsText') {
        xr = { type: 'containsText', priority: priority++, operator: 'containsText', text: rule.text, style };
      } else {
        xr = {
          type: 'colorScale',
          priority: priority++,
          cfvo: [{ type: 'min' }, { type: 'max' }],
          color: [{ argb: toArgb(rule.minColor) }, { argb: toArgb(rule.maxColor) }],
        };
      }
      ws.addConditionalFormatting({ ref, rules: [xr] });
    }
  });

  for (const n of wb.listNames()) {
    const target = n.expression.replace(/^=/, '');
    const parsed = wb.parseRefWithSheet(target);
    if (!parsed) continue;
    const sheetName = quoteForExcel(wb.sheets[parsed.sheet].name);
    const r = parsed.range;
    const loc =
      r.r1 === r.r2 && r.c1 === r.c2
        ? `${sheetName}!$${rangeName({ ...r }).replace(/(\d+)/, '$$$1')}`
        : `${sheetName}!${rangeName(r)
            .split(':')
            .map((p) => `$${p.replace(/(\d+)/, '$$$1')}`)
            .join(':')}`;
    try {
      xl.definedNames.add(loc, n.name);
    } catch {
      /* nombre no exportable */
    }
  }

  const buf = await xl.xlsx.writeBuffer();
  if (!wb.sheets.some(s => s.charts.length || s.pivot || JSON.stringify(s.print)!==JSON.stringify(DEFAULT_PRINT) ||
    s.validations.length || (s.filter && Object.keys(s.filter.criteria).length))) return buf as ArrayBuffer;
  const archive = await JSZip.loadAsync(buf);
  const paths = await worksheetPaths(archive);
  for (const [index,meta] of wb.sheets.entries()) {
    const path=paths.get(meta.name);
    const xml=path && await archive.file(path)?.async('string');
    if (!path || !xml) continue;
    const withValidations=writeValidations(xml,meta.validations);
    if (!meta.filter) { archive.file(path,withValidations); continue; }
    const rawValues=new Map<number,Map<string,string>>();
    for (const c of Object.keys(meta.filter.criteria).map(Number)) {
      const map=new Map<string,string>();
      for(let row=meta.filter.range.r1+1;row<=meta.filter.range.r2;row++) {
        const v=wb.getValue(row,c,index);
        const display=wb.getDisplay(row,c,index).text;
        if(!map.has(display)) map.set(display,String(v ?? ''));
      }
      rawValues.set(c,map);
    }
    archive.file(path,writeFilterCriteria(withValidations,meta.filter,(c,display)=>{
      const known=rawValues.get(c)?.get(display);
      if (known !== undefined) return known;
      const first=meta.filter!.range.r1+1;
      if (isDateFormat(wb.styleAt(first,c,index).numFmt) && display.includes('/')) {
        const v=wb.hf.calculateFormula(`=DATEVALUE("${display.replace(/"/g,'')}")`,meta.hfId);
        if(typeof v==='number') return String(v);
      }
      return display;
    }));
  }
  await exportAnalysis(archive,wb);
  return archive.generateAsync({type:'arraybuffer',compression:'DEFLATE'});
}
