import { CondEvaluator } from '../engine/condformat';
import { isRowHidden, mergeAt } from '../engine/sheetMeta';
import { DEFAULT_COL_WIDTH, DEFAULT_FONT, DEFAULT_FONT_SIZE, DEFAULT_ROW_HEIGHT, type BorderSide,type PrintSettings } from '../engine/types';
import type { Workbook } from '../engine/workbook';
import { fontStack } from '../ui/fonts';
import {chartData} from '../engine/analytics';
import {chartSvg} from '../ui/chartSvg';
import {intersect} from '../engine/address';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function borderCss(b: BorderSide | undefined): string | undefined {
  if (!b) return undefined;
  const w = b.style === 'thick' ? 3 : b.style === 'medium' ? 2 : b.style === 'double' ? 3 : 1;
  const style = b.style === 'dashed' ? 'dashed' : b.style === 'dotted' ? 'dotted' : b.style === 'double' ? 'double' : 'solid';
  return `${w}px ${style} ${b.color}`;
}

export type PrintOptions = {allSheets:boolean;grid:boolean;title:string} & Partial<PrintSettings>;

function sheetHtml(wb: Workbook, index: number, opts:PrintOptions): string {
  const meta = wb.sheets[index];
  const settings={...meta.print,...opts};
  const { rows, cols } = wb.usedSize(index);
  const charts=settings.charts?meta.charts.map(chart=>{
    try {return `<figure>${chartSvg(chart,chartData(wb,chart,index))}</figure>`;}
    catch(e){return `<p>${esc(`Gráfico ${chart.title}: ${(e as Error).message}`)}</p>`;}
  }).join(''):'';
  if (rows === 0 || cols === 0) return `<h2>${esc(meta.name)}</h2><p class="empty">(hoja vacía)</p>${charts}`;
  const area=intersect(settings.area ?? {r1:0,c1:0,r2:rows-1,c2:cols-1},{r1:0,c1:0,r2:rows-1,c2:cols-1});
  if(!area) return `<h2>${esc(meta.name)}</h2><p>(área vacía)</p>${charts}`;
  if((area.r2-area.r1+1)*(area.c2-area.c1+1)>200000) throw new Error('El área de impresión excede 200.000 celdas. Seleccioná un área menor.');
  const cond = new CondEvaluator(wb);
  let totalWidth=0;
  const colgroup = Array.from({ length: area.c2-area.c1+1 }, (_, i) => {
    const c=area.c1+i;
    if(meta.hiddenCols.has(c)) return '';
    const w=meta.colWidths.get(c) ?? DEFAULT_COL_WIDTH;totalWidth+=w;
    return `<col style="width:${w}px">`;
  }).join('');
  const body: string[] = [];
  let header='';
  for (let r = area.r1; r <= area.r2; r++) {
    if (isRowHidden(meta,r)) continue;
    const tds: string[] = [];
    for (let c = area.c1; c <= area.c2; c++) {
      if (meta.hiddenCols.has(c)) continue;
      const m = mergeAt(meta, r, c);
      const clipped=m?intersect(m,area):null;
      const mergeRows=clipped?Array.from({length:clipped.r2-clipped.r1+1},(_,i)=>clipped.r1+i).filter(row=>!isRowHidden(meta,row)):[];
      const mergeCols=clipped?Array.from({length:clipped.c2-clipped.c1+1},(_,i)=>clipped.c1+i).filter(col=>!meta.hiddenCols.has(col)):[];
      if(clipped && (mergeRows[0]!==r || mergeCols[0]!==c)) continue;
      const span = clipped ? ` rowspan="${mergeRows.length}" colspan="${mergeCols.length}"` : '';
      const sr=m?.r1 ?? r,sc=m?.c1 ?? c;
      const d = wb.getDisplay(sr, sc, index);
      const s = wb.styleAt(sr, sc, index);
      const cs = d.kind !== 'empty' ? cond.styleFor(index, sr, sc, wb.getValue(sr, sc, index), d.text) : null;
      const css: string[] = [];
      if (s.fontFamily) css.push(`font-family:${fontStack(s.fontFamily)}`);
      if (s.fontSize) css.push(`font-size:${s.fontSize}pt`);
      if (s.bold || cs?.bold) css.push('font-weight:bold');
      if (s.italic) css.push('font-style:italic');
      const deco = [s.underline && 'underline', s.strike && 'line-through'].filter(Boolean).join(' ');
      if (deco) css.push(`text-decoration:${deco}`);
      const color = cs?.color ?? s.color;
      if (color) css.push(`color:${color}`);
      const fill = cs?.fill ?? s.fill;
      if (fill) css.push(`background:${fill}`);
      const align = s.hAlign ?? (d.kind === 'number' ? 'right' : d.kind === 'bool' || d.kind === 'error' ? 'center' : 'left');
      css.push(`text-align:${align}`);
      css.push(`vertical-align:${s.vAlign === 'top' ? 'top' : s.vAlign === 'middle' ? 'middle' : 'bottom'}`);
      css.push(`white-space:${s.wrap ? 'pre-wrap' : 'pre'}`);
      for (const side of ['top', 'right', 'bottom', 'left'] as const) {
        const b = borderCss(s.border?.[side]);
        if (b) css.push(`border-${side}:${b}`);
      }
      tds.push(`<td${span} style="${esc(css.join(';')).replace(/"/g,'&quot;')}">${esc(d.text)}</td>`);
    }
    const row=`<tr style="height:${meta.rowHeights.get(r) ?? DEFAULT_ROW_HEIGHT}px">${tds.join('')}</tr>`;
    if(settings.repeatHeader && r===area.r1 && !meta.merges.some(m=>m.r1<=r && m.r2>r)) header=`<thead>${row}</thead>`;
    else body.push(row);
  }
  const paperW=settings.paper==='Letter'?(settings.orientation==='landscape'?279.4:215.9):(settings.orientation==='landscape'?297:210);
  const scale=settings.fitWidth?Math.min(1,((paperW-24)*96/25.4)/Math.max(1,totalWidth)):1;
  return `<h2>${esc(meta.name)}</h2><table style="zoom:${scale}" class="${settings.grid ? 'grid' : ''}"><colgroup>${colgroup}</colgroup>${header}<tbody>${body.join('')}</tbody></table>${charts}`;
}

export function buildPrintHtml(wb: Workbook, opts:PrintOptions): string {
  const indexes = opts.allSheets ? wb.sheets.map((_, i) => i) : [wb.active];
  const sections = indexes.map((i) => `<section>${sheetHtml(wb, i, opts)}</section>`).join('');
  const faces: string[]=[];
  if(typeof document!=='undefined') {
    for(const sheet of Array.from(document.styleSheets)) {
      try {
        for(const rule of Array.from(sheet.cssRules)) if(rule.type===CSSRule.FONT_FACE_RULE) faces.push(rule.cssText);
      } catch { /* las hojas de estilo externas pueden impedir leer cssRules */ }
    }
  }
  return `<!doctype html><html lang="es"><head><meta charset="utf-8"><title>${esc(opts.title)}</title><style>
    ${faces.join('\n')}
    @page { margin: 12mm; size:${opts.paper ?? wb.meta.print.paper} ${opts.orientation ?? wb.meta.print.orientation}; }
    body { font-family: ${fontStack(DEFAULT_FONT)}; font-size: ${DEFAULT_FONT_SIZE}pt; margin: 0; }
    h2 { font-size: 10pt; color: #555; margin: 0 0 4px; }
    section + section { page-break-before: always; }
    table { border-collapse: collapse; table-layout: fixed; }
    td { padding: 1px 4px; overflow: hidden; }
    thead { display: table-header-group; font-weight: bold; }
    figure { margin: 20px 0; break-inside: avoid; }
    figure svg { max-width: 100%; height: auto; }
    table.grid td { outline: 0.5px solid #c8c8c8; outline-offset: -0.5px; }
    .empty { color: #888; }
    * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  </style></head><body>${sections}</body></html>`;
}

/** Imprime mediante un iframe oculto; en el diálogo se puede elegir "Guardar como PDF". */
export function printWorkbook(wb: Workbook, opts:PrintOptions) {
  const iframe = document.createElement('iframe');
  iframe.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;';
  document.body.appendChild(iframe);
  const doc = iframe.contentDocument!;
  doc.open();
  doc.write(buildPrintHtml(wb, opts));
  doc.close();
  const win = iframe.contentWindow!;
  const cleanup = () => setTimeout(() => iframe.remove(), 1000);
  win.addEventListener('afterprint', cleanup);
  setTimeout(() => {
    void doc.fonts.ready.then(() => {
      win.focus();
      win.print();
      cleanup();
    });
  }, 150);
}
